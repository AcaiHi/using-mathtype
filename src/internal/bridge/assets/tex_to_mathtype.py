"""tex_to_mathtype.py — LaTeX → MathType 方程式物件（Equation.DSMT4），裝在一份 Word 文件裡，一條一段。

用法：python tex_to_mathtype.py <out.docx|out.doc> ["<latex>" ...] [--file eqs.txt]
                               [--font 字型] [--size pt] [--prefs 檔.eqp]
  LaTeX 不加 $。--file 每行一條，空行與 # 開頭略過。以 < 開頭的一條當 MathML。
  中文要放在 \\text{...} 裡（TeX 輸入不吃非 ASCII，腳本會自動改走 MathML）。
  --prefs 以該 .eqp 為底（預設是使用者在 MathType 的預設值），--font、--size 再覆蓋上去。
  文件只是容器：使用者開啟後複製公式，貼到任何 Office 文件，貼上後仍是 MathType 物件。
依賴：Windows、MathType 7、Word、64 位元 Python、comtypes。
"""
import csv, ctypes, os, re, subprocess, sys, time
from ctypes import c_short, c_int, c_void_p, c_wchar_p, c_char_p, POINTER, byref, create_string_buffer
from pathlib import Path

COMMON_MT_DIRS = (
    Path(r"C:\Program Files (x86)\MathType"),
    Path(r"C:\Program Files\MathType"),
)


def _mt_dir_from_registry():
    """嘗試從 Windows 登錄檔推斷 MathType 安裝目錄。"""
    if sys.platform != "win32":
        return None
    try:
        import winreg
    except ImportError:
        return None
    for root, subkey, valname in (
        (winreg.HKEY_CLASSES_ROOT, r"Equation.DSMT4\protocol\StdFileEditing\server", ""),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Design Science\DSMT6\Directories", "AppDir"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Design Science\DSMT6\Directories", "AppDir"),
    ):
        try:
            with winreg.OpenKey(root, subkey) as k:
                raw = str(winreg.QueryValueEx(k, valname)[0]).strip().strip('"')
                if not raw:
                    continue
                p = Path(raw)
                cand = p.parent if p.suffix.lower() == ".exe" else p
                if (cand / "MathType.exe").exists():
                    return cand
        except OSError:
            continue
    return None


def detect_mt_dir():
    """依序從 MATHTYPE_DIR 環境變數、Windows 登錄檔與常見安裝路徑偵測 MathType 目錄。"""
    env_dir = os.environ.get("MATHTYPE_DIR", "").strip()
    if env_dir:
        return Path(env_dir)
    reg_dir = _mt_dir_from_registry()
    if reg_dir is not None:
        return reg_dir
    for cand in COMMON_MT_DIRS:
        if (cand / "MathType.exe").exists():
            return cand
    return COMMON_MT_DIRS[0]


def get_mt_dll(mt_dir=None):
    base = Path(mt_dir) if mt_dir is not None else detect_mt_dir()
    return base / "System" / ("64" if ctypes.sizeof(c_void_p) == 8 else "32") / "MT6.dll"


MT_DIR = detect_mt_dir()
MT_DLL = get_mt_dll(MT_DIR)
MTLANG_TEX, MTLANG_MATHML, MTLANG_MTEF = 1, 2, 3   # MTSetEqnFromLangStr/Bytes 的語言：1 TeX、2 MathML、3 MTEF
MTPRF_NEXT_EQN = 1         # MTSetMTPrefs：只套用在下一個新物件，不改使用者預設
MTDIM_WIDTH, MTDIM_HEIGHT, MTDIM_BASELINE = 1, 2, 3   # MTGetLastDimension，單位 1/32 pt；基線是距物件底邊的距離
WD_FORMAT = {".docx": 16, ".doc": 0}
SPACE_EM = {0xA0: .25, 0x2002: .5, 0x2003: 1, 0x2004: .333, 0x2005: .25, 0x2006: .167, 0x2009: .2, 0x200A: .1}
AM_BYTES = b"\x02\x00\x97\x00\xef"  # MTEF v5 CHAR: opts=0, typeface=0x97(fnMARKER), mtcode=0xEF00(Alignment Mark)
ALIGN_ENVS = frozenset({"aligned", "align", "align*", "split"})
GATHER_ENVS = frozenset({"gathered", "gather", "gather*"})
ALL_PILE_ENVS = ALIGN_ENVS | GATHER_ENVS
_SENTINEL_POOL = (
    (r"\clubsuit", 0x2663),
    (r"\spadesuit", 0x2660),
    (r"\diamondsuit", 0x2666),
    (r"\heartsuit", 0x2665),
)


def load_dll(mt_dir=None):
    dll_path = get_mt_dll(mt_dir)
    if not dll_path.exists():
        sys.exit(f"找不到 MathType SDK：{dll_path}（可設定 MATHTYPE_DIR 環境變數指定安裝目錄）")
    d = ctypes.WinDLL(str(dll_path))
    for name, args in [("MTAPIConnect", [c_short, c_int]),
                       ("MTSetEqnFromLangStr", [c_void_p, c_short, c_wchar_p, c_int]),
                       ("MTSetEqnFromLangBytes", [c_void_p, c_short, c_char_p, c_int]),
                       ("MTGetLangStrFromEqn", [c_void_p, c_short, c_char_p, POINTER(c_int)]),
                       ("MTGetLangBytesFromEqn", [c_void_p, c_short, c_char_p, POINTER(c_int)]),
                       ("MTCloseOleObject", [c_int, c_void_p]),
                       ("MTSetMTPrefs", [c_short, c_char_p, c_short]),
                       ("MTGetPrefsMTDefault", [c_char_p, c_short]),
                       ("MTGetPrefsFromFile", [c_char_p, c_char_p, c_short]),
                       ("MTGetLastDimension", [c_short])]:
        getattr(d, name).argtypes = args
        getattr(d, name).restype = c_int
    return d


def get_prefs(dll, eqp=None):
    """取得 prefs 字串（ANSI bytes）：eqp 檔，或使用者在 MathType 的預設值。"""
    if eqp:
        f = str(Path(eqp).resolve()).encode("mbcs")
        n = dll.MTGetPrefsFromFile(f, None, 0)
        if n <= 0: sys.exit(f"讀不到偏好設定檔（代碼 {n}）：{eqp}")
        b = create_string_buffer(n + 1); dll.MTGetPrefsFromFile(f, b, n + 1)
    else:
        n = dll.MTGetPrefsMTDefault(None, 0)
        if n <= 0: sys.exit(f"讀不到 MathType 預設偏好（代碼 {n}）")
        b = create_string_buffer(n + 1); dll.MTGetPrefsMTDefault(b, n + 1)
    return b.value


def edit_prefs(prefs, font=None, size=None):
    """改 [Styles] 的西文字型與 [Sizes] 的 Full；希臘字母、符號、中文（TextFE）不動。"""
    def put(s, key, val):
        return re.sub(rb"(?m)^" + key + rb"=[^\r\n]*", lambda m: key + b"=" + val, s)
    if font:
        f = font.encode("mbcs")
        for k in (b"Text", b"Function", b"Number", b"User2"): prefs = put(prefs, k, f)
        prefs = put(prefs, b"Variable", f + b",I")
        prefs = put(prefs, b"Vector", f + b",B")
    if size:
        prefs = put(prefs, b"Full", b"%g pt" % size)
    return prefs


def open_eqn(rng, dll=None, prefs=None):
    """在 Word 的 rng 插入空白 MathType 物件並啟動；回傳 (圖形, 物件指標)。"""
    if prefs: dll.MTSetMTPrefs(MTPRF_NEXT_EQN, prefs, -1)  # 一定要在建立物件之前
    sh = rng.InlineShapes.AddOLEObject("Equation.DSMT4")
    sh.OLEFormat.DoVerb(2)
    obj = sh.OLEFormat.Object
    return sh, ctypes.cast(getattr(obj, "_comobj", obj), c_void_p)


def tex_with_cjk_to_mathml(dll, rng, tex):
    """TeX 輸入會把非 ASCII 字元弄成亂碼：先換成佔位字，用暫時物件轉成 MathML，再換回原字。"""
    runs = []
    def hold(m):
        runs.append(m.group(0)); return f"QZQ{len(runs) - 1}QZ"
    ascii_tex = re.sub(r"[^\x00-\x7f]+", hold, tex)
    sh, ptr = open_eqn(rng)
    r = dll.MTSetEqnFromLangStr(ptr, MTLANG_TEX, ascii_tex, len(ascii_tex))
    n = c_int(0)
    if r == 0: r = dll.MTGetLangStrFromEqn(ptr, MTLANG_MATHML, None, byref(n))
    b = create_string_buffer(n.value + 1)
    if r == 0: r = dll.MTGetLangStrFromEqn(ptr, MTLANG_MATHML, b, byref(n))
    dll.MTCloseOleObject(0, ptr)
    sh.Delete()                        # 暫時物件不留；同一物件再填一次會接在後面，不會取代
    if r != 0: raise RuntimeError(f"MathType 無法轉換（代碼 {r}）；中文等非 ASCII 字元要放在 \\text{{...}} 裡")
    mml = b.value.decode("mbcs")
    # 空白（\quad 等，以及 \text{} 裡的空格，讀回來是 U+00A0）在中文字型裡沒有字形，會變成方塊或「?」：
    # 把 mtext 裡的空白字元拆出來，改成 mspace
    spaces = "|".join(f"&#x0*{c:X};" for c in SPACE_EM)
    def split(m):
        out = []
        for part in re.split(rf"((?:{spaces})+)", m.group(1), flags=re.I):
            if not part: continue
            ems = [SPACE_EM.get(int(c, 16)) for c in re.findall(r"&#x([0-9A-Fa-f]+);", part)]
            if ems and None not in ems and re.fullmatch(r"(?:&#x[0-9A-Fa-f]+;)+", part):
                out.append(f'<mml:mspace width="{sum(ems):.3f}em"/>')
            else:
                out.append(f"<mml:mtext>{part}</mml:mtext>")
        return "".join(out)
    mml = re.sub(r"<mml:mtext>(.*?)</mml:mtext>", split, mml)
    for i, run in enumerate(runs):
        key = f"QZQ{i}QZ"
        if key not in mml: raise RuntimeError("中文等非 ASCII 字元要放在 \\text{...} 裡")
        mml = mml.replace(key, run)
    return mml


def _parse_env_cmd(s, i, cmd):
    """若 s[i:] 為 \\begin{name} 或 \\end{name}，回傳 (name, 結束索引)；否則回傳 (None, i)。"""
    prefix = "\\" + cmd + "{"
    if not s.startswith(prefix, i):
        return None, i
    end = s.find("}", i + len(prefix))
    if end < 0:
        return None, i
    return s[i + len(prefix):end].strip(), end + 1


def _find_matching_end(s, start, env):
    """從 \\begin{env} 之後的位置 start 尋找配對的 \\end{env}，回傳 (body_end, after_end)。"""
    stack = [env]
    i, n = start, len(s)
    while i < n:
        if s[i] == "\\":
            if s.startswith("\\\\", i):
                i += 2
                continue
            bname, bi = _parse_env_cmd(s, i, "begin")
            if bname is not None:
                stack.append(bname)
                i = bi
                continue
            ename, ei = _parse_env_cmd(s, i, "end")
            if ename is not None:
                if stack[-1] != ename:
                    raise ValueError(f"環境 \\begin{{{stack[-1]}}} 與 \\end{{{ename}}} 不配對")
                stack.pop()
                if not stack:
                    return i, ei
                i = ei
                continue
            if i + 1 < n and not s[i + 1].isalpha():
                i += 2
                continue
        i += 1
    raise ValueError(f"未閉合的 \\begin{{{env}}}")


def _split_pile_rows(body):
    """在括號深度 0 且環境深度 0 處依 \\\\ 切分列，並保留群組內的 \\\\。"""
    rows = []
    start = i = 0
    brace = env = 0
    n = len(body)
    while i < n:
        c = body[i]
        if c == "\\":
            if body.startswith("\\\\", i):
                if brace == 0 and env == 0:
                    rows.append(body[start:i])
                    i += 2
                    while i < n and body[i] in " \t\r\n":
                        i += 1
                    if i < n and body[i] == "*":
                        i += 1
                        while i < n and body[i] in " \t\r\n":
                            i += 1
                    if i < n and body[i] == "[":
                        end_b = body.find("]", i + 1)
                        if end_b >= 0:
                            i = end_b + 1
                    start = i
                    continue
                i += 2
                continue
            bname, bi = _parse_env_cmd(body, i, "begin")
            if bname is not None:
                env += 1
                i = bi
                continue
            ename, ei = _parse_env_cmd(body, i, "end")
            if ename is not None:
                env = max(0, env - 1)
                i = ei
                continue
            if i + 1 < n and not body[i + 1].isalpha():
                i += 2
                continue
        elif c == "{":
            brace += 1
        elif c == "}":
            brace = max(0, brace - 1)
        i += 1
    rows.append(body[start:])
    rows = [r.strip() for r in rows]
    if len(rows) > 1 and rows[-1] == "":
        rows.pop()
    return rows


def _find_top_amps(row):
    """找出列內在括號深度 0 且環境深度 0 處未跳脫的 & 索引清單。"""
    amps = []
    i = brace = env = 0
    n = len(row)
    while i < n:
        c = row[i]
        if c == "\\":
            if row.startswith("\\\\", i):
                i += 2
                continue
            bname, bi = _parse_env_cmd(row, i, "begin")
            if bname is not None:
                env += 1
                i = bi
                continue
            ename, ei = _parse_env_cmd(row, i, "end")
            if ename is not None:
                env = max(0, env - 1)
                i = ei
                continue
            if i + 1 < n and not row[i + 1].isalpha():
                i += 2
                continue
        elif c == "{":
            brace += 1
        elif c == "}":
            brace = max(0, brace - 1)
        elif c == "&" and brace == 0 and env == 0:
            amps.append(i)
        i += 1
    return amps


def rewrite_pile_envs(tex):
    """把 aligned/align/align*/split/gathered/gather/gather* 改寫成 \\begin{array}{l} 加上哨兵符號，
    回傳 (改寫後 TeX, {sentinel_mtcode: role})；無目標環境時原樣回傳且角色表為空。
    """
    if not any(f"\\begin{{{e}}}" in tex for e in ALL_PILE_ENVS):
        return tex, {}
    avail = [(cmd, code) for cmd, code in _SENTINEL_POOL if cmd not in tex]
    role_cmds = {}
    sentinel_roles = {}

    def get_cmd(role):
        if role not in role_cmds:
            if not avail:
                raise RuntimeError("公式同時出現過多特殊符號，無法保留 MTEF 哨兵")
            cmd, code = avail.pop(0)
            role_cmds[role] = cmd
            sentinel_roles[code] = role
        return role_cmds[role]

    def rewrite(s):
        out = []
        i = 0
        n = len(s)
        while i < n:
            if s[i] == "\\":
                if s.startswith("\\\\", i):
                    out.append("\\\\")
                    i += 2
                    continue
                bname, bi = _parse_env_cmd(s, i, "begin")
                if bname in ALL_PILE_ENVS:
                    body_end, after_end = _find_matching_end(s, bi, bname)
                    body = s[bi:body_end]
                    if bname in ("aligned", "gathered"):
                        m_opt = re.match(r"^\s*\[[tbc]\]", body)
                        if m_opt:
                            body = body[m_opt.end():]
                    inner = rewrite(body)
                    rows = _split_pile_rows(inner)
                    if bname in GATHER_ENVS:
                        for r in rows:
                            if _find_top_amps(r):
                                raise ValueError(f"{bname} 不支援對齊記號（&），請改用 aligned/align")
                        if rows:
                            rows[0] = (get_cmd("center") + " " + rows[0]).strip()
                    else:
                        row_amps = [_find_top_amps(r) for r in rows]
                        for amps in row_amps:
                            if len(amps) > 1:
                                raise ValueError(f"{bname} 每列最多只支援一個對齊點（&）")
                        if any(row_amps):
                            acmd = get_cmd("align")
                            for k, amps in enumerate(row_amps):
                                if amps:
                                    p = amps[0]
                                    rows[k] = (rows[k][:p].rstrip() + " " + acmd + " " + rows[k][p + 1:].lstrip()).strip()
                        elif rows:
                            rows[0] = (get_cmd("right") + " " + rows[0]).strip()
                    out.append(r"\begin{array}{l} " + r" \\ ".join(rows) + r" \end{array}")
                    i = after_end
                    continue
                if i + 1 < n and not s[i + 1].isalpha():
                    out.append(s[i:i + 2])
                    i += 2
                    continue
            out.append(s[i])
            i += 1
        return "".join(out)

    rewritten = rewrite(tex)
    return rewritten, sentinel_roles


def _mtef_read_uint(b, p):
    v = b[p]
    if v < 0xFF:
        return v, p + 1
    return b[p + 1] | (b[p + 2] << 8), p + 3


def _mtef_skip_nudge(b, p):
    dx, dy = b[p], b[p + 1]
    p += 2
    if dx == 128 and dy == 128:
        p += 4
    return p


def _mtef_skip_dim_array(b, p):
    n = b[p]
    p += 1
    cnt = nib = 0
    while cnt < n:
        byte = b[p]
        v = (byte >> 4) if nib == 0 else (byte & 0x0F)
        nib ^= 1
        if nib == 0:
            p += 1
        if v == 0x0F:
            cnt += 1
    if nib == 1:
        p += 1
    return p


def patch_mtef_piles(data, sentinel_roles):
    """掃描 MTEF v5 位元組流：把含哨兵字元的單欄 MATRIX 轉為對應的 PILE（對齊記號／置中／靠右），
    把對齊哨兵換成原生 0xEF00 對齊記號、移除其餘標記哨兵與快取的 TeX Input Language 註解。
    """
    p = 5
    p = data.index(0, p) + 1  # application key (null-terminated)
    p += 1                    # equation options
    hdr = data[:p]

    def walk_list(pos):
        out = bytearray()
        direct_roles = set()
        while pos < len(data):
            rec_start = pos
            tag = data[pos]
            pos += 1
            if tag == 0:
                out.append(0)
                return bytes(out), pos, direct_roles
            elif tag == 1:  # LINE
                opts = data[pos]
                pos += 1
                if opts & 0x08:
                    pos = _mtef_skip_nudge(data, pos)
                if opts & 0x04:
                    pos += 2
                if opts & 0x02:
                    if data[pos] != 7:
                        raise RuntimeError(f"MTEF LINE ruler tag expected at {pos}, got {data[pos]}")
                    pos += 1 + 1 + 3 * data[pos + 1]
                out.extend(data[rec_start:pos])
                if not (opts & 0x01):
                    body, pos, child_roles = walk_list(pos)
                    out.extend(body)
                    direct_roles |= child_roles
            elif tag == 2:  # CHAR
                opts = data[pos]
                pos += 1
                if opts & 0x08:
                    pos = _mtef_skip_nudge(data, pos)
                _, pos = _mtef_read_uint(data, pos)  # typeface
                mtcode = None
                if not (opts & 0x20):
                    mtcode = data[pos] | (data[pos + 1] << 8)
                    pos += 2
                if opts & 0x04:
                    pos += 1
                if opts & 0x10:
                    pos += 2
                char_hdr = data[rec_start:pos]
                emb = b""
                if opts & 0x01:
                    emb, pos, _ = walk_list(pos)
                role = sentinel_roles.get(mtcode)
                if role is not None:
                    direct_roles.add(role)
                    if role == "align":
                        out.extend(AM_BYTES)
                else:
                    out.extend(char_hdr)
                    out.extend(emb)
            elif tag == 3:  # TMPL
                opts = data[pos]
                pos += 1
                if opts & 0x08:
                    pos = _mtef_skip_nudge(data, pos)
                pos += 1  # selector
                pos += 2 if (data[pos] & 0x80) else 1  # variation
                pos += 1  # tmpl_opts
                out.extend(data[rec_start:pos])
                body, pos, _ = walk_list(pos)
                out.extend(body)
            elif tag == 4:  # PILE
                opts = data[pos]
                pos += 1
                if opts & 0x08:
                    pos = _mtef_skip_nudge(data, pos)
                pos += 2  # halign, valign
                if opts & 0x02:
                    if data[pos] != 7:
                        raise RuntimeError(f"MTEF PILE ruler tag expected at {pos}, got {data[pos]}")
                    pos += 1 + 1 + 3 * data[pos + 1]
                out.extend(data[rec_start:pos])
                body, pos, _ = walk_list(pos)
                out.extend(body)
            elif tag == 5:  # MATRIX
                opts = data[pos]
                pos += 1
                nudge_start = pos
                if opts & 0x08:
                    pos = _mtef_skip_nudge(data, pos)
                nudge_bytes = data[nudge_start:pos]
                _, _, _, rows, cols = data[pos:pos + 5]
                pos += 5
                pos += (rows + 4) // 4 + (cols + 4) // 4
                mat_hdr = data[rec_start:pos]
                body, pos, child_roles = walk_list(pos)
                if cols == 1 and child_roles:
                    if "align" in child_roles:
                        halign = 6
                    elif "center" in child_roles:
                        halign = 2
                    else:
                        halign = 3
                    out.extend(bytes([0x04, opts & 0x08]) + nudge_bytes + bytes([halign, 0x01]))
                else:
                    out.extend(mat_hdr)
                out.extend(body)
            elif tag == 6:  # EMBELL
                opts = data[pos]
                pos += 1
                if opts & 0x08:
                    pos = _mtef_skip_nudge(data, pos)
                pos += 1
                out.extend(data[rec_start:pos])
            elif tag == 7:  # RULER
                pos += 1 + 3 * data[pos]
                out.extend(data[rec_start:pos])
            elif tag == 8:  # FONT_STYLE_DEF
                _, pos = _mtef_read_uint(data, pos)
                pos += 1
                out.extend(data[rec_start:pos])
            elif tag == 9:  # SIZE
                ls = data[pos]
                pos += 1
                if ls in (100, 101):
                    pos += 2
                out.extend(data[rec_start:pos])
            elif 10 <= tag <= 14:  # FULL..SUBSYM
                out.extend(data[rec_start:pos])
            elif tag == 15:  # COLOR
                _, pos = _mtef_read_uint(data, pos)
                out.extend(data[rec_start:pos])
            elif tag == 16:  # COLOR_DEF
                opts = data[pos]
                pos += 1
                pos += 8 if (opts & 0x01) else 6
                if opts & 0x04:
                    pos = data.index(0, pos) + 1
                out.extend(data[rec_start:pos])
            elif tag == 17:  # FONT_DEF
                _, pos = _mtef_read_uint(data, pos)
                pos = data.index(0, pos) + 1
                out.extend(data[rec_start:pos])
            elif tag == 18:  # EQN_PREFS
                pos += 1
                pos = _mtef_skip_dim_array(data, pos)
                pos = _mtef_skip_dim_array(data, pos)
                ns = data[pos]
                pos += 1
                for _ in range(ns):
                    if data[pos] == 0:
                        pos += 1
                    else:
                        _, pos = _mtef_read_uint(data, pos)
                        pos += 1
                out.extend(data[rec_start:pos])
            elif tag == 19:  # ENCODING_DEF
                pos = data.index(0, pos) + 1
                out.extend(data[rec_start:pos])
            elif tag >= 100:  # FUTURE
                ln, pos = _mtef_read_uint(data, pos)
                payload = data[pos:pos + ln]
                pos += ln
                if not payload.startswith(b"TeX Input Language\x00"):
                    out.extend(data[rec_start:pos])
            else:
                raise RuntimeError(f"未知的 MTEF 記錄標籤 {tag}（位於位元組 {rec_start}）")
        return bytes(out), pos, direct_roles

    body, end_pos, _ = walk_list(p)
    if end_pos != len(data):
        raise RuntimeError(f"MTEF 解析未達檔尾：{end_pos} != {len(data)}")
    return hdr + body


def insert(dll, rng, src, prefs):
    """在 Word 的 rng 插入一個 MathType 物件並填入 LaTeX 或 MathML；回傳 (圖形, 寬, 高, 基線距底)，單位 pt。"""
    if src.lstrip().startswith("<"):
        lang, sentinel_roles = MTLANG_MATHML, {}
    else:
        src, sentinel_roles = rewrite_pile_envs(src)
        if any(ord(c) > 127 for c in src):
            src, lang = tex_with_cjk_to_mathml(dll, rng, src), MTLANG_MATHML
        else:
            lang = MTLANG_TEX
    if sentinel_roles:
        tmp_sh, tmp_ptr = open_eqn(rng, dll, prefs)
        r = dll.MTSetEqnFromLangStr(tmp_ptr, lang, src, len(src))
        n = c_int(0)
        if r == 0:
            r = dll.MTGetLangBytesFromEqn(tmp_ptr, MTLANG_MTEF, None, byref(n))
        buf = create_string_buffer(n.value) if n.value > 0 else None
        if r == 0 and n.value > 0:
            r = dll.MTGetLangBytesFromEqn(tmp_ptr, MTLANG_MTEF, buf, byref(n))
        dll.MTCloseOleObject(0, tmp_ptr)
        tmp_sh.Delete()
        if r != 0:
            raise RuntimeError(f"MathType 無法轉換（代碼 {r}）")
        patched = patch_mtef_piles(buf.raw[:n.value], sentinel_roles)
        sh, ptr = open_eqn(rng, dll, prefs)
        r = dll.MTSetEqnFromLangBytes(ptr, MTLANG_MTEF, patched, len(patched))
    else:
        sh, ptr = open_eqn(rng, dll, prefs)
        r = dll.MTSetEqnFromLangStr(ptr, lang, src, len(src))
    dll.MTCloseOleObject(1 if r == 0 else 0, ptr)
    if r != 0:
        sh.Delete()
        raise RuntimeError(f"MathType 無法轉換（代碼 {r}）")
    w, h, base = (dll.MTGetLastDimension(k) / 32 for k in (MTDIM_WIDTH, MTDIM_HEIGHT, MTDIM_BASELINE))
    return sh, w, h, base


def parse_args(a):
    opts, pos, i = {}, [], 0
    while i < len(a):
        if a[i] in ("--file", "--font", "--size", "--prefs"):
            if i + 1 >= len(a): sys.exit(f"{a[i]} 後面要接值")
            opts[a[i][2:]] = a[i + 1]; i += 2
        else:
            pos.append(a[i]); i += 1
    if not pos: sys.exit(__doc__)
    out, texs = Path(pos[0]).resolve(), pos[1:]
    if out.suffix.lower() not in WD_FORMAT: sys.exit("輸出檔要是 .docx 或 .doc")
    if "file" in opts:
        lines = Path(opts["file"]).read_text(encoding="utf-8-sig").splitlines()
        texs += [s.strip() for s in lines if s.strip() and not s.strip().startswith("#")]
    if not texs: sys.exit("沒有任何 LaTeX")
    size = float(opts["size"]) if "size" in opts else None
    return out, texs, opts.get("font"), size, opts.get("prefs")


def _visible_window_pids():
    """回傳目前擁有可見頂層視窗的 PID 集合（僅 Windows）。"""
    if sys.platform != "win32":
        return set()
    user32 = ctypes.windll.user32
    pids = set()
    WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)

    def cb(hwnd, _lparam):
        if user32.IsWindowVisible(hwnd):
            pid = ctypes.c_ulong(0)
            user32.GetWindowThreadProcessId(hwnd, byref(pid))
            if pid.value:
                pids.add(int(pid.value))
        return True

    user32.EnumWindows(WNDENUMPROC(cb), 0)
    return pids


def _matches_process_target(stem, targets):
    for t in targets:
        if t == "mathtypelib":
            if stem.startswith("mathtypelib"):
                return True
        elif stem == t:
            return True
    return False


def find_headless_processes(prefixes=("mathtype", "mathtypelib", "winword")):
    """偵測無可見主視窗的 MathType / WINWORD 背景程序，回傳 [(name, pid), ...]。"""
    if sys.platform != "win32":
        return []
    try:
        out = subprocess.check_output(
            ["tasklist", "/FO", "CSV", "/NH"],
            text=True, stderr=subprocess.DEVNULL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception:
        return []
    windowed = _visible_window_pids()
    self_pid = os.getpid()
    found = []
    for row in csv.reader(out.splitlines()):
        if len(row) < 2 or not row[1].isdigit():
            continue
        name, pid = row[0], int(row[1])
        if pid == self_pid:
            continue
        low = name.lower()
        stem = low[:-4] if low.endswith(".exe") else low
        if _matches_process_target(stem, prefixes) and pid not in windowed:
            found.append((name, pid))
    return found


def _winword_pids():
    """回傳目前系統中所有 WINWORD.EXE 的 PID 集合。"""
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
            text=True, stderr=subprocess.DEVNULL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        pids = set()
        for row in csv.reader(out.splitlines()):
            if len(row) >= 2 and row[0].lower() == "winword.exe" and row[1].isdigit():
                pids.add(int(row[1]))
        return pids
    except Exception:
        return set()


def _cleanup_new_winword(new_pids):
    """僅針對本次執行新開啟且未正常退出的 WINWORD.EXE 執行清理。"""
    if not new_pids:
        return
    time.sleep(1.0)
    for pid in (new_pids & _winword_pids()):
        subprocess.run(
            ["taskkill", "/F", "/PID", str(pid)],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )


def build(out, texs, font=None, size=None, eqp=None, quiet=False):
    """產生容器文件；回傳失敗的條數。"""
    try:
        import comtypes.client
    except ImportError:
        sys.exit("需要 comtypes：pip install comtypes")
    dll = load_dll()
    rc = dll.MTAPIConnect(1, 30)
    if rc != 0:
        zombies = find_headless_processes(("mathtype", "mathtypelib"))
        hint = ""
        if zombies:
            zstr = ", ".join(f"{n}(PID {p})" for n, p in zombies)
            hint = f"；偵測到無主視窗殘留程序：{zstr}，請先清理後再試"
        sys.exit(f"無法連線到 MathType（MTAPIConnect 代碼 {rc}{hint}）")
    wd = doc = None
    new_pids = set()
    failed = 0
    try:
        prefs = edit_prefs(get_prefs(dll, eqp), font, size)
        pids_before = _winword_pids()
        wd = comtypes.client.CreateObject("Word.Application", dynamic=True)
        new_pids = _winword_pids() - pids_before
        wd.DisplayAlerts = 0
        doc = wd.Documents.Add()
        for i, tex in enumerate(texs, 1):
            if i > 1: doc.Content.InsertParagraphAfter()
            rng = doc.Paragraphs(doc.Paragraphs.Count).Range
            rng.Collapse(1)                                   # wdCollapseStart
            try:
                _, w, h, base = insert(dll, rng, tex, prefs)
                if not quiet: print(f"{i}. {w:.1f} x {h:.1f} pt，基線距底 {base:.1f} pt：{tex}")
            except Exception as e:
                failed += 1
                rng.InsertAfter(f"[第 {i} 條失敗] {tex}")
                print(f"{i}. 失敗：{e}：{tex}", file=sys.stderr)
        out.parent.mkdir(parents=True, exist_ok=True)
        doc.SaveAs2(str(out), WD_FORMAT[out.suffix.lower()])
    finally:
        if doc is not None:
            try: doc.Close(0)
            except Exception: pass
        if wd is not None:
            try: wd.Quit(0)
            except Exception: pass
        try: dll.MTAPIDisconnect()
        except Exception: pass
        _cleanup_new_winword(new_pids)
    if not quiet: print(f"-> {out}（{len(texs) - failed}/{len(texs)} 條成功）")
    return failed


def main():
    for f in (sys.stdout, sys.stderr): f.reconfigure(encoding="utf-8")
    out, texs, font, size, eqp = parse_args(sys.argv[1:])
    sys.exit(1 if build(out, texs, font, size, eqp) else 0)


if __name__ == "__main__":
    main()
