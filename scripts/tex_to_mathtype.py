"""tex_to_mathtype.py — LaTeX → MathType 方程式物件（Equation.DSMT4），裝在一份 Word 文件裡，一條一段。

用法：python tex_to_mathtype.py <out.docx|out.doc> ["<latex>" ...] [--file eqs.txt]
                               [--font 字型] [--size pt] [--prefs 檔.eqp]
  LaTeX 不加 $。--file 每行一條，空行與 # 開頭略過。以 < 開頭的一條當 MathML。
  中文要放在 \\text{...} 裡（TeX 輸入不吃非 ASCII，腳本會自動改走 MathML）。
  --prefs 以該 .eqp 為底（預設是使用者在 MathType 的預設值），--font、--size 再覆蓋上去。
  文件只是容器：使用者開啟後複製公式，貼到任何 Office 文件，貼上後仍是 MathType 物件。
依賴：Windows、MathType 7、Word、64 位元 Python、comtypes。
"""
import csv, ctypes, re, subprocess, sys, time
from ctypes import c_short, c_int, c_void_p, c_wchar_p, c_char_p, POINTER, byref, create_string_buffer
from pathlib import Path

MT_DIR = Path(r"C:\Program Files (x86)\MathType")
MT_DLL = MT_DIR / "System" / ("64" if ctypes.sizeof(c_void_p) == 8 else "32") / "MT6.dll"
MTLANG_TEX, MTLANG_MATHML = 1, 2   # MTSetEqnFromLangStr 的語言：1 TeX、2 MathML、3 MTEF
MTPRF_NEXT_EQN = 1         # MTSetMTPrefs：只套用在下一個新物件，不改使用者預設
MTDIM_WIDTH, MTDIM_HEIGHT, MTDIM_BASELINE = 1, 2, 3   # MTGetLastDimension，單位 1/32 pt；基線是距物件底邊的距離
WD_FORMAT = {".docx": 16, ".doc": 0}
SPACE_EM = {0xA0: .25, 0x2002: .5, 0x2003: 1, 0x2004: .333, 0x2005: .25, 0x2006: .167, 0x2009: .2, 0x200A: .1}


def load_dll():
    if not MT_DLL.exists(): sys.exit(f"找不到 MathType SDK：{MT_DLL}")
    d = ctypes.WinDLL(str(MT_DLL))
    for name, args in [("MTAPIConnect", [c_short, c_int]),
                       ("MTSetEqnFromLangStr", [c_void_p, c_short, c_wchar_p, c_int]),
                       ("MTGetLangStrFromEqn", [c_void_p, c_short, c_char_p, POINTER(c_int)]),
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


def insert(dll, rng, src, prefs):
    """在 Word 的 rng 插入一個 MathType 物件並填入 LaTeX 或 MathML；回傳 (圖形, 寬, 高, 基線距底)，單位 pt。"""
    if src.lstrip().startswith("<"):
        lang = MTLANG_MATHML
    elif any(ord(c) > 127 for c in src):
        src, lang = tex_with_cjk_to_mathml(dll, rng, src), MTLANG_MATHML
    else:
        lang = MTLANG_TEX
    sh, ptr = open_eqn(rng, dll, prefs)
    r = dll.MTSetEqnFromLangStr(ptr, lang, src, len(src))
    dll.MTCloseOleObject(1, ptr)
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


def build(out, texs, font=None, size=None, eqp=None, quiet=False):
    """產生容器文件；回傳失敗的條數。"""
    try:
        import comtypes.client
    except ImportError:
        sys.exit("需要 comtypes：pip install comtypes")
    dll = load_dll()
    if dll.MTAPIConnect(1, 30) != 0: sys.exit("無法連線到 MathType")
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
        if new_pids:
            time.sleep(1.0)
            for pid in (new_pids & _winword_pids()):
                subprocess.run(
                    ["taskkill", "/F", "/PID", str(pid)],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
    if not quiet: print(f"-> {out}（{len(texs) - failed}/{len(texs)} 條成功）")
    return failed


def main():
    for f in (sys.stdout, sys.stderr): f.reconfigure(encoding="utf-8")
    out, texs, font, size, eqp = parse_args(sys.argv[1:])
    sys.exit(1 if build(out, texs, font, size, eqp) else 0)


if __name__ == "__main__":
    main()
