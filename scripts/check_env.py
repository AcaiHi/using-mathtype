"""check_env.py — 檢查本機能不能用 tex_to_mathtype.py 產生 MathType 方程式物件。

用法：python check_env.py [--full]
  預設只檢查檔案、登錄與 MathType 連線，不開 Word。
  --full 另外實際產生一份含一條公式的暫存 docx，確認整條流程可用（約 10 到 30 秒）。
每一項印 [OK] 或 [FAIL]，失敗附修正方法；全部通過時結束碼為 0。
"""
import ctypes, platform, struct, sys, tempfile, winreg
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import tex_to_mathtype as T

results = []


def check(name, ok, detail="", fix=""):
    results.append(ok)
    print(f"[{'OK' if ok else 'FAIL'}] {name}" + (f"：{detail}" if detail else ""))
    if not ok and fix: print(f"       修正：{fix}")
    return ok


def reg_value(path, name=""):
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, path) as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return None


def main():
    for f in (sys.stdout, sys.stderr): f.reconfigure(encoding="utf-8")
    full = "--full" in sys.argv[1:]

    check("Windows", sys.platform == "win32", platform.platform(), "只能在 Windows 上執行")
    bits = struct.calcsize("P") * 8
    check("Python 位元數", bits == 64, f"{bits} 位元，{sys.version.split()[0]}",
          "請改用 64 位元 Python（32 位元要配 System\\32\\MT6.dll，未測試）")
    try:
        import comtypes
        check("comtypes", True, comtypes.__version__)
    except ImportError:
        check("comtypes", False, "沒有安裝", "pip install comtypes")

    exe = T.MT_DIR / "MathType.exe"
    check("MathType 安裝", exe.exists(), str(T.MT_DIR), "安裝 MathType 7，或修改 tex_to_mathtype.py 的 MT_DIR")
    dll_ok = check("MathType SDK（MT6.dll）", T.MT_DLL.exists(), str(T.MT_DLL), "重新安裝 MathType 7")

    clsid = reg_value(r"Equation.DSMT4\CLSID")
    check("Equation.DSMT4 已註冊", clsid is not None, clsid or "找不到",
          "重新安裝 MathType，或以系統管理員身分執行一次 MathType")
    for prog in ("Word.Application", "PowerPoint.Application"):
        cid = reg_value(prog + r"\CLSID")
        need = prog.startswith("Word")
        if need or cid:
            check(prog + (" 已註冊" if need else "（貼上目標，非必要）"), cid is not None or not need,
                  cid or "找不到", "安裝 Microsoft Word（桌面版）" if need else "")

    if dll_ok:
        try:
            dll = T.load_dll()
            r = dll.MTAPIConnect(1, 30)
            if check("連線到 MathType（MTAPIConnect）", r == 0, f"代碼 {r}",
                     "手動開一次 MathType 確認已啟用授權，再重試"):
                n = dll.MTGetPrefsMTDefault(None, 0)
                prefs = T.get_prefs(dll) if n > 0 else b""
                font = next((l.split(b"=", 1)[1].decode("mbcs", "replace") for l in prefs.splitlines()
                             if l.startswith(b"Text=")), "?")
                size = next((l.split(b"=", 1)[1].decode() for l in prefs.splitlines()
                             if l.startswith(b"Full=")), "?")
                check("讀取 MathType 預設偏好", n > 0, f"字型 {font}，字級 {size}")
                dll.MTAPIDisconnect()
        except OSError as e:
            check("載入 MT6.dll", False, str(e), "確認 Python 位元數與 DLL 一致")

    if full and all(results):
        out = Path(tempfile.gettempdir()) / "using_mathtype_check.docx"
        try:
            failed = T.build(out, [r"\frac{a}{b}+\text{測試}"], quiet=True)
            import comtypes.client
            wd = comtypes.client.CreateObject("Word.Application", dynamic=True)
            doc = wd.Documents.Open(str(out), False, True)
            progs = [s.OLEFormat.ProgID for s in doc.InlineShapes]
            doc.Close(0); wd.Quit(0)
            check("實際產生方程式物件", failed == 0 and progs == ["Equation.DSMT4"], f"{progs}，{out}")
        except Exception as e:
            check("實際產生方程式物件", False, str(e), "看錯誤訊息；常見原因是 Word 有對話框卡住")
    elif full:
        print("[SKIP] 前面有項目失敗，未做實際產生測試")

    print("全部通過" if all(results) else "有項目失敗")
    sys.exit(0 if all(results) else 1)


if __name__ == "__main__":
    main()
