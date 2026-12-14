"""check_env.py — 檢查本機能不能用 tex_to_mathtype.py 產生 MathType 方程式物件。

用法：python check_env.py [--full]
  預設只檢查檔案、登錄、背景僵屍程序、systemprofile\\Desktop 與 MathType 連線，不開 Word。
  --full 另外實際產生一份含一條公式的暫存 docx，確認整條流程可用（約 10 到 30 秒）。
每一項印 [OK]、[WARN] 或 [FAIL]，失敗附修正方法；無 [FAIL] 時結束碼為 0。
"""
import os, platform, stat, struct, sys, tempfile
from pathlib import Path

try:
    import winreg
except ImportError:
    winreg = None

sys.path.insert(0, str(Path(__file__).parent))
import tex_to_mathtype as T

results = []


def check(name, ok, detail="", fix="", warn_only=False):
    tag = "OK" if ok else ("WARN" if warn_only else "FAIL")
    if not warn_only:
        results.append(ok)
    print(f"[{tag}] {name}" + (f"：{detail}" if detail else ""))
    if not ok and fix:
        print(f"       修正：{fix}")
    return ok


def reg_value(path, name=""):
    if winreg is None:
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, path) as k:
            return winreg.QueryValueEx(k, name)[0]
    except OSError:
        return None


def check_systemprofile_desktop(desktop_path=None):
    """檢查 64-bit systemprofile\\Desktop，避免非互動 Word 背景 SaveAs2 報錯 -2146824090。"""
    p = Path(desktop_path) if desktop_path is not None else (
        Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "config" / "systemprofile" / "Desktop"
    )
    try:
        st = os.stat(p)
        if stat.S_ISDIR(st.st_mode):
            return "ok", str(p), ""
        return "warn", f"{p} 不是資料夾", f'以系統管理員身分確認並建立資料夾：mkdir "{p}"'
    except PermissionError:
        return (
            "warn",
            f"權限不足（非系統管理員無法讀取 {p}）",
            f'若背景執行 Word SaveAs2 出現 -2146824090，請以系統管理員身分執行：mkdir "{p}"',
        )
    except FileNotFoundError:
        return (
            "warn",
            f"找不到 {p}",
            f'非互動背景呼叫 64-bit Word SaveAs2 可能報 -2146824090；請以系統管理員身分執行：mkdir "{p}"',
        )
    except OSError as e:
        return "warn", f"無法檢查 {p}（{e}）", f'請確認 {p} 是否存在'


def main():
    for f in (sys.stdout, sys.stderr):
        f.reconfigure(encoding="utf-8")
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

    mt_dir = T.detect_mt_dir()
    mt_dll = T.get_mt_dll(mt_dir)
    exe = mt_dir / "MathType.exe"
    check("MathType 安裝", exe.exists(), str(mt_dir),
          "安裝 MathType 7，或設定 MATHTYPE_DIR 環境變數指向安裝目錄")
    dll_ok = check("MathType SDK（MT6.dll）", mt_dll.exists(), str(mt_dll), "重新安裝 MathType 7")

    clsid = reg_value(r"Equation.DSMT4\CLSID")
    check("Equation.DSMT4 已註冊", clsid is not None, clsid or "找不到",
          "重新安裝 MathType，或以系統管理員身分執行一次 MathType")
    for prog in ("Word.Application", "PowerPoint.Application"):
        cid = reg_value(prog + r"\CLSID")
        need = prog.startswith("Word")
        if need or cid:
            check(prog + (" 已註冊" if need else "（貼上目標，非必要）"), cid is not None or not need,
                  cid or "找不到", "安裝 Microsoft Word（桌面版）" if need else "")

    if sys.platform == "win32":
        sp_status, sp_detail, sp_fix = check_systemprofile_desktop()
        check("64-bit systemprofile\\Desktop", sp_status == "ok", sp_detail, sp_fix, warn_only=True)

        zombies = T.find_headless_processes(("mathtype", "mathtypelib", "winword"))
        if zombies:
            zdetail = ", ".join(f"{n}(PID {p})" for n, p in zombies)
            pids_cmd = " ".join(f"/PID {p}" for _, p in zombies)
            check("無主視窗背景程序（MathType / WINWORD）", False, zdetail,
                  f"若 MTAPIConnect 回傳 -6 或 Word COM 卡死，請先確認無未存檔文件後清理：taskkill /F {pids_cmd}",
                  warn_only=True)
        else:
            check("無主視窗背景程序（MathType / WINWORD）", True, "無殘留")

    if dll_ok:
        try:
            dll = T.load_dll(mt_dir)
            r = dll.MTAPIConnect(1, 30)
            mt_fix = "手動開一次 MathType 確認已啟用授權，再重試"
            if r != 0:
                mt_zombies = T.find_headless_processes(("mathtype", "mathtypelib"))
                if mt_zombies:
                    zstr = ", ".join(f"{n}(PID {p})" for n, p in mt_zombies)
                    pids_cmd = " ".join(f"/PID {p}" for _, p in mt_zombies)
                    mt_fix = (
                        f"偵測到無主視窗殘留程序（{zstr}），常見於 MTAPIConnect -6；"
                        f"請先執行 taskkill /F {pids_cmd} 後重試，或手動開一次 MathType 確認授權"
                    )
            if check("連線到 MathType（MTAPIConnect）", r == 0, f"代碼 {r}", mt_fix):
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
        wd = doc = None
        new_pids = set()
        try:
            failed = T.build(out, [r"\frac{a}{b}+\text{測試}"], quiet=True)
            import comtypes.client
            pids_before = T._winword_pids()
            wd = comtypes.client.CreateObject("Word.Application", dynamic=True)
            new_pids = T._winword_pids() - pids_before
            wd.DisplayAlerts = 0
            doc = wd.Documents.Open(str(out), False, True)
            progs = [s.OLEFormat.ProgID for s in doc.InlineShapes]
            check("實際產生方程式物件", failed == 0 and progs == ["Equation.DSMT4"], f"{progs}，{out}")
        except Exception as e:
            check("實際產生方程式物件", False, str(e), "看錯誤訊息；常見原因是 Word 有對話框卡住")
        finally:
            if doc is not None:
                try: doc.Close(0)
                except Exception: pass
            if wd is not None:
                try: wd.Quit(0)
                except Exception: pass
            T._cleanup_new_winword(new_pids)
    elif full:
        print("[SKIP] 前面有項目失敗，未做實際產生測試")

    print("全部通過" if all(results) else "有項目失敗")
    sys.exit(0 if all(results) else 1)


if __name__ == "__main__":
    main()
