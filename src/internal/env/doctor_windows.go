//go:build windows

package env

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"syscall"
	"unsafe"

	"github.com/AcaiHi/using-mathtype/internal/prefs"
)

var (
	user32                   = syscall.NewLazyDLL("user32.dll")
	procEnumWindows          = user32.NewProc("EnumWindows")
	procIsWindowVisible      = user32.NewProc("IsWindowVisible")
	procGetWindowThreadPID   = user32.NewProc("GetWindowThreadProcessId")
)

func regReadString(root syscall.Handle, subkey, valueName string) (string, bool) {
	sk, err := syscall.UTF16PtrFromString(subkey)
	if err != nil {
		return "", false
	}
	var h syscall.Handle
	if err := syscall.RegOpenKeyEx(root, sk, 0, syscall.KEY_READ, &h); err != nil {
		return "", false
	}
	defer syscall.RegCloseKey(h)

	var vn *uint16
	if valueName != "" {
		vn, err = syscall.UTF16PtrFromString(valueName)
		if err != nil {
			return "", false
		}
	}
	var typ uint32
	var n uint32
	if err := syscall.RegQueryValueEx(h, vn, nil, &typ, nil, &n); err != nil || n == 0 {
		return "", false
	}
	buf := make([]uint16, (n+1)/2)
	if err := syscall.RegQueryValueEx(h, vn, nil, &typ, (*byte)(unsafe.Pointer(&buf[0])), &n); err != nil {
		return "", false
	}
	return strings.TrimRight(syscall.UTF16ToString(buf), "\x00"), true
}

func detectMTDirFromRegistry() string {
	candidates := []struct {
		root   syscall.Handle
		subkey string
		val    string
	}{
		{syscall.HKEY_CLASSES_ROOT, `Equation.DSMT4\protocol\StdFileEditing\server`, ""},
		{syscall.HKEY_LOCAL_MACHINE, `SOFTWARE\WOW6432Node\Design Science\DSMT6\Directories`, "AppDir"},
		{syscall.HKEY_LOCAL_MACHINE, `SOFTWARE\Design Science\DSMT6\Directories`, "AppDir"},
	}
	for _, c := range candidates {
		raw, ok := regReadString(c.root, c.subkey, c.val)
		if !ok {
			continue
		}
		raw = strings.Trim(strings.TrimSpace(raw), `"`)
		if raw == "" {
			continue
		}
		cand := raw
		if strings.HasSuffix(strings.ToLower(raw), ".exe") {
			cand = filepath.Dir(raw)
		}
		if _, err := os.Stat(filepath.Join(cand, "MathType.exe")); err == nil {
			return cand
		}
	}
	return ""
}

func visibleWindowPIDs() map[uint32]bool {
	pids := make(map[uint32]bool)
	cb := syscall.NewCallback(func(hwnd uintptr, _ uintptr) uintptr {
		vis, _, _ := procIsWindowVisible.Call(hwnd)
		if vis != 0 {
			var pid uint32
			procGetWindowThreadPID.Call(hwnd, uintptr(unsafe.Pointer(&pid)))
			if pid != 0 {
				pids[pid] = true
			}
		}
		return 1
	})
	procEnumWindows.Call(cb, 0)
	return pids
}

func listProcesses() ([]ProcessInfo, error) {
	snap, err := syscall.CreateToolhelp32Snapshot(syscall.TH32CS_SNAPPROCESS, 0)
	if err != nil {
		return nil, err
	}
	defer syscall.CloseHandle(snap)

	windowed := visibleWindowPIDs()
	var pe syscall.ProcessEntry32
	pe.Size = uint32(unsafe.Sizeof(pe))
	if err := syscall.Process32First(snap, &pe); err != nil {
		return nil, err
	}
	var procs []ProcessInfo
	for {
		name := syscall.UTF16ToString(pe.ExeFile[:])
		procs = append(procs, ProcessInfo{
			Name:      name,
			PID:       pe.ProcessID,
			HasWindow: windowed[pe.ProcessID],
		})
		if err := syscall.Process32Next(snap, &pe); err != nil {
			break
		}
	}
	return procs, nil
}

func probeMT6DLL(dllPath string) (rc int, prefsBytes []byte, err error) {
	dll := syscall.NewLazyDLL(dllPath)
	if err := dll.Load(); err != nil {
		return -1, nil, err
	}
	connect := dll.NewProc("MTAPIConnect")
	disconnect := dll.NewProc("MTAPIDisconnect")
	getDefault := dll.NewProc("MTGetPrefsMTDefault")

	r1, _, _ := connect.Call(1, 30)
	rc = int(int32(r1))
	if rc != 0 {
		return rc, nil, nil
	}
	defer disconnect.Call()

	n1, _, _ := getDefault.Call(0, 0)
	size := int(int32(n1))
	if size > 0 {
		buf := make([]byte, size+1)
		getDefault.Call(uintptr(unsafe.Pointer(&buf[0])), uintptr(size+1))
		if idx := strings.IndexByte(string(buf), 0); idx >= 0 {
			prefsBytes = buf[:idx]
		} else {
			prefsBytes = buf
		}
	}
	return 0, prefsBytes, nil
}

// RunDoctor executes Windows native environment checks for using-mathtype.
func RunDoctor(opts RunOptions) Report {
	rep := Report{
		OS:     runtime.GOOS,
		Arch:   runtime.GOARCH,
		Passed: true,
	}
	add := func(item CheckItem) {
		if item.Status == StatusFail {
			rep.Passed = false
		}
		rep.Items = append(rep.Items, item)
	}

	add(CheckItem{Name: "Windows 64-bit", Status: func() Status {
		if runtime.GOARCH == "amd64" {
			return StatusOK
		}
		return StatusFail
	}(), Detail: fmt.Sprintf("%s/%s", runtime.GOOS, runtime.GOARCH), Fix: "請使用 64 位元 Windows 與 amd64 執行檔"})

	exists := func(p string) bool {
		_, err := os.Stat(p)
		return err == nil
	}
	mtDir := ResolveMTDir(os.Getenv("MATHTYPE_DIR"), detectMTDirFromRegistry(), exists)
	mtExe := filepath.Join(mtDir, "MathType.exe")
	mtDLL := filepath.Join(mtDir, "System", "64", "MT6.dll")

	if exists(mtExe) {
		add(CheckItem{Name: "MathType 安裝", Status: StatusOK, Detail: mtDir})
	} else {
		add(CheckItem{Name: "MathType 安裝", Status: StatusFail, Detail: mtDir, Fix: "安裝 MathType 7，或設定 MATHTYPE_DIR 環境變數指向安裝目錄"})
	}

	dllOK := exists(mtDLL)
	if dllOK {
		add(CheckItem{Name: "MathType SDK（MT6.dll）", Status: StatusOK, Detail: mtDLL})
	} else {
		add(CheckItem{Name: "MathType SDK（MT6.dll）", Status: StatusFail, Detail: mtDLL, Fix: "重新安裝 MathType 7"})
	}

	if clsid, ok := regReadString(syscall.HKEY_CLASSES_ROOT, `Equation.DSMT4\CLSID`, ""); ok && clsid != "" {
		add(CheckItem{Name: "Equation.DSMT4 已註冊", Status: StatusOK, Detail: clsid})
	} else {
		add(CheckItem{Name: "Equation.DSMT4 已註冊", Status: StatusFail, Detail: "找不到", Fix: "重新安裝 MathType，或以系統管理員身分執行一次 MathType"})
	}

	if clsid, ok := regReadString(syscall.HKEY_CLASSES_ROOT, `Word.Application\CLSID`, ""); ok && clsid != "" {
		add(CheckItem{Name: "Word.Application 已註冊", Status: StatusOK, Detail: clsid})
	} else {
		add(CheckItem{Name: "Word.Application 已註冊", Status: StatusFail, Detail: "找不到", Fix: "安裝 Microsoft Word（桌面版）"})
	}

	if clsid, ok := regReadString(syscall.HKEY_CLASSES_ROOT, `PowerPoint.Application\CLSID`, ""); ok && clsid != "" {
		add(CheckItem{Name: "PowerPoint.Application（貼上目標，非必要）", Status: StatusOK, Detail: clsid})
	}

	// Check Python + comtypes bridge availability.
	pyCmd := exec.Command("python", "-c", "import comtypes, struct; print(struct.calcsize('P')*8, comtypes.__version__)")
	if out, err := pyCmd.Output(); err == nil {
		fields := strings.Fields(strings.TrimSpace(string(out)))
		if len(fields) >= 2 && fields[0] == "64" {
			add(CheckItem{Name: "Word COM 橋接（64-bit Python + comtypes）", Status: StatusOK, Detail: fmt.Sprintf("64-bit, comtypes %s", fields[1])})
		} else {
			add(CheckItem{Name: "Word COM 橋接（64-bit Python + comtypes）", Status: StatusFail, Detail: strings.TrimSpace(string(out)), Fix: "請改用 64 位元 Python 並執行 pip install comtypes"})
		}
	} else {
		add(CheckItem{Name: "Word COM 橋接（64-bit Python + comtypes）", Status: StatusFail, Detail: "無法載入 comtypes", Fix: "安裝 64 位元 Python 3 並執行 pip install comtypes"})
	}

	// 64-bit systemprofile\Desktop check.
	sysRoot := os.Getenv("SystemRoot")
	if sysRoot == "" {
		sysRoot = `C:\Windows`
	}
	desktopPath := filepath.Join(sysRoot, "System32", "config", "systemprofile", "Desktop")
	st, statErr := os.Stat(desktopPath)
	isDir := statErr == nil && st.IsDir()
	add(EvaluateDesktopStat(desktopPath, isDir, statErr))

	// Headless zombie process detection (pure Go Win32 Toolhelp32 + EnumWindows).
	selfPID := uint32(os.Getpid())
	procs, procErr := listProcesses()
	if procErr == nil {
		zombies := FilterHeadlessProcesses(procs, IsTargetZombieProcess, selfPID)
		if len(zombies) > 0 {
			add(CheckItem{
				Name:   "無主視窗背景程序（MathType / WINWORD）",
				Status: StatusWarn,
				Detail: FormatProcessList(zombies),
				Fix:    fmt.Sprintf("若 MTAPIConnect 回傳 -6 或 Word COM 卡死，請先確認無未存檔文件後清理：%s", FormatTaskkillCommand(zombies)),
			})
		} else {
			add(CheckItem{Name: "無主視窗背景程序（MathType / WINWORD）", Status: StatusOK, Detail: "無殘留"})
		}
	}

	// Direct pure-Go MT6.dll probe.
	if dllOK {
		rc, rawPrefs, err := probeMT6DLL(mtDLL)
		if err != nil {
			add(CheckItem{Name: "載入 MT6.dll", Status: StatusFail, Detail: err.Error(), Fix: "確認系統架構為 64 位元且 MT6.dll 未損毀"})
		} else if rc != 0 {
			latestProcs, _ := listProcesses()
			mtZombies := FilterHeadlessProcesses(latestProcs, IsMathTypeZombieProcess, selfPID)
			add(CheckItem{
				Name:   "連線到 MathType（MTAPIConnect）",
				Status: StatusFail,
				Detail: fmt.Sprintf("代碼 %d", rc),
				Fix:    FormatConnectFix(rc, mtZombies),
			})
		} else {
			add(CheckItem{Name: "連線到 MathType（MTAPIConnect）", Status: StatusOK, Detail: "代碼 0"})
			if len(rawPrefs) > 0 {
				font, size := prefs.ParseSummary(rawPrefs)
				add(CheckItem{Name: "讀取 MathType 預設偏好", Status: StatusOK, Detail: fmt.Sprintf("字型 %s，字級 %s", font, size)})
			} else {
				add(CheckItem{Name: "讀取 MathType 預設偏好", Status: StatusFail, Detail: "回傳空設定"})
			}
		}
	}

	return rep
}
