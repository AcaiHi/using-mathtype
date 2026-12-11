package env

import (
	"errors"
	"os"
	"strings"
	"testing"
)

func TestResolveMTDir_PriorityOrder(t *testing.T) {
	// 1. Environment variable takes top priority.
	got := ResolveMTDir(`D:\Tools\MathType`, `C:\Reg\MathType`, func(string) bool { return true })
	if got != `D:\Tools\MathType` {
		t.Fatalf("env override failed: got %q", got)
	}

	// 2. Registry directory wins over common paths when exe exists.
	got = ResolveMTDir("", `D:\Custom\MathType`, func(p string) bool {
		return p == `D:\Custom\MathType\MathType.exe`
	})
	if got != `D:\Custom\MathType` {
		t.Fatalf("registry fallback failed: got %q", got)
	}

	// 3. Common Program Files (64-bit) path fallback.
	got = ResolveMTDir("", "", func(p string) bool {
		return p == `C:\Program Files\MathType\MathType.exe`
	})
	if got != `C:\Program Files\MathType` {
		t.Fatalf("common path fallback failed: got %q", got)
	}

	// 4. Default fallback when none exist.
	got = ResolveMTDir("", "", func(string) bool { return false })
	if got != CommonMTDirs[0] {
		t.Fatalf("default fallback failed: got %q, want %q", got, CommonMTDirs[0])
	}
}

func TestFilterHeadlessProcesses_ExcludesCLIAndWindowed(t *testing.T) {
	procs := []ProcessInfo{
		{Name: "MathType.exe", PID: 1001, HasWindow: false},
		{Name: "MathType.exe", PID: 1002, HasWindow: true},
		{Name: "mathtypelib.exe", PID: 1003, HasWindow: false},
		{Name: "WINWORD.EXE", PID: 1004, HasWindow: false},
		{Name: "WINWORD.EXE", PID: 1005, HasWindow: true},
		{Name: "mathtype-cli.exe", PID: 1006, HasWindow: false},
		{Name: "notepad.exe", PID: 1007, HasWindow: false},
	}

	got := FilterHeadlessProcesses(procs, IsTargetZombieProcess, 9999)
	if len(got) != 3 {
		t.Fatalf("expected 3 headless targets, got %d: %+v", len(got), got)
	}
	for _, p := range got {
		if p.Name == "mathtype-cli.exe" {
			t.Fatal("mathtype-cli.exe must never be flagged as a MathType zombie process")
		}
		if p.HasWindow {
			t.Fatalf("windowed process %+v must not be flagged", p)
		}
	}

	// MathType-only filter excludes WINWORD.EXE and selfPID.
	mtOnly := FilterHeadlessProcesses(procs, IsMathTypeZombieProcess, 1001)
	if len(mtOnly) != 1 || mtOnly[0].PID != 1003 {
		t.Fatalf("expected only PID 1003, got %+v", mtOnly)
	}
}

func TestEvaluateDesktopStat(t *testing.T) {
	const p = `C:\Windows\System32\config\systemprofile\Desktop`

	okItem := EvaluateDesktopStat(p, true, nil)
	if okItem.Status != StatusOK {
		t.Fatalf("expected OK, got %+v", okItem)
	}

	notDir := EvaluateDesktopStat(p, false, nil)
	if notDir.Status != StatusWarn || !strings.Contains(notDir.Detail, "不是資料夾") {
		t.Fatalf("expected not-dir warn, got %+v", notDir)
	}

	permItem := EvaluateDesktopStat(p, false, os.ErrPermission)
	if permItem.Status != StatusWarn || !strings.Contains(permItem.Fix, "-2146824090") {
		t.Fatalf("expected permission warn with -2146824090 fix, got %+v", permItem)
	}

	missItem := EvaluateDesktopStat(p, false, os.ErrNotExist)
	if missItem.Status != StatusWarn || !strings.Contains(missItem.Fix, "mkdir") {
		t.Fatalf("expected missing dir warn with mkdir fix, got %+v", missItem)
	}

	otherItem := EvaluateDesktopStat(p, false, errors.New("io error"))
	if otherItem.Status != StatusWarn {
		t.Fatalf("expected generic warn, got %+v", otherItem)
	}
}

func TestFormatConnectFix(t *testing.T) {
	withZombies := FormatConnectFix(-6, []ProcessInfo{
		{Name: "MathType.exe", PID: 30272},
		{Name: "mathtypelib.exe", PID: 388},
	})
	if !strings.Contains(withZombies, "MathType.exe(PID 30272)") || !strings.Contains(withZombies, "taskkill /F /PID 30272 /PID 388") {
		t.Fatalf("unexpected zombie connect fix: %s", withZombies)
	}

	noZombies := FormatConnectFix(-6, nil)
	if !strings.Contains(noZombies, "啟用授權") {
		t.Fatalf("unexpected fallback connect fix: %s", noZombies)
	}

	if got := FormatProcessList([]ProcessInfo{{Name: "WINWORD.EXE", PID: 42}}); got != "WINWORD.EXE(PID 42)" {
		t.Fatalf("unexpected process list: %s", got)
	}
	if got := FormatTaskkillCommand([]ProcessInfo{{PID: 42}, {PID: 99}}); got != "taskkill /F /PID 42 /PID 99" {
		t.Fatalf("unexpected taskkill cmd: %s", got)
	}
}

func TestRunDoctor_NonDestructiveSmoke(t *testing.T) {
	// Point MATHTYPE_DIR to a non-existent temp path so this test NEVER launches
	// MathType.exe or touches live COM during CI / unit tests.
	t.Setenv("MATHTYPE_DIR", t.TempDir())
	rep := RunDoctor(RunOptions{})
	if rep.OS == "" || rep.Arch == "" {
		t.Fatalf("expected OS/Arch populated, got %+v", rep)
	}
	if len(rep.Items) == 0 {
		t.Fatalf("expected non-empty diagnostic items")
	}
	if rep.Passed {
		t.Fatalf("expected Passed=false when MATHTYPE_DIR points to empty temp dir")
	}
}
