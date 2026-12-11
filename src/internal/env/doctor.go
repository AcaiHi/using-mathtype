package env

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"strings"
)

// Status represents the severity of a single environment check.
type Status string

const (
	StatusOK   Status = "ok"
	StatusWarn Status = "warn"
	StatusFail Status = "fail"
	StatusSkip Status = "skip"
)

// CheckItem records one diagnostic probe outcome.
type CheckItem struct {
	Name   string `json:"name"`
	Status Status `json:"status"`
	Detail string `json:"detail,omitempty"`
	Fix    string `json:"fix,omitempty"`
}

// ProcessInfo represents a running process and whether it owns a visible top-level window.
type ProcessInfo struct {
	Name      string `json:"name"`
	PID       uint32 `json:"pid"`
	HasWindow bool   `json:"has_window"`
}

// Report aggregates all environment checks.
type Report struct {
	OS     string      `json:"os"`
	Arch   string      `json:"arch"`
	Passed bool        `json:"passed"`
	Items  []CheckItem `json:"items"`
}

// CommonMTDirs lists standard Windows MathType installation directories.
var CommonMTDirs = []string{
	`C:\Program Files (x86)\MathType`,
	`C:\Program Files\MathType`,
}

// ResolveMTDir chooses the MathType installation directory using priority:
// 1. MATHTYPE_DIR environment variable
// 2. Registry-derived directory
// 3. Common installation directories where MathType.exe exists
// 4. Default Program Files (x86)\MathType fallback.
func ResolveMTDir(envVal, regVal string, exists func(string) bool) string {
	if v := strings.TrimSpace(envVal); v != "" {
		return v
	}
	if v := strings.TrimSpace(regVal); v != "" {
		if exists == nil || exists(joinWinPath(v, "MathType.exe")) {
			return v
		}
	}
	for _, cand := range CommonMTDirs {
		if exists != nil && exists(joinWinPath(cand, "MathType.exe")) {
			return cand
		}
	}
	return CommonMTDirs[0]
}

func joinWinPath(base, leaf string) string {
	if strings.Contains(base, `\`) && !strings.Contains(base, `/`) {
		return strings.TrimRight(base, `\`) + `\` + leaf
	}
	return filepath.Join(base, leaf)
}

// IsTargetZombieProcess reports whether exeName is a MathType or Word process
// (explicitly excluding CLI binaries like mathtype-cli.exe).
func IsTargetZombieProcess(exeName string) bool {
	low := strings.ToLower(strings.TrimSpace(exeName))
	stem := strings.TrimSuffix(low, ".exe")
	return stem == "mathtype" || stem == "winword" || strings.HasPrefix(stem, "mathtypelib")
}

// IsMathTypeZombieProcess reports whether exeName is a MathType engine process
// (MathType.exe or mathtypelib*.exe), excluding mathtype-cli.exe.
func IsMathTypeZombieProcess(exeName string) bool {
	low := strings.ToLower(strings.TrimSpace(exeName))
	stem := strings.TrimSuffix(low, ".exe")
	return stem == "mathtype" || strings.HasPrefix(stem, "mathtypelib")
}

// FilterHeadlessProcesses returns processes without a visible top-level window
// that satisfy match, excluding selfPID when non-zero.
func FilterHeadlessProcesses(procs []ProcessInfo, match func(string) bool, selfPID uint32) []ProcessInfo {
	var out []ProcessInfo
	for _, p := range procs {
		if p.HasWindow || (selfPID != 0 && p.PID == selfPID) {
			continue
		}
		if match(p.Name) {
			out = append(out, p)
		}
	}
	return out
}

// EvaluateDesktopStat classifies the 64-bit systemprofile\Desktop probe result.
func EvaluateDesktopStat(path string, isDir bool, err error) CheckItem {
	const name = `64-bit systemprofile\Desktop`
	if err == nil {
		if isDir {
			return CheckItem{Name: name, Status: StatusOK, Detail: path}
		}
		return CheckItem{
			Name:   name,
			Status: StatusWarn,
			Detail: fmt.Sprintf("%s 不是資料夾", path),
			Fix:    fmt.Sprintf(`以系統管理員身分確認並建立資料夾：mkdir "%s"`, path),
		}
	}
	if errors.Is(err, os.ErrPermission) {
		return CheckItem{
			Name:   name,
			Status: StatusWarn,
			Detail: fmt.Sprintf("權限不足（非系統管理員無法讀取 %s）", path),
			Fix:    fmt.Sprintf(`若背景執行 Word SaveAs2 出現 -2146824090，請以系統管理員身分執行：mkdir "%s"`, path),
		}
	}
	if errors.Is(err, os.ErrNotExist) {
		return CheckItem{
			Name:   name,
			Status: StatusWarn,
			Detail: fmt.Sprintf("找不到 %s", path),
			Fix:    fmt.Sprintf(`非互動背景呼叫 64-bit Word SaveAs2 可能報 -2146824090；請以系統管理員身分執行：mkdir "%s"`, path),
		}
	}
	return CheckItem{
		Name:   name,
		Status: StatusWarn,
		Detail: fmt.Sprintf("無法檢查 %s（%v）", path, err),
		Fix:    fmt.Sprintf("請確認 %s 是否存在", path),
	}
}

// FormatConnectFix builds an actionable remediation message when MTAPIConnect fails.
func FormatConnectFix(rc int, zombies []ProcessInfo) string {
	if len(zombies) > 0 {
		parts := make([]string, 0, len(zombies))
		killFlags := make([]string, 0, len(zombies))
		for _, z := range zombies {
			parts = append(parts, fmt.Sprintf("%s(PID %d)", z.Name, z.PID))
			killFlags = append(killFlags, fmt.Sprintf("/PID %d", z.PID))
		}
		return fmt.Sprintf(
			"偵測到無主視窗殘留程序（%s），常見於 MTAPIConnect %d；請先執行 taskkill /F %s 後重試，或手動開一次 MathType 確認授權",
			strings.Join(parts, ", "), rc, strings.Join(killFlags, " "),
		)
	}
	return "手動開一次 MathType 確認已啟用授權，再重試"
}

// FormatProcessList formats processes as "Name(PID 123), ...".
func FormatProcessList(procs []ProcessInfo) string {
	parts := make([]string, 0, len(procs))
	for _, p := range procs {
		parts = append(parts, fmt.Sprintf("%s(PID %d)", p.Name, p.PID))
	}
	return strings.Join(parts, ", ")
}

// FormatTaskkillCommand formats a taskkill command for the given PIDs.
func FormatTaskkillCommand(procs []ProcessInfo) string {
	flags := make([]string, 0, len(procs))
	for _, p := range procs {
		flags = append(flags, fmt.Sprintf("/PID %d", p.PID))
	}
	return "taskkill /F " + strings.Join(flags, " ")
}

// RunOptions controls doctor behavior.
type RunOptions struct {
	Full         bool
	BridgeScript string
}
