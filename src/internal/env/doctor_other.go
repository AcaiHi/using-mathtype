//go:build !windows

package env

import (
	"fmt"
	"runtime"
)

// RunDoctor reports platform capabilities on non-Windows systems.
// Offline LaTeX pile rewriting, MTEF v5 binary patching, and .eqp editing work natively,
// while live MathType COM / MT6.dll equation embedding requires Windows 64-bit.
func RunDoctor(_ RunOptions) Report {
	return Report{
		OS:     runtime.GOOS,
		Arch:   runtime.GOARCH,
		Passed: false,
		Items: []CheckItem{
			{
				Name:   "離線純 Go 核心（rewrite / patch-mtef / prefs）",
				Status: StatusOK,
				Detail: fmt.Sprintf("%s/%s 可直接使用離線引擎", runtime.GOOS, runtime.GOARCH),
			},
			{
				Name:   "Windows 宿主與 MathType 7 / Word COM",
				Status: StatusFail,
				Detail: fmt.Sprintf("目前為 %s/%s", runtime.GOOS, runtime.GOARCH),
				Fix:    "產生 Equation.DSMT4 Word 容器需在 Windows 64-bit 執行（WSL 環境請直接呼叫 Windows 端 mathtype-cli.exe）",
			},
		},
	}
}
