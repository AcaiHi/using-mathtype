//go:build !windows

package bridge

import "errors"

// RunBuild returns a clear platform guidance error on non-Windows hosts.
func RunBuild(_ BuildOptions) error {
	return errors.New("build 子命令需要 Windows 64-bit、Microsoft Word 與 MathType 7（MT6.dll）；非 Windows 環境可使用 rewrite、patch-mtef、prefs 離線引擎，或在 WSL 呼叫 Windows 端 mathtype-cli.exe")
}

// RunFullVerify returns a clear platform guidance error on non-Windows hosts.
func RunFullVerify(_ string) error {
	return errors.New("doctor --full 需要 Windows 64-bit、Microsoft Word 與 MathType 7")
}
