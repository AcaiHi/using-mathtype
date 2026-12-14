//go:build windows

package bridge

import (
	"fmt"
	"os"
	"os/exec"
)

// RunBuild invokes the minimal Windows MT6.dll + Word COM bridge after Go-side preflight validation.
func RunBuild(opts BuildOptions) error {
	script, cleanup, err := MaterializeScript(opts.BridgeScript, BuildScriptName)
	if err != nil {
		return err
	}
	defer cleanup()
	args := []string{"-B", script, opts.OutPath}
	args = append(args, opts.Equations...)
	if opts.FilePath != "" {
		args = append(args, "--file", opts.FilePath)
	}
	if opts.Font != "" {
		args = append(args, "--font", opts.Font)
	}
	if opts.HasSize {
		args = append(args, "--size", fmt.Sprintf("%g", opts.Size))
	}
	if opts.PrefsPath != "" {
		args = append(args, "--prefs", opts.PrefsPath)
	}
	cmd := exec.Command("python", args...)
	cmd.Stdout = os.Stdout
	cmd.Stderr = os.Stderr
	cmd.Stdin = os.Stdin
	return cmd.Run()
}

// RunFullVerify executes the end-to-end Word + MathType verification via the bundled check_env bridge.
func RunFullVerify(explicitScript string) error {
	script, cleanup, err := MaterializeScript(explicitScript, CheckEnvScriptName)
	if err != nil {
		return err
	}
	defer cleanup()
	cmd := exec.Command("python", "-B", script, "--full")
	cmd.Stdout = os.Stdout
	cmd.Stderr = os.Stderr
	return cmd.Run()
}
