//go:build windows

package bridge

import (
	"fmt"
	"os"
	"os/exec"
)

// RunBuild invokes the minimal Windows MT6.dll + Word COM bridge after Go-side preflight validation.
func RunBuild(opts BuildOptions) error {
	script, err := FindScript(opts.BridgeScript, "tex_to_mathtype.py")
	if err != nil {
		return err
	}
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

// RunFullVerify executes the end-to-end Word + MathType verification via check_env.py --full.
func RunFullVerify(explicitScript string) error {
	script, err := FindScript(explicitScript, "check_env.py")
	if err != nil {
		return err
	}
	cmd := exec.Command("python", "-B", script, "--full")
	cmd.Stdout = os.Stdout
	cmd.Stderr = os.Stderr
	return cmd.Run()
}
