package bridge

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
)

// BuildOptions describes arguments for building a MathType Word container.
type BuildOptions struct {
	OutPath      string
	Equations    []string
	FilePath     string
	Font         string
	Size         float64
	HasSize      bool
	PrefsPath    string
	BridgeScript string
}

// FindScript locates a Python bridge script (e.g., tex_to_mathtype.py or check_env.py)
// checking explicit override, MATHTYPE_BRIDGE_DIR, executable-relative ../scripts, and ./scripts.
func FindScript(explicit, scriptName string) (string, error) {
	if explicit != "" {
		if _, err := os.Stat(explicit); err == nil {
			return explicit, nil
		}
		return "", fmt.Errorf("找不到指定的橋接腳本：%s", explicit)
	}
	var candidates []string
	if envDir := os.Getenv("MATHTYPE_BRIDGE_DIR"); envDir != "" {
		candidates = append(candidates, filepath.Join(envDir, scriptName))
	}
	if exe, err := os.Executable(); err == nil {
		exeDir := filepath.Dir(exe)
		candidates = append(candidates,
			filepath.Join(exeDir, "..", "scripts", scriptName),
			filepath.Join(exeDir, "scripts", scriptName),
		)
	}
	candidates = append(candidates, filepath.Join("scripts", scriptName))
	for _, c := range candidates {
		if abs, err := filepath.Abs(c); err == nil {
			if _, err := os.Stat(abs); err == nil {
				return abs, nil
			}
		}
	}
	return "", errors.New("找不到 Windows COM 橋接腳本 scripts/" + scriptName + "（請確認 repo 完整或設定 MATHTYPE_BRIDGE_DIR）")
}
