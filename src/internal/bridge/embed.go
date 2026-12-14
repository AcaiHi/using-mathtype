package bridge

import (
	"embed"
	"fmt"
	"io/fs"
	"os"
	"path/filepath"
	"strings"
)

const (
	// BuildScriptName is this skill's own minimal MT6.dll + Word COM bridge script.
	BuildScriptName = "tex_to_mathtype.py" // skill-lint:allow:no-cross-skill-python
	// CheckEnvScriptName is this skill's own end-to-end verification bridge script.
	CheckEnvScriptName = "check_env.py"
)

//go:embed assets/*.py
var embeddedAssets embed.FS

// EmbeddedScript returns the bytes of an embedded bridge script by filename.
func EmbeddedScript(name string) ([]byte, error) {
	return fs.ReadFile(embeddedAssets, "assets/"+name)
}

// MaterializeScript resolves a bridge script path and returns a cleanup function.
// Precedence:
//  1. explicit path (--bridge-script): must exist on disk, fails fast otherwise.
//  2. disk override via MATHTYPE_BRIDGE_DIR or adjacent scripts/<scriptName>.
//  3. embedded fallback extracted into a temporary directory (all bundled scripts together
//     so helper imports resolve) and removed when cleanup() is invoked.
func MaterializeScript(explicit, scriptName string) (string, func(), error) {
	return materializeScript(explicit, scriptName, FindScript)
}

func materializeScript(explicit, scriptName string, finder func(string, string) (string, error)) (string, func(), error) {
	noop := func() {}
	explicit = strings.TrimSpace(explicit)
	if explicit != "" {
		st, err := os.Stat(explicit)
		if err != nil || st.IsDir() {
			return "", noop, fmt.Errorf("找不到指定的橋接腳本：%s", explicit)
		}
		if abs, err := filepath.Abs(explicit); err == nil {
			return abs, noop, nil
		}
		return explicit, noop, nil
	}

	if finder != nil {
		if diskPath, err := finder("", scriptName); err == nil && diskPath != "" {
			return diskPath, noop, nil
		}
	}

	entries, err := fs.ReadDir(embeddedAssets, "assets")
	if err != nil || len(entries) == 0 {
		return "", noop, fmt.Errorf("內嵌橋接腳本不可用，請設定 MATHTYPE_BRIDGE_DIR 或指定 --bridge-script")
	}

	// Verify requested script exists in embedded bundle before creating temp files.
	if _, err := EmbeddedScript(scriptName); err != nil {
		return "", noop, fmt.Errorf("內嵌橋接腳本缺少 %s：%w", scriptName, err)
	}

	tmpDir, err := os.MkdirTemp("", "mathtype-bridge-*")
	if err != nil {
		return "", noop, fmt.Errorf("建立內嵌橋接暫存目錄失敗：%w", err)
	}
	for _, entry := range entries {
		if entry.IsDir() {
			continue
		}
		data, err := fs.ReadFile(embeddedAssets, "assets/"+entry.Name())
		if err != nil {
			_ = os.RemoveAll(tmpDir)
			return "", noop, fmt.Errorf("讀取內嵌橋接檔 %s 失敗：%w", entry.Name(), err)
		}
		dst := filepath.Join(tmpDir, entry.Name())
		if err := os.WriteFile(dst, data, 0o600); err != nil {
			_ = os.RemoveAll(tmpDir)
			return "", noop, fmt.Errorf("解壓內嵌橋接檔 %s 失敗：%w", entry.Name(), err)
		}
	}

	cleanup := func() {
		_ = os.RemoveAll(tmpDir)
	}
	return filepath.Join(tmpDir, scriptName), cleanup, nil
}
