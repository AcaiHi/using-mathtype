package bridge

import (
	"os"
	"path/filepath"
	"testing"
)

func TestFindScript(t *testing.T) {
	dir := t.TempDir()
	script := filepath.Join(dir, "tex_to_mathtype.py")
	if err := os.WriteFile(script, []byte("# stub\n"), 0o644); err != nil {
		t.Fatal(err)
	}

	// Explicit path found.
	got, err := FindScript(script, "tex_to_mathtype.py")
	if err != nil || got != script {
		t.Fatalf("explicit FindScript failed: got=%q err=%v", got, err)
	}

	// Explicit missing path fails fast.
	if _, err := FindScript(filepath.Join(dir, "nope.py"), "tex_to_mathtype.py"); err == nil {
		t.Fatal("expected error for missing explicit script")
	}

	// MATHTYPE_BRIDGE_DIR env override works.
	t.Setenv("MATHTYPE_BRIDGE_DIR", dir)
	got, err = FindScript("", "tex_to_mathtype.py")
	if err != nil || got != script {
		t.Fatalf("env dir FindScript failed: got=%q err=%v", got, err)
	}
}
