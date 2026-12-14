package bridge

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"testing"
)

func TestFindScript(t *testing.T) {
	dir := t.TempDir()
	script := filepath.Join(dir, BuildScriptName)
	if err := os.WriteFile(script, []byte("# stub\n"), 0o644); err != nil {
		t.Fatal(err)
	}

	// Explicit path found.
	got, err := FindScript(script, BuildScriptName)
	if err != nil || got != script {
		t.Fatalf("explicit FindScript failed: got=%q err=%v", got, err)
	}

	// Explicit missing path fails fast.
	if _, err := FindScript(filepath.Join(dir, "nope.py"), BuildScriptName); err == nil {
		t.Fatal("expected error for missing explicit script")
	}

	// MATHTYPE_BRIDGE_DIR env override works.
	t.Setenv("MATHTYPE_BRIDGE_DIR", dir)
	got, err = FindScript("", BuildScriptName)
	if err != nil || got != script {
		t.Fatalf("env dir FindScript failed: got=%q err=%v", got, err)
	}
}

func TestEmbeddedScriptsMatchRepo(t *testing.T) {
	for _, name := range []string{BuildScriptName, CheckEnvScriptName} {
		embedded, err := EmbeddedScript(name)
		if err != nil {
			t.Fatalf("EmbeddedScript(%q) failed: %v", name, err)
		}
		if len(embedded) == 0 {
			t.Fatalf("EmbeddedScript(%q) returned empty bytes", name)
		}

		repoPath := filepath.Join("..", "..", "..", "scripts", name)
		diskBytes, err := os.ReadFile(repoPath)
		if err != nil {
			if os.IsNotExist(err) {
				continue
			}
			t.Fatalf("read repo script %q: %v", repoPath, err)
		}
		normEmbedded := bytes.ReplaceAll(embedded, []byte("\r\n"), []byte("\n"))
		normDisk := bytes.ReplaceAll(diskBytes, []byte("\r\n"), []byte("\n"))
		if !bytes.Equal(normEmbedded, normDisk) {
			t.Fatalf("embedded assets/%s drifted from scripts/%s; keep them synchronized", name, name)
		}
	}
}

func TestMaterializeEmbeddedFallbackAndCleanup(t *testing.T) {
	noDisk := func(string, string) (string, error) {
		return "", errors.New("not on disk")
	}

	// Materialize CheckEnvScriptName and verify sibling BuildScriptName is extracted alongside it.
	scriptPath, cleanup, err := materializeScript("", CheckEnvScriptName, noDisk)
	if err != nil {
		t.Fatalf("materializeScript embedded fallback failed: %v", err)
	}
	tmpDir := filepath.Dir(scriptPath)

	for _, name := range []string{CheckEnvScriptName, BuildScriptName} {
		extractedPath := filepath.Join(tmpDir, name)
		extracted, err := os.ReadFile(extractedPath)
		if err != nil {
			t.Fatalf("expected %s extracted in %s: %v", name, tmpDir, err)
		}
		want, err := EmbeddedScript(name)
		if err != nil {
			t.Fatal(err)
		}
		if !bytes.Equal(extracted, want) {
			t.Fatalf("extracted %s bytes do not match embedded asset", name)
		}
	}

	cleanup()
	if _, err := os.Stat(tmpDir); !os.IsNotExist(err) {
		t.Fatalf("expected cleanup to remove temp dir %q, stat err=%v", tmpDir, err)
	}

	// Unknown script name must fail instead of creating temp files.
	if _, _, err := materializeScript("", "nonexistent.py", noDisk); err == nil {
		t.Fatal("expected error for unknown embedded script name")
	}
}

func TestMaterializeOverridePrecedence(t *testing.T) {
	dir := t.TempDir()
	external := filepath.Join(dir, BuildScriptName)
	if err := os.WriteFile(external, []byte("# external override\n"), 0o644); err != nil {
		t.Fatal(err)
	}

	noDisk := func(string, string) (string, error) {
		return "", errors.New("not on disk")
	}

	// Explicit override takes priority and is never removed by cleanup.
	got, cleanup, err := materializeScript(external, BuildScriptName, noDisk)
	if err != nil || got != external {
		t.Fatalf("explicit override failed: got=%q err=%v", got, err)
	}
	cleanup()
	if _, err := os.Stat(external); err != nil {
		t.Fatalf("cleanup must not delete external explicit script: %v", err)
	}

	// Missing explicit override fails fast instead of falling back to embedded.
	if _, _, err := materializeScript(filepath.Join(dir, "missing.py"), BuildScriptName, noDisk); err == nil {
		t.Fatal("expected error for missing explicit override")
	}

	// Disk finder override takes priority over embedded and is never removed by cleanup.
	diskFinder := func(string, string) (string, error) { return external, nil }
	got, cleanup, err = materializeScript("", BuildScriptName, diskFinder)
	if err != nil || got != external {
		t.Fatalf("disk override failed: got=%q err=%v", got, err)
	}
	cleanup()
	if _, err := os.Stat(external); err != nil {
		t.Fatalf("cleanup must not delete disk override script: %v", err)
	}
}
