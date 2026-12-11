package main

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/AcaiHi/using-mathtype/internal/latex"
)

func TestCLI_VersionAndHelp(t *testing.T) {
	var out, errBuf bytes.Buffer
	if code := run([]string{"--version"}, strings.NewReader(""), &out, &errBuf); code != 0 {
		t.Fatalf("expected exit 0, got %d", code)
	}
	if !strings.HasPrefix(out.String(), "mathtype-cli ") {
		t.Fatalf("unexpected version output: %q", out.String())
	}

	out.Reset()
	if code := run([]string{"--help"}, strings.NewReader(""), &out, &errBuf); code != 0 {
		t.Fatalf("expected exit 0 for --help, got %d", code)
	}
	if !strings.Contains(out.String(), "patch-mtef") {
		t.Fatalf("help output missing subcommands")
	}

	out.Reset()
	errBuf.Reset()
	if code := run([]string{"unknown-cmd"}, strings.NewReader(""), &out, &errBuf); code != 2 {
		t.Fatalf("expected exit 2 for unknown command, got %d", code)
	}
}

func TestCLI_RewriteSubcommand(t *testing.T) {
	var out, errBuf bytes.Buffer
	code := run([]string{"rewrite", `\begin{aligned} x &= 1 \\ y &= 2 \end{aligned}`, "--json"}, strings.NewReader(""), &out, &errBuf)
	if code != 0 {
		t.Fatalf("rewrite failed (%d): %s", code, errBuf.String())
	}
	var res latex.RewriteResult
	if err := json.Unmarshal(out.Bytes(), &res); err != nil {
		t.Fatalf("invalid json: %v (%s)", err, out.String())
	}
	if res.SentinelRoles[0x2663] != "align" {
		t.Fatalf("expected align sentinel 0x2663, got %v", res.SentinelRoles)
	}

	// Stdin input works too.
	out.Reset()
	code = run([]string{"rewrite"}, strings.NewReader(`\begin{gather} a \\ b \end{gather}`), &out, &errBuf)
	if code != 0 || !strings.Contains(out.String(), `\begin{array}{l}`) {
		t.Fatalf("stdin rewrite failed: code=%d out=%q err=%q", code, out.String(), errBuf.String())
	}

	// Syntax error exits 1.
	out.Reset()
	errBuf.Reset()
	code = run([]string{"rewrite", `\begin{gather} a &= b \end{gather}`}, strings.NewReader(""), &out, &errBuf)
	if code != 1 {
		t.Fatalf("expected exit 1 for gather with &, got %d", code)
	}
}

func TestCLI_PatchMTEFSubcommand(t *testing.T) {
	dir := t.TempDir()
	inPath := filepath.Join(dir, "in.mtef")
	outPath := filepath.Join(dir, "out.mtef")

	// Minimal MTEF v5 header + 1x1 MATRIX with sentinel 0x2663 + END.
	raw := []byte{
		5, 1, 0, 7, 4, 'D', 'S', 'M', 'T', '7', 0, 0,
		1, 0, // top LINE
		5, 0, 1, 1, 1, 1, 1, 0, 0, // 1x1 MATRIX
		1, 0, // cell LINE
		2, 0, 0x81, 0x63, 0x26, // sentinel CHAR 0x2663
		0, // END cell LINE
		0, // END MATRIX
		0, // END top LINE
		0, // END stream
	}
	if err := os.WriteFile(inPath, raw, 0o644); err != nil {
		t.Fatal(err)
	}

	var out, errBuf bytes.Buffer
	code := run([]string{"patch-mtef", "--in", inPath, "--out", outPath, "--sentinel", "0x2663:align"}, strings.NewReader(""), &out, &errBuf)
	if code != 0 {
		t.Fatalf("patch-mtef failed (%d): %s", code, errBuf.String())
	}
	patched, err := os.ReadFile(outPath)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(patched, []byte{0x04, 0x00, 0x06, 0x01}) {
		t.Fatalf("patched MTEF missing PILE header: %x", patched)
	}
	if !bytes.Contains(patched, []byte{0x02, 0x00, 0x97, 0x00, 0xEF}) {
		t.Fatalf("patched MTEF missing 0xEF00 alignment mark: %x", patched)
	}
}

func TestCLI_PrefsSubcommand(t *testing.T) {
	dir := t.TempDir()
	inPath := filepath.Join(dir, "base.eqp")
	outPath := filepath.Join(dir, "custom.eqp")
	eqp := "[Styles]\r\nText=Arial\r\nVariable=Arial,I\r\nTextFE=PMingLiU\r\n[Sizes]\r\nFull=12 pt\r\n"
	if err := os.WriteFile(inPath, []byte(eqp), 0o644); err != nil {
		t.Fatal(err)
	}

	var out, errBuf bytes.Buffer
	code := run([]string{"prefs", "--in", inPath, "--out", outPath, "--font", "Times New Roman", "--size", "11"}, strings.NewReader(""), &out, &errBuf)
	if code != 0 {
		t.Fatalf("prefs failed (%d): %s", code, errBuf.String())
	}
	got, err := os.ReadFile(outPath)
	if err != nil {
		t.Fatal(err)
	}
	s := string(got)
	if !strings.Contains(s, "Text=Times New Roman") || !strings.Contains(s, "Full=11 pt") || !strings.Contains(s, "TextFE=PMingLiU") {
		t.Fatalf("unexpected edited eqp: %s", s)
	}
}

func TestCLI_BuildPreflightValidation(t *testing.T) {
	var out, errBuf bytes.Buffer

	// Reject bad extension before invoking bridge.
	code := run([]string{"build", "bad.txt", "E=mc^2"}, strings.NewReader(""), &out, &errBuf)
	if code != 2 || !strings.Contains(errBuf.String(), ".docx") {
		t.Fatalf("expected extension error (exit 2), got code=%d err=%q", code, errBuf.String())
	}

	// Reject invalid multiline LaTeX in pure-Go preflight BEFORE touching Word/MathType.
	errBuf.Reset()
	code = run([]string{"build", "out.docx", `\begin{aligned} a &= b &= c \end{aligned}`}, strings.NewReader(""), &out, &errBuf)
	if code != 1 || !strings.Contains(errBuf.String(), "語法預檢失敗") {
		t.Fatalf("expected preflight syntax error (exit 1), got code=%d err=%q", code, errBuf.String())
	}

	// Reject invalid size.
	errBuf.Reset()
	code = run([]string{"build", "out.docx", "E=mc^2", "--size", "-5"}, strings.NewReader(""), &out, &errBuf)
	if code != 2 {
		t.Fatalf("expected exit 2 for negative size, got %d", code)
	}

	// Reject missing value after flag.
	errBuf.Reset()
	code = run([]string{"build", "out.docx", "--font"}, strings.NewReader(""), &out, &errBuf)
	if code != 2 {
		t.Fatalf("expected exit 2 for missing flag value, got %d", code)
	}

	// Reject empty equations list.
	errBuf.Reset()
	code = run([]string{"build", "out.docx"}, strings.NewReader(""), &out, &errBuf)
	if code != 2 {
		t.Fatalf("expected exit 2 for empty equations, got %d", code)
	}

	// File preflight catches invalid equation inside --file before bridge launch.
	dir := t.TempDir()
	eqFile := filepath.Join(dir, "eqs.txt")
	if err := os.WriteFile(eqFile, []byte("<mml:math></mml:math>\n\\begin{gather} a &= b \\end{gather}\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	errBuf.Reset()
	code = run([]string{"out.docx", "--file", eqFile, "--font", "Arial", "--size", "12"}, strings.NewReader(""), &out, &errBuf)
	if code != 1 || !strings.Contains(errBuf.String(), "第 2 條公式語法預檢失敗") {
		t.Fatalf("expected preflight error on 2nd eq in file, got code=%d err=%q", code, errBuf.String())
	}
}

func TestCLI_AdditionalSubcommandBranches(t *testing.T) {
	dir := t.TempDir()
	eqFile := filepath.Join(dir, "batch.txt")
	if err := os.WriteFile(eqFile, []byte("\\begin{aligned} x &= 1 \\end{aligned}\n\\begin{gather} a \\\\ b \\end{gather}\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	var out, errBuf bytes.Buffer
	if code := run([]string{"rewrite", "--file", eqFile, "--json"}, strings.NewReader(""), &out, &errBuf); code != 0 {
		t.Fatalf("rewrite --file failed: %d %s", code, errBuf.String())
	}
	if !strings.HasPrefix(strings.TrimSpace(out.String()), "[") {
		t.Fatalf("expected JSON array for multi-equation rewrite, got: %s", out.String())
	}

	// prefs stdout mode (without --out)
	inEQP := filepath.Join(dir, "in.eqp")
	if err := os.WriteFile(inEQP, []byte("[Styles]\nText=Arial\n[Sizes]\nFull=12 pt\n"), 0o644); err != nil {
		t.Fatal(err)
	}
	out.Reset()
	if code := run([]string{"prefs", "--in", inEQP, "--font", "Georgia", "--size", "14"}, strings.NewReader(""), &out, &errBuf); code != 0 {
		t.Fatalf("prefs stdout failed: %d %s", code, errBuf.String())
	}
	if !strings.Contains(out.String(), "Text=Georgia") || !strings.Contains(out.String(), "Full=14 pt") {
		t.Fatalf("unexpected prefs stdout: %s", out.String())
	}

	// Error exits on bad flags
	for _, tc := range [][]string{
		{"doctor", "--unknown"},
		{"doctor", "--bridge-script"},
		{"patch-mtef"},
		{"patch-mtef", "--in", "a", "--out", "b", "--sentinel", "bad"},
		{"prefs"},
		{"prefs", "--in", inEQP, "--size", "notanumber"},
		{"rewrite"},
	} {
		out.Reset()
		errBuf.Reset()
		if code := run(tc, strings.NewReader(""), &out, &errBuf); code != 2 {
			t.Fatalf("args %v: expected exit 2, got %d (err=%q)", tc, code, errBuf.String())
		}
	}
}
