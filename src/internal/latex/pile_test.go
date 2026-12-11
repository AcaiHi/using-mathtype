package latex

import (
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestRewritePileEnvs_NoTargetEnvPassthrough(t *testing.T) {
	in := `\frac{a}{b} + \sqrt{c^2 + d^2}`
	res, err := RewritePileEnvs(in)
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}
	if res.TeX != in {
		t.Fatalf("got %q, want %q", res.TeX, in)
	}
	if len(res.SentinelRoles) != 0 {
		t.Fatalf("expected empty sentinel roles, got %v", res.SentinelRoles)
	}
}

func TestRewritePileEnvs_AllSevenEnvironments(t *testing.T) {
	cases := []struct {
		name     string
		input    string
		wantRole string
		wantSub  string
	}{
		{
			name:     "aligned with amp",
			input:    `\begin{aligned} f(x) &= x^2 + 1 \\ g(x) &= 2x \end{aligned}`,
			wantRole: "align",
			wantSub:  `\begin{array}{l} f(x) \clubsuit = x^2 + 1 \\ g(x) \clubsuit = 2x \end{array}`,
		},
		{
			name:     "align with amp",
			input:    `\begin{align} a &= b \\ c &= d \end{align}`,
			wantRole: "align",
			wantSub:  `\begin{array}{l} a \clubsuit = b \\ c \clubsuit = d \end{array}`,
		},
		{
			name:     "align* without amp defaults to right",
			input:    `\begin{align*} x + y = 1 \\ x - y = 2 \end{align*}`,
			wantRole: "right",
			wantSub:  `\begin{array}{l} \clubsuit x + y = 1 \\ x - y = 2 \end{array}`,
		},
		{
			name:     "split with amp",
			input:    `\begin{split} S &= a + b \\ &+ c + d \end{split}`,
			wantRole: "align",
			wantSub:  `\begin{array}{l} S \clubsuit = a + b \\ \clubsuit + c + d \end{array}`,
		},
		{
			name:     "gathered centered",
			input:    `\begin{gathered}[t] a = 1 \\ b = 2 \end{gathered}`,
			wantRole: "center",
			wantSub:  `\begin{array}{l} \clubsuit a = 1 \\ b = 2 \end{array}`,
		},
		{
			name:     "gather centered",
			input:    `\begin{gather} E = mc^2 \\ F = ma \end{gather}`,
			wantRole: "center",
			wantSub:  `\begin{array}{l} \clubsuit E = mc^2 \\ F = ma \end{array}`,
		},
		{
			name:     "gather* centered with trailing newline",
			input:    `\begin{gather*} \alpha + \beta = 1 \\*[4pt] \gamma = 2 \\ \end{gather*}`,
			wantRole: "center",
			wantSub:  `\begin{array}{l} \clubsuit \alpha + \beta = 1 \\ \gamma = 2 \end{array}`,
		},
	}

	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			res, err := RewritePileEnvs(tc.input)
			if err != nil {
				t.Fatalf("unexpected error: %v", err)
			}
			if res.TeX != tc.wantSub {
				t.Fatalf("TeX mismatch:\n got: %q\nwant: %q", res.TeX, tc.wantSub)
			}
			if got := res.SentinelRoles[0x2663]; got != tc.wantRole {
				t.Fatalf("sentinel role got %q, want %q (all=%v)", got, tc.wantRole, res.SentinelRoles)
			}
		})
	}
}

func TestRewritePileEnvs_NestedCasesAndCJK(t *testing.T) {
	in := `\begin{aligned}[b] f(x) &= \begin{cases} 1, & \text{若 } x \ge 0 \\ 0, & \text{否則} \end{cases} \\ g(x) &= x \& y \end{aligned}`
	res, err := RewritePileEnvs(in)
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}
	if !strings.Contains(res.TeX, `\begin{cases} 1, & \text{若 } x \ge 0 \\ 0, & \text{否則} \end{cases}`) {
		t.Fatalf("nested cases was corrupted: %s", res.TeX)
	}
	if !strings.Contains(res.TeX, `x \& y`) {
		t.Fatalf("escaped ampersand was corrupted: %s", res.TeX)
	}
	if res.SentinelRoles[0x2663] != "align" {
		t.Fatalf("expected align sentinel 0x2663, got %v", res.SentinelRoles)
	}
}

func TestRewritePileEnvs_SentinelCollisionFallback(t *testing.T) {
	in := `\clubsuit + \begin{aligned} x &= 1 \\ y &= 2 \end{aligned}`
	res, err := RewritePileEnvs(in)
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}
	if !strings.Contains(res.TeX, `\spadesuit`) {
		t.Fatalf("expected fallback to \\spadesuit, got %s", res.TeX)
	}
	if res.SentinelRoles[0x2660] != "align" {
		t.Fatalf("expected sentinel 0x2660=align, got %v", res.SentinelRoles)
	}
}

func TestRewritePileEnvs_ErrorCases(t *testing.T) {
	cases := []struct {
		name    string
		input   string
		wantErr string
	}{
		{
			name:    "multiple amps in aligned row",
			input:   `\begin{aligned} a &= b &= c \end{aligned}`,
			wantErr: "每列最多只支援一個對齊點",
		},
		{
			name:    "amp in gather",
			input:   `\begin{gather} a &= b \end{gather}`,
			wantErr: "不支援對齊記號",
		},
		{
			name:    "unclosed environment",
			input:   `\begin{aligned} a &= b`,
			wantErr: "未閉合",
		},
		{
			name:    "mismatched environment",
			input:   `\begin{aligned} a &= b \end{gathered}`,
			wantErr: "不配對",
		},
		{
			name:    "sentinel pool exhausted",
			input:   `\clubsuit \spadesuit \diamondsuit \heartsuit \begin{aligned} x &= 1 \end{aligned}`,
			wantErr: "無法保留 MTEF 哨兵",
		},
	}

	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			_, err := RewritePileEnvs(tc.input)
			if err == nil {
				t.Fatalf("expected error containing %q, got nil", tc.wantErr)
			}
			if !strings.Contains(err.Error(), tc.wantErr) {
				t.Fatalf("error %q does not contain %q", err.Error(), tc.wantErr)
			}
		})
	}
}

func TestCJKPlaceholdersAndMathMLSpaces(t *testing.T) {
	tex := `\text{總成本} = \sum_{i=1}^{n} c_i + \text{懲罰項}`
	if !HasNonASCII(tex) {
		t.Fatal("expected HasNonASCII true")
	}
	if HasNonASCII(`E = mc^2`) {
		t.Fatal("expected HasNonASCII false for ASCII")
	}

	ascii, runs := ReplaceCJKWithPlaceholders(tex)
	if HasNonASCII(ascii) {
		t.Fatalf("ascii output still has non-ASCII: %s", ascii)
	}
	if len(runs) != 2 || runs[0] != "總成本" || runs[1] != "懲罰項" {
		t.Fatalf("unexpected runs: %v", runs)
	}

	rawMML := `<mml:math><mml:mtext>QZQ0QZ&#x00A0;&#x2003;QZQ1QZ</mml:mtext><mml:mtext>&#x00A0;&#x00A0;</mml:mtext></mml:math>`
	restored, err := RestoreCJKInMathML(rawMML, runs)
	if err != nil {
		t.Fatalf("unexpected restore error: %v", err)
	}
	if !strings.Contains(restored, `<mml:mtext>總成本</mml:mtext><mml:mspace width="1.250em"/><mml:mtext>懲罰項</mml:mtext>`) {
		t.Fatalf("unexpected MathML restore: %s", restored)
	}
	if !strings.Contains(restored, `<mml:mspace width="0.500em"/>`) {
		t.Fatalf("expected pure-space mtext converted to 0.500em mspace: %s", restored)
	}

	// Missing placeholder triggers clear guidance error.
	_, err = RestoreCJKInMathML(`<mml:math><mml:mi>x</mml:mi></mml:math>`, runs)
	if err == nil || !strings.Contains(err.Error(), `\text{...}`) {
		t.Fatalf("expected \\text{...} error, got %v", err)
	}
}

func TestLoadEquationsFile_UTF8BOMAndComments(t *testing.T) {
	dir := t.TempDir()
	fp := filepath.Join(dir, "eqs.txt")
	content := "\uFEFF# comment line\n\n  E = mc^2  \n# another comment\n\\frac{a}{b}\n"
	if err := os.WriteFile(fp, []byte(content), 0o644); err != nil {
		t.Fatal(err)
	}
	eqs, err := LoadEquationsFile(fp)
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}
	if len(eqs) != 2 || eqs[0] != "E = mc^2" || eqs[1] != `\frac{a}{b}` {
		t.Fatalf("unexpected equations: %#v", eqs)
	}
}
