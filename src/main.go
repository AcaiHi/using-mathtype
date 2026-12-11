package main

import (
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strconv"
	"strings"

	"github.com/AcaiHi/using-mathtype/internal/bridge"
	"github.com/AcaiHi/using-mathtype/internal/env"
	"github.com/AcaiHi/using-mathtype/internal/latex"
	"github.com/AcaiHi/using-mathtype/internal/mtef"
	"github.com/AcaiHi/using-mathtype/internal/prefs"
)

// version is injected at build time via -ldflags "-X main.version=v1.0.0".
var version = "dev"

const usageText = `mathtype-cli — LaTeX / MathML to native MathType OLE (Equation.DSMT4) CLI & MTEF v5 engine

用法：
  mathtype-cli build <out.docx|out.doc> ["<latex>" ...] [--file eqs.txt] [--font Font] [--size pt] [--prefs file.eqp]
  mathtype-cli doctor [--full] [--json]       (別名: check-env)
  mathtype-cli rewrite ["<latex>"] [--file eqs.txt] [--json]
  mathtype-cli patch-mtef --in <in.mtef> --out <out.mtef> --sentinel <code>:<role> [--sentinel ...]
  mathtype-cli prefs --in <in.eqp> [--out <out.eqp>] [--font Font] [--size pt]
  mathtype-cli --version

說明：
  - build      先以純 Go 預檢所有 LaTeX 多行對齊語法，再透過 Windows MT6.dll + Word COM 橋接產出 Equation.DSMT4 公式庫。
  - doctor     純 Go 環境診斷（偵測 MathType 路徑、MT6.dll、登錄檔、64-bit systemprofile\Desktop、無主視窗僵屍程序與 MTAPIConnect）。
  - rewrite    跨平台離線測試工具：將 7 種多行環境（aligned/align/align*/split/gathered/gather/gather*）改寫為 array+哨兵。
  - patch-mtef 跨平台離線工具：修補 MTEF v5 二進位流，將單欄 MATRIX 轉為原生 PILE 並注入 0xEF00 對齊記號。
  - prefs      跨平台離線工具：修改 .eqp 偏好設定檔西文字型與字級（保留希臘字母、符號與中文字型 TextFE）。
`

func main() {
	os.Exit(run(os.Args[1:], os.Stdin, os.Stdout, os.Stderr))
}

func run(args []string, stdin io.Reader, stdout, stderr io.Writer) int {
	if len(args) == 0 {
		fmt.Fprint(stdout, usageText)
		return 0
	}

	switch args[0] {
	case "-h", "--help", "help":
		fmt.Fprint(stdout, usageText)
		return 0
	case "-v", "--version", "version":
		fmt.Fprintf(stdout, "mathtype-cli %s\n", version)
		return 0
	case "doctor", "check-env":
		return runDoctor(args[1:], stdout, stderr)
	case "rewrite":
		return runRewrite(args[1:], stdin, stdout, stderr)
	case "patch-mtef":
		return runPatchMTEF(args[1:], stdout, stderr)
	case "prefs":
		return runPrefs(args[1:], stdout, stderr)
	case "build":
		return runBuild(args[1:], stdout, stderr)
	default:
		// Convenience shorthand: if first arg looks like .docx/.doc, treat as build.
		ext := strings.ToLower(filepath.Ext(args[0]))
		if ext == ".docx" || ext == ".doc" {
			return runBuild(args, stdout, stderr)
		}
		fmt.Fprintf(stderr, "未知子命令：%s\n\n%s", args[0], usageText)
		return 2
	}
}

func runDoctor(args []string, stdout, stderr io.Writer) int {
	var full, asJSON bool
	var bridgeScript string
	for i := 0; i < len(args); i++ {
		switch args[i] {
		case "--full":
			full = true
		case "--json":
			asJSON = true
		case "--bridge-script":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--bridge-script 後面要接路徑")
				return 2
			}
			i++
			bridgeScript = args[i]
		default:
			fmt.Fprintf(stderr, "doctor 不支援參數：%s\n", args[i])
			return 2
		}
	}

	rep := env.RunDoctor(env.RunOptions{Full: full, BridgeScript: bridgeScript})

	if asJSON {
		enc := json.NewEncoder(stdout)
		enc.SetIndent("", "  ")
		_ = enc.Encode(rep)
	} else {
		for _, it := range rep.Items {
			tag := strings.ToUpper(string(it.Status))
			if it.Detail != "" {
				fmt.Fprintf(stdout, "[%s] %s：%s\n", tag, it.Name, it.Detail)
			} else {
				fmt.Fprintf(stdout, "[%s] %s\n", tag, it.Name)
			}
			if it.Status != env.StatusOK && it.Fix != "" {
				fmt.Fprintf(stdout, "       修正：%s\n", it.Fix)
			}
		}
	}

	if full {
		if !rep.Passed {
			if !asJSON {
				fmt.Fprintln(stdout, "[SKIP] 前面有項目失敗，未做實際產生測試")
			}
			return 1
		}
		if err := bridge.RunFullVerify(bridgeScript); err != nil {
			fmt.Fprintf(stderr, "[FAIL] 實際產生驗證失敗：%v\n", err)
			return 1
		}
		return 0
	}

	if !asJSON {
		if rep.Passed {
			fmt.Fprintln(stdout, "全部通過")
		} else {
			fmt.Fprintln(stdout, "有項目失敗")
		}
	}
	if rep.Passed {
		return 0
	}
	return 1
}

func runRewrite(args []string, stdin io.Reader, stdout, stderr io.Writer) int {
	var asJSON bool
	var filePath string
	var pos []string
	for i := 0; i < len(args); i++ {
		switch args[i] {
		case "--json":
			asJSON = true
		case "--file":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--file 後面要接路徑")
				return 2
			}
			i++
			filePath = args[i]
		default:
			pos = append(pos, args[i])
		}
	}

	var inputs []string
	inputs = append(inputs, pos...)
	if filePath != "" {
		eqs, err := latex.LoadEquationsFile(filePath)
		if err != nil {
			fmt.Fprintf(stderr, "讀取檔案失敗：%v\n", err)
			return 1
		}
		inputs = append(inputs, eqs...)
	}
	if len(inputs) == 0 {
		raw, err := io.ReadAll(stdin)
		if err != nil {
			fmt.Fprintf(stderr, "讀取 stdin 失敗：%v\n", err)
			return 1
		}
		s := strings.TrimSpace(string(raw))
		if s != "" {
			inputs = append(inputs, s)
		}
	}
	if len(inputs) == 0 {
		fmt.Fprintln(stderr, "請提供至少一條 LaTeX 公式（位置參數、--file 或 stdin）")
		return 2
	}

	results := make([]latex.RewriteResult, 0, len(inputs))
	for _, in := range inputs {
		res, err := latex.RewritePileEnvs(in)
		if err != nil {
			fmt.Fprintf(stderr, "改寫失敗：%v\n", err)
			return 1
		}
		results = append(results, res)
	}

	if asJSON {
		enc := json.NewEncoder(stdout)
		enc.SetIndent("", "  ")
		if len(results) == 1 {
			_ = enc.Encode(results[0])
		} else {
			_ = enc.Encode(results)
		}
		return 0
	}
	for _, res := range results {
		fmt.Fprintln(stdout, res.TeX)
	}
	return 0
}

func runPatchMTEF(args []string, stdout, stderr io.Writer) int {
	var inPath, outPath string
	var sentinels []string
	for i := 0; i < len(args); i++ {
		switch args[i] {
		case "--in":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--in 後面要接路徑")
				return 2
			}
			i++
			inPath = args[i]
		case "--out":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--out 後面要接路徑")
				return 2
			}
			i++
			outPath = args[i]
		case "--sentinel":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--sentinel 後面要接 <code>:<role>")
				return 2
			}
			i++
			sentinels = append(sentinels, args[i])
		default:
			fmt.Fprintf(stderr, "patch-mtef 不支援參數：%s\n", args[i])
			return 2
		}
	}
	if inPath == "" || outPath == "" {
		fmt.Fprintln(stderr, "patch-mtef 需要 --in 與 --out")
		return 2
	}
	roles, err := mtef.ParseSentinelSpecs(sentinels)
	if err != nil {
		fmt.Fprintf(stderr, "%v\n", err)
		return 2
	}
	raw, err := os.ReadFile(inPath)
	if err != nil {
		fmt.Fprintf(stderr, "讀取 MTEF 失敗：%v\n", err)
		return 1
	}
	patched, err := mtef.PatchPiles(raw, roles)
	if err != nil {
		fmt.Fprintf(stderr, "MTEF 修補失敗：%v\n", err)
		return 1
	}
	if err := os.MkdirAll(filepath.Dir(outPath), 0o755); err != nil {
		fmt.Fprintf(stderr, "建立輸出目錄失敗：%v\n", err)
		return 1
	}
	if err := os.WriteFile(outPath, patched, 0o644); err != nil {
		fmt.Fprintf(stderr, "寫入 MTEF 失敗：%v\n", err)
		return 1
	}
	fmt.Fprintf(stdout, "-> %s (%d -> %d bytes)\n", outPath, len(raw), len(patched))
	return 0
}

func runPrefs(args []string, stdout, stderr io.Writer) int {
	var inPath, outPath, font string
	var size float64
	for i := 0; i < len(args); i++ {
		switch args[i] {
		case "--in":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--in 後面要接路徑")
				return 2
			}
			i++
			inPath = args[i]
		case "--out":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--out 後面要接路徑")
				return 2
			}
			i++
			outPath = args[i]
		case "--font":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--font 後面要接字型名稱")
				return 2
			}
			i++
			font = args[i]
		case "--size":
			if i+1 >= len(args) {
				fmt.Fprintln(stderr, "--size 後面要接數字（pt）")
				return 2
			}
			i++
			v, err := strconv.ParseFloat(args[i], 64)
			if err != nil || v <= 0 {
				fmt.Fprintf(stderr, "無效字級：%s\n", args[i])
				return 2
			}
			size = v
		default:
			fmt.Fprintf(stderr, "prefs 不支援參數：%s\n", args[i])
			return 2
		}
	}
	if inPath == "" {
		fmt.Fprintln(stderr, "prefs 需要 --in <file.eqp>")
		return 2
	}
	raw, err := os.ReadFile(inPath)
	if err != nil {
		fmt.Fprintf(stderr, "讀取偏好檔失敗：%v\n", err)
		return 1
	}
	edited := prefs.EditPrefs(raw, font, size)
	if outPath != "" {
		if err := os.MkdirAll(filepath.Dir(outPath), 0o755); err != nil {
			fmt.Fprintf(stderr, "建立輸出目錄失敗：%v\n", err)
			return 1
		}
		if err := os.WriteFile(outPath, edited, 0o644); err != nil {
			fmt.Fprintf(stderr, "寫入偏好檔失敗：%v\n", err)
			return 1
		}
		f, s := prefs.ParseSummary(edited)
		fmt.Fprintf(stdout, "-> %s（字型 %s，字級 %s）\n", outPath, f, s)
		return 0
	}
	_, _ = stdout.Write(edited)
	return 0
}

func runBuild(args []string, stdout, stderr io.Writer) int {
	opts, err := parseBuildArgs(args)
	if err != nil {
		fmt.Fprintf(stderr, "%v\n", err)
		return 2
	}

	// Early pure-Go syntax validation before launching Word/MathType COM.
	allEqs := append([]string(nil), opts.Equations...)
	if opts.FilePath != "" {
		fileEqs, err := latex.LoadEquationsFile(opts.FilePath)
		if err != nil {
			fmt.Fprintf(stderr, "讀取公式檔失敗：%v\n", err)
			return 1
		}
		allEqs = append(allEqs, fileEqs...)
	}
	if len(allEqs) == 0 {
		fmt.Fprintln(stderr, "沒有任何 LaTeX 或 MathML 公式")
		return 2
	}
	for idx, eq := range allEqs {
		if strings.HasPrefix(strings.TrimLeft(eq, " \t\r\n"), "<") {
			continue
		}
		if _, err := latex.RewritePileEnvs(eq); err != nil {
			fmt.Fprintf(stderr, "第 %d 條公式語法預檢失敗：%v：%s\n", idx+1, err, eq)
			return 1
		}
	}

	if err := bridge.RunBuild(opts); err != nil {
		fmt.Fprintf(stderr, "產生失敗：%v\n", err)
		return 1
	}
	_ = stdout
	return 0
}

func parseBuildArgs(args []string) (bridge.BuildOptions, error) {
	var opts bridge.BuildOptions
	var pos []string
	for i := 0; i < len(args); i++ {
		switch args[i] {
		case "--file", "--font", "--size", "--prefs", "--bridge-script":
			if i+1 >= len(args) {
				return opts, fmt.Errorf("%s 後面要接值", args[i])
			}
			flag := args[i]
			i++
			val := args[i]
			switch flag {
			case "--file":
				opts.FilePath = val
			case "--font":
				opts.Font = val
			case "--size":
				v, err := strconv.ParseFloat(val, 64)
				if err != nil || v <= 0 {
					return opts, fmt.Errorf("無效的 --size 值：%s", val)
				}
				opts.Size = v
				opts.HasSize = true
			case "--prefs":
				opts.PrefsPath = val
			case "--bridge-script":
				opts.BridgeScript = val
			}
		default:
			pos = append(pos, args[i])
		}
	}
	if len(pos) == 0 {
		return opts, errors.New("缺少輸出檔案（.docx 或 .doc）")
	}
	outPath := pos[0]
	ext := strings.ToLower(filepath.Ext(outPath))
	if ext != ".docx" && ext != ".doc" {
		return opts, errors.New("輸出檔要是 .docx 或 .doc")
	}
	opts.OutPath = outPath
	opts.Equations = pos[1:]
	return opts, nil
}
