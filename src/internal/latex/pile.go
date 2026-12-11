package latex

import (
	"bufio"
	"fmt"
	"os"
	"regexp"
	"strconv"
	"strings"
)

// Sentinel defines a rare LaTeX symbol paired with its Unicode/MTCode value
// used temporarily during array-to-PILE MTEF v5 rewriting.
type Sentinel struct {
	Cmd  string
	Code uint16
}

// SentinelPool lists candidate marker symbols selected only if absent from input TeX.
var SentinelPool = []Sentinel{
	{Cmd: `\clubsuit`, Code: 0x2663},
	{Cmd: `\spadesuit`, Code: 0x2660},
	{Cmd: `\diamondsuit`, Code: 0x2666},
	{Cmd: `\heartsuit`, Code: 0x2665},
}

// AlignEnvs are multiline environments supporting at most one top-level '&' alignment mark per row.
var AlignEnvs = map[string]bool{
	"aligned": true,
	"align":   true,
	"align*":  true,
	"split":   true,
}

// GatherEnvs are centered multiline environments without top-level '&' alignment marks.
var GatherEnvs = map[string]bool{
	"gathered": true,
	"gather":   true,
	"gather*":  true,
}

// SpaceEm maps Unicode space codepoints returned by MathType MathML to em widths.
var SpaceEm = map[rune]float64{
	0x00A0: 0.25,
	0x2002: 0.5,
	0x2003: 1.0,
	0x2004: 0.333,
	0x2005: 0.25,
	0x2006: 0.167,
	0x2009: 0.2,
	0x200A: 0.1,
}

// RewriteResult holds the rewritten LaTeX string and any sentinel MTCode -> role mappings.
type RewriteResult struct {
	TeX           string            `json:"tex"`
	SentinelRoles map[uint16]string `json:"sentinel_roles"`
}

func isPileEnv(name string) bool {
	return AlignEnvs[name] || GatherEnvs[name]
}

func isASCIILetter(b byte) bool {
	return (b >= 'a' && b <= 'z') || (b >= 'A' && b <= 'Z')
}

func parseEnvCmd(s string, i int, cmd string) (string, int, bool) {
	prefix := `\` + cmd + `{`
	if !strings.HasPrefix(s[i:], prefix) {
		return "", i, false
	}
	restStart := i + len(prefix)
	relEnd := strings.IndexByte(s[restStart:], '}')
	if relEnd < 0 {
		return "", i, false
	}
	end := restStart + relEnd
	return strings.TrimSpace(s[restStart:end]), end + 1, true
}

func findMatchingEnd(s string, start int, env string) (int, int, error) {
	stack := []string{env}
	i, n := start, len(s)
	for i < n {
		if s[i] == '\\' {
			if strings.HasPrefix(s[i:], `\\`) {
				i += 2
				continue
			}
			if bname, bi, ok := parseEnvCmd(s, i, "begin"); ok {
				stack = append(stack, bname)
				i = bi
				continue
			}
			if ename, ei, ok := parseEnvCmd(s, i, "end"); ok {
				top := stack[len(stack)-1]
				if top != ename {
					return 0, 0, fmt.Errorf("環境 \\begin{%s} 與 \\end{%s} 不配對", top, ename)
				}
				stack = stack[:len(stack)-1]
				if len(stack) == 0 {
					return i, ei, nil
				}
				i = ei
				continue
			}
			if i+1 < n && !isASCIILetter(s[i+1]) {
				i += 2
				continue
			}
		}
		i++
	}
	return 0, 0, fmt.Errorf("未閉合的 \\begin{%s}", env)
}

func splitPileRows(body string) []string {
	var rows []string
	start, i := 0, 0
	brace, env := 0, 0
	n := len(body)
	for i < n {
		c := body[i]
		if c == '\\' {
			if strings.HasPrefix(body[i:], `\\`) {
				if brace == 0 && env == 0 {
					rows = append(rows, body[start:i])
					i += 2
					for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
						i++
					}
					if i < n && body[i] == '*' {
						i++
						for i < n && (body[i] == ' ' || body[i] == '\t' || body[i] == '\r' || body[i] == '\n') {
							i++
						}
					}
					if i < n && body[i] == '[' {
						if relEnd := strings.IndexByte(body[i+1:], ']'); relEnd >= 0 {
							i = i + 1 + relEnd + 1
						}
					}
					start = i
					continue
				}
				i += 2
				continue
			}
			if _, bi, ok := parseEnvCmd(body, i, "begin"); ok {
				env++
				i = bi
				continue
			}
			if _, ei, ok := parseEnvCmd(body, i, "end"); ok {
				if env > 0 {
					env--
				}
				i = ei
				continue
			}
			if i+1 < n && !isASCIILetter(body[i+1]) {
				i += 2
				continue
			}
		} else if c == '{' {
			brace++
		} else if c == '}' {
			if brace > 0 {
				brace--
			}
		}
		i++
	}
	rows = append(rows, body[start:])
	for idx := range rows {
		rows[idx] = strings.TrimSpace(rows[idx])
	}
	if len(rows) > 1 && rows[len(rows)-1] == "" {
		rows = rows[:len(rows)-1]
	}
	return rows
}

func findTopAmps(row string) []int {
	var amps []int
	i, brace, env := 0, 0, 0
	n := len(row)
	for i < n {
		c := row[i]
		if c == '\\' {
			if strings.HasPrefix(row[i:], `\\`) {
				i += 2
				continue
			}
			if _, bi, ok := parseEnvCmd(row, i, "begin"); ok {
				env++
				i = bi
				continue
			}
			if _, ei, ok := parseEnvCmd(row, i, "end"); ok {
				if env > 0 {
					env--
				}
				i = ei
				continue
			}
			if i+1 < n && !isASCIILetter(row[i+1]) {
				i += 2
				continue
			}
		} else if c == '{' {
			brace++
		} else if c == '}' {
			if brace > 0 {
				brace--
			}
		} else if c == '&' && brace == 0 && env == 0 {
			amps = append(amps, i)
		}
		i++
	}
	return amps
}

var optAlignArgRe = regexp.MustCompile(`^\s*\[[tbc]\]`)

// RewritePileEnvs rewrites aligned/align/align*/split/gathered/gather/gather*
// environments into single-column \begin{array}{l} with sentinel symbols so
// MathType parses them cleanly before MTEF v5 PILE patching.
func RewritePileEnvs(tex string) (RewriteResult, error) {
	hasTarget := false
	for env := range AlignEnvs {
		if strings.Contains(tex, `\begin{`+env+`}`) {
			hasTarget = true
			break
		}
	}
	if !hasTarget {
		for env := range GatherEnvs {
			if strings.Contains(tex, `\begin{`+env+`}`) {
				hasTarget = true
				break
			}
		}
	}
	if !hasTarget {
		return RewriteResult{TeX: tex, SentinelRoles: map[uint16]string{}}, nil
	}

	avail := make([]Sentinel, 0, len(SentinelPool))
	for _, s := range SentinelPool {
		if !strings.Contains(tex, s.Cmd) {
			avail = append(avail, s)
		}
	}
	roleCmds := make(map[string]string)
	sentinelRoles := make(map[uint16]string)

	getCmd := func(role string) (string, error) {
		if cmd, ok := roleCmds[role]; ok {
			return cmd, nil
		}
		if len(avail) == 0 {
			return "", fmt.Errorf("公式同時出現過多特殊符號，無法保留 MTEF 哨兵")
		}
		s := avail[0]
		avail = avail[1:]
		roleCmds[role] = s.Cmd
		sentinelRoles[s.Code] = role
		return s.Cmd, nil
	}

	var rewrite func(string) (string, error)
	rewrite = func(s string) (string, error) {
		var out strings.Builder
		out.Grow(len(s) + 32)
		i, n := 0, len(s)
		for i < n {
			if s[i] == '\\' {
				if strings.HasPrefix(s[i:], `\\`) {
					out.WriteString(`\\`)
					i += 2
					continue
				}
				if bname, bi, ok := parseEnvCmd(s, i, "begin"); ok && isPileEnv(bname) {
					bodyEnd, afterEnd, err := findMatchingEnd(s, bi, bname)
					if err != nil {
						return "", err
					}
					body := s[bi:bodyEnd]
					if bname == "aligned" || bname == "gathered" {
						if loc := optAlignArgRe.FindStringIndex(body); loc != nil {
							body = body[loc[1]:]
						}
					}
					inner, err := rewrite(body)
					if err != nil {
						return "", err
					}
					rows := splitPileRows(inner)
					if GatherEnvs[bname] {
						for _, r := range rows {
							if len(findTopAmps(r)) > 0 {
								return "", fmt.Errorf("%s 不支援對齊記號（&），請改用 aligned/align", bname)
							}
						}
						if len(rows) > 0 {
							cmd, err := getCmd("center")
							if err != nil {
								return "", err
							}
							rows[0] = strings.TrimSpace(cmd + " " + rows[0])
						}
					} else {
						rowAmps := make([][]int, len(rows))
						anyAmp := false
						for k, r := range rows {
							amps := findTopAmps(r)
							if len(amps) > 1 {
								return "", fmt.Errorf("%s 每列最多只支援一個對齊點（&）", bname)
							}
							if len(amps) > 0 {
								anyAmp = true
							}
							rowAmps[k] = amps
						}
						if anyAmp {
							acmd, err := getCmd("align")
							if err != nil {
								return "", err
							}
							for k, amps := range rowAmps {
								if len(amps) > 0 {
									p := amps[0]
									left := strings.TrimRight(rows[k][:p], " \t\r\n")
									right := strings.TrimLeft(rows[k][p+1:], " \t\r\n")
									rows[k] = strings.TrimSpace(left + " " + acmd + " " + right)
								}
							}
						} else if len(rows) > 0 {
							cmd, err := getCmd("right")
							if err != nil {
								return "", err
							}
							rows[0] = strings.TrimSpace(cmd + " " + rows[0])
						}
					}
					out.WriteString(`\begin{array}{l} `)
					out.WriteString(strings.Join(rows, ` \\ `))
					out.WriteString(` \end{array}`)
					i = afterEnd
					continue
				}
				if i+1 < n && !isASCIILetter(s[i+1]) {
					out.WriteString(s[i : i+2])
					i += 2
					continue
				}
			}
			out.WriteByte(s[i])
			i++
		}
		return out.String(), nil
	}

	rewritten, err := rewrite(tex)
	if err != nil {
		return RewriteResult{}, err
	}
	return RewriteResult{TeX: rewritten, SentinelRoles: sentinelRoles}, nil
}

// HasNonASCII reports whether s contains any rune above 0x7F.
func HasNonASCII(s string) bool {
	for i := 0; i < len(s); i++ {
		if s[i] >= 0x80 {
			return true
		}
	}
	return false
}

var nonASCIIRunRe = regexp.MustCompile(`[^\x00-\x7f]+`)

// ReplaceCJKWithPlaceholders replaces contiguous non-ASCII runs with QZQ{i}QZ
// ASCII placeholders so MathType TeX input can convert to MathML without Mojibake.
func ReplaceCJKWithPlaceholders(tex string) (string, []string) {
	var runs []string
	out := nonASCIIRunRe.ReplaceAllStringFunc(tex, func(m string) string {
		idx := len(runs)
		runs = append(runs, m)
		return fmt.Sprintf("QZQ%dQZ", idx)
	})
	return out, runs
}

var (
	mtextRe     = regexp.MustCompile(`<mml:mtext>(.*?)</mml:mtext>`)
	hexEntityRe = regexp.MustCompile(`&#x([0-9A-Fa-f]+);`)
)

// ConvertMTextSpacesToMSpace splits Unicode space entities inside <mml:mtext>
// into explicit <mml:mspace width="...em"/> elements so CJK fonts do not render boxes.
func ConvertMTextSpacesToMSpace(mml string) string {
	return mtextRe.ReplaceAllStringFunc(mml, func(match string) string {
		inner := match[len("<mml:mtext>") : len(match)-len("</mml:mtext>")]
		if inner == "" {
			return match
		}
		locs := hexEntityRe.FindAllStringSubmatchIndex(inner, -1)
		if len(locs) == 0 {
			return match
		}
		var out strings.Builder
		var textBuf strings.Builder
		var spaceEm float64
		flushText := func() {
			if textBuf.Len() > 0 {
				out.WriteString("<mml:mtext>")
				out.WriteString(textBuf.String())
				out.WriteString("</mml:mtext>")
				textBuf.Reset()
			}
		}
		flushSpace := func() {
			if spaceEm > 0 {
				out.WriteString(fmt.Sprintf(`<mml:mspace width="%.3fem"/>`, spaceEm))
				spaceEm = 0
			}
		}
		pos := 0
		for _, loc := range locs {
			start, end := loc[0], loc[1]
			hexStart, hexEnd := loc[2], loc[3]
			if start > pos {
				flushSpace()
				textBuf.WriteString(inner[pos:start])
			}
			v, err := strconv.ParseInt(inner[hexStart:hexEnd], 16, 32)
			if err == nil {
				if em, ok := SpaceEm[rune(v)]; ok {
					flushText()
					spaceEm += em
					pos = end
					continue
				}
			}
			flushSpace()
			textBuf.WriteString(inner[start:end])
			pos = end
		}
		if pos < len(inner) {
			flushSpace()
			textBuf.WriteString(inner[pos:])
		}
		flushText()
		flushSpace()
		return out.String()
	})
}

// RestoreCJKInMathML restores previously captured non-ASCII runs into MathML.
// If any placeholder is missing, the non-ASCII text was placed outside \text{...}.
func RestoreCJKInMathML(mml string, runs []string) (string, error) {
	out := ConvertMTextSpacesToMSpace(mml)
	for i, run := range runs {
		key := fmt.Sprintf("QZQ%dQZ", i)
		if !strings.Contains(out, key) {
			return "", fmt.Errorf("中文等非 ASCII 字元要放在 \\text{...} 裡")
		}
		out = strings.ReplaceAll(out, key, run)
	}
	return out, nil
}

// LoadEquationsFile reads a UTF-8 (with optional BOM) equations file,
// skipping blank lines and '#' comment lines.
func LoadEquationsFile(path string) ([]string, error) {
	f, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer f.Close()

	var eqs []string
	scanner := bufio.NewScanner(f)
	// Support long equations up to 1 MiB per line.
	scanner.Buffer(make([]byte, 64*1024), 1024*1024)
	first := true
	for scanner.Scan() {
		line := scanner.Text()
		if first {
			line = strings.TrimPrefix(line, "\uFEFF")
			first = false
		}
		line = strings.TrimSpace(line)
		if line == "" || strings.HasPrefix(line, "#") {
			continue
		}
		eqs = append(eqs, line)
	}
	if err := scanner.Err(); err != nil {
		return nil, err
	}
	return eqs, nil
}
