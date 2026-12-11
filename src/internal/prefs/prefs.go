package prefs

import (
	"bytes"
	"fmt"
)

// EditPrefs overrides Latin font entries in [Styles] and Full size in [Sizes]
// of a MathType .eqp / prefs byte buffer while leaving Greek, Symbol, and TextFE untouched.
func EditPrefs(raw []byte, font string, size float64) []byte {
	if font == "" && size <= 0 {
		out := make([]byte, len(raw))
		copy(out, raw)
		return out
	}

	replacements := make(map[string][]byte, 7)
	if font != "" {
		f := []byte(font)
		replacements["Text"] = f
		replacements["Function"] = f
		replacements["Number"] = f
		replacements["User2"] = f
		replacements["Variable"] = append(append([]byte(nil), f...), ",I"...)
		replacements["Vector"] = append(append([]byte(nil), f...), ",B"...)
	}
	if size > 0 {
		replacements["Full"] = []byte(fmt.Sprintf("%g pt", size))
	}

	var out bytes.Buffer
	out.Grow(len(raw) + 64)

	start := 0
	for start < len(raw) {
		nl := bytes.IndexByte(raw[start:], '\n')
		var line, ending []byte
		if nl < 0 {
			line = raw[start:]
			start = len(raw)
		} else {
			line = raw[start : start+nl]
			if len(line) > 0 && line[len(line)-1] == '\r' {
				line = line[:len(line)-1]
				ending = []byte("\r\n")
			} else {
				ending = []byte("\n")
			}
			start += nl + 1
		}

		if eq := bytes.IndexByte(line, '='); eq > 0 {
			key := string(line[:eq])
			if val, ok := replacements[key]; ok {
				out.Write(line[:eq+1])
				out.Write(val)
				out.Write(ending)
				continue
			}
		}
		out.Write(line)
		out.Write(ending)
	}
	return out.Bytes()
}

// ParseSummary extracts Text= (font) and Full= (size) from a MathType prefs buffer.
func ParseSummary(raw []byte) (font string, size string) {
	font, size = "?", "?"
	for _, line := range bytes.Split(raw, []byte{'\n'}) {
		line = bytes.TrimSuffix(line, []byte{'\r'})
		if bytes.HasPrefix(line, []byte("Text=")) && font == "?" {
			font = string(line[len("Text="):])
		} else if bytes.HasPrefix(line, []byte("Full=")) && size == "?" {
			size = string(line[len("Full="):])
		}
	}
	return font, size
}
