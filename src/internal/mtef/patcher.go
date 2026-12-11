package mtef

import (
	"bytes"
	"fmt"
	"strconv"
	"strings"
)

// AMBytes is the MTEF v5 CHAR record for an Alignment Mark:
// tag=2 (CHAR), opts=0, typeface=0x97 (fnMARKER), mtcode=0xEF00 (little-endian).
var AMBytes = []byte{0x02, 0x00, 0x97, 0x00, 0xEF}

var texInputLangPrefix = []byte("TeX Input Language\x00")

func readUint(b []byte, p int) (uint16, int, error) {
	if p >= len(b) {
		return 0, p, fmt.Errorf("MTEF uint 讀取越界（位於位元組 %d）", p)
	}
	v := b[p]
	if v < 0xFF {
		return uint16(v), p + 1, nil
	}
	if p+2 >= len(b) {
		return 0, p, fmt.Errorf("MTEF 16-bit uint 讀取越界（位於位元組 %d）", p)
	}
	return uint16(b[p+1]) | (uint16(b[p+2]) << 8), p + 3, nil
}

func skipNudge(b []byte, p int) (int, error) {
	if p+1 >= len(b) {
		return p, fmt.Errorf("MTEF nudge 讀取越界（位於位元組 %d）", p)
	}
	dx, dy := b[p], b[p+1]
	p += 2
	if dx == 128 && dy == 128 {
		if p+4 > len(b) {
			return p, fmt.Errorf("MTEF 擴充 nudge 讀取越界（位於位元組 %d）", p)
		}
		p += 4
	}
	return p, nil
}

func skipNullTerminated(b []byte, p int, label string) (int, error) {
	if p >= len(b) {
		return p, fmt.Errorf("MTEF %s 讀取越界（位於位元組 %d）", label, p)
	}
	idx := bytes.IndexByte(b[p:], 0)
	if idx < 0 {
		return p, fmt.Errorf("MTEF %s 缺少結尾空字元（起始於位元組 %d）", label, p)
	}
	return p + idx + 1, nil
}

func skipDimArray(b []byte, p int) (int, error) {
	if p >= len(b) {
		return p, fmt.Errorf("MTEF dim array 讀取越界（位於位元組 %d）", p)
	}
	n := int(b[p])
	p++
	cnt, nib := 0, 0
	for cnt < n {
		if p >= len(b) {
			return p, fmt.Errorf("MTEF dim array 內容越界（位於位元組 %d）", p)
		}
		by := b[p]
		var v byte
		if nib == 0 {
			v = by >> 4
		} else {
			v = by & 0x0F
		}
		nib ^= 1
		if nib == 0 {
			p++
		}
		if v == 0x0F {
			cnt++
		}
	}
	if nib == 1 {
		p++
	}
	return p, nil
}

// PatchPiles scans an MTEF v5 binary stream, converting single-column MATRIX
// records containing sentinel characters into native PILE records (align/center/right),
// replacing align sentinels with native 0xEF00 alignment marks, and stripping
// marker sentinels and cached TeX Input Language FUTURE comments.
func PatchPiles(data []byte, sentinelRoles map[uint16]string) ([]byte, error) {
	if len(data) < 7 {
		return nil, fmt.Errorf("MTEF 標頭過短：%d bytes", len(data))
	}
	p := 5
	var err error
	p, err = skipNullTerminated(data, p, "application key")
	if err != nil {
		return nil, err
	}
	if p >= len(data) {
		return nil, fmt.Errorf("MTEF 缺少 equation options（位於位元組 %d）", p)
	}
	p++ // equation options
	hdr := data[:p]

	var walkList func(pos int) ([]byte, int, map[string]bool, error)
	walkList = func(pos int) ([]byte, int, map[string]bool, error) {
		out := make([]byte, 0, len(data)-pos)
		directRoles := make(map[string]bool)
		for pos < len(data) {
			recStart := pos
			tag := data[pos]
			pos++
			switch {
			case tag == 0: // END
				out = append(out, 0)
				return out, pos, directRoles, nil

			case tag == 1: // LINE
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF LINE opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				if opts&0x08 != 0 {
					pos, err = skipNudge(data, pos)
					if err != nil {
						return nil, pos, nil, err
					}
				}
				if opts&0x04 != 0 {
					if pos+2 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF LINE spacing 越界（位於位元組 %d）", pos)
					}
					pos += 2
				}
				if opts&0x02 != 0 {
					if pos+2 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF LINE ruler 越界（位於位元組 %d）", pos)
					}
					if data[pos] != 7 {
						return nil, pos, nil, fmt.Errorf("MTEF LINE ruler tag expected at %d, got %d", pos, data[pos])
					}
					nStops := int(data[pos+1])
					nextPos := pos + 2 + 3*nStops
					if nextPos > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF LINE ruler stops 越界（位於位元組 %d）", pos)
					}
					pos = nextPos
				}
				out = append(out, data[recStart:pos]...)
				if opts&0x01 == 0 {
					body, nextPos, childRoles, err := walkList(pos)
					if err != nil {
						return nil, nextPos, nil, err
					}
					pos = nextPos
					out = append(out, body...)
					for r := range childRoles {
						directRoles[r] = true
					}
				}

			case tag == 2: // CHAR
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF CHAR opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				if opts&0x08 != 0 {
					pos, err = skipNudge(data, pos)
					if err != nil {
						return nil, pos, nil, err
					}
				}
				_, pos, err = readUint(data, pos) // typeface
				if err != nil {
					return nil, pos, nil, err
				}
				var mtcode uint16
				hasMTCode := false
				if opts&0x20 == 0 {
					if pos+2 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF CHAR mtcode 越界（位於位元組 %d）", pos)
					}
					mtcode = uint16(data[pos]) | (uint16(data[pos+1]) << 8)
					hasMTCode = true
					pos += 2
				}
				if opts&0x04 != 0 {
					if pos+1 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF CHAR font pos 越界（位於位元組 %d）", pos)
					}
					pos++
				}
				if opts&0x10 != 0 {
					if pos+2 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF CHAR enc 越界（位於位元組 %d）", pos)
					}
					pos += 2
				}
				charHdr := data[recStart:pos]
				var emb []byte
				if opts&0x01 != 0 {
					var nextPos int
					emb, nextPos, _, err = walkList(pos)
					if err != nil {
						return nil, nextPos, nil, err
					}
					pos = nextPos
				}
				if hasMTCode {
					if role, ok := sentinelRoles[mtcode]; ok {
						directRoles[role] = true
						if role == "align" {
							out = append(out, AMBytes...)
						}
						continue
					}
				}
				out = append(out, charHdr...)
				out = append(out, emb...)

			case tag == 3: // TMPL
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF TMPL opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				if opts&0x08 != 0 {
					pos, err = skipNudge(data, pos)
					if err != nil {
						return nil, pos, nil, err
					}
				}
				if pos+2 > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF TMPL selector/variation 越界（位於位元組 %d）", pos)
				}
				pos++ // selector
				if data[pos]&0x80 != 0 {
					pos += 2
				} else {
					pos++
				}
				if pos+1 > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF TMPL tmpl_opts 越界（位於位元組 %d）", pos)
				}
				pos++ // tmpl_opts
				out = append(out, data[recStart:pos]...)
				body, nextPos, _, err := walkList(pos)
				if err != nil {
					return nil, nextPos, nil, err
				}
				pos = nextPos
				out = append(out, body...)

			case tag == 4: // PILE
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF PILE opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				if opts&0x08 != 0 {
					pos, err = skipNudge(data, pos)
					if err != nil {
						return nil, pos, nil, err
					}
				}
				if pos+2 > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF PILE align 越界（位於位元組 %d）", pos)
				}
				pos += 2 // halign, valign
				if opts&0x02 != 0 {
					if pos+2 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF PILE ruler 越界（位於位元組 %d）", pos)
					}
					if data[pos] != 7 {
						return nil, pos, nil, fmt.Errorf("MTEF PILE ruler tag expected at %d, got %d", pos, data[pos])
					}
					nStops := int(data[pos+1])
					nextPos := pos + 2 + 3*nStops
					if nextPos > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF PILE ruler stops 越界（位於位元組 %d）", pos)
					}
					pos = nextPos
				}
				out = append(out, data[recStart:pos]...)
				body, nextPos, _, err := walkList(pos)
				if err != nil {
					return nil, nextPos, nil, err
				}
				pos = nextPos
				out = append(out, body...)

			case tag == 5: // MATRIX
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF MATRIX opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				nudgeStart := pos
				if opts&0x08 != 0 {
					pos, err = skipNudge(data, pos)
					if err != nil {
						return nil, pos, nil, err
					}
				}
				nudgeBytes := data[nudgeStart:pos]
				if pos+5 > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF MATRIX 標頭越界（位於位元組 %d）", pos)
				}
				rows, cols := int(data[pos+3]), int(data[pos+4])
				pos += 5
				partBytes := (rows+4)/4 + (cols+4)/4
				if pos+partBytes > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF MATRIX 分隔線越界（位於位元組 %d）", pos)
				}
				pos += partBytes
				matHdr := data[recStart:pos]
				body, nextPos, childRoles, err := walkList(pos)
				if err != nil {
					return nil, nextPos, nil, err
				}
				pos = nextPos
				if cols == 1 && len(childRoles) > 0 {
					var halign byte
					switch {
					case childRoles["align"]:
						halign = 6
					case childRoles["center"]:
						halign = 2
					default:
						halign = 3
					}
					out = append(out, 0x04, opts&0x08)
					out = append(out, nudgeBytes...)
					out = append(out, halign, 0x01)
				} else {
					out = append(out, matHdr...)
				}
				out = append(out, body...)

			case tag == 6: // EMBELL
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF EMBELL opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				if opts&0x08 != 0 {
					pos, err = skipNudge(data, pos)
					if err != nil {
						return nil, pos, nil, err
					}
				}
				if pos+1 > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF EMBELL 類型越界（位於位元組 %d）", pos)
				}
				pos++
				out = append(out, data[recStart:pos]...)

			case tag == 7: // RULER
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF RULER 越界（位於位元組 %d）", recStart)
				}
				nStops := int(data[pos])
				nextPos := pos + 1 + 3*nStops
				if nextPos > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF RULER stops 越界（位於位元組 %d）", pos)
				}
				pos = nextPos
				out = append(out, data[recStart:pos]...)

			case tag == 8: // FONT_STYLE_DEF
				_, pos, err = readUint(data, pos)
				if err != nil {
					return nil, pos, nil, err
				}
				if pos+1 > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF FONT_STYLE_DEF 越界（位於位元組 %d）", pos)
				}
				pos++
				out = append(out, data[recStart:pos]...)

			case tag == 9: // SIZE
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF SIZE 越界（位於位元組 %d）", recStart)
				}
				ls := data[pos]
				pos++
				if ls == 100 || ls == 101 {
					if pos+2 > len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF SIZE 參數越界（位於位元組 %d）", pos)
					}
					pos += 2
				}
				out = append(out, data[recStart:pos]...)

			case tag >= 10 && tag <= 14: // FULL..SUBSYM
				out = append(out, data[recStart:pos]...)

			case tag == 15: // COLOR
				_, pos, err = readUint(data, pos)
				if err != nil {
					return nil, pos, nil, err
				}
				out = append(out, data[recStart:pos]...)

			case tag == 16: // COLOR_DEF
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF COLOR_DEF opts 越界（位於位元組 %d）", recStart)
				}
				opts := data[pos]
				pos++
				valLen := 6
				if opts&0x01 != 0 {
					valLen = 8
				}
				if pos+valLen > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF COLOR_DEF 數值越界（位於位元組 %d）", pos)
				}
				pos += valLen
				if opts&0x04 != 0 {
					pos, err = skipNullTerminated(data, pos, "COLOR_DEF name")
					if err != nil {
						return nil, pos, nil, err
					}
				}
				out = append(out, data[recStart:pos]...)

			case tag == 17: // FONT_DEF
				_, pos, err = readUint(data, pos)
				if err != nil {
					return nil, pos, nil, err
				}
				pos, err = skipNullTerminated(data, pos, "FONT_DEF name")
				if err != nil {
					return nil, pos, nil, err
				}
				out = append(out, data[recStart:pos]...)

			case tag == 18: // EQN_PREFS
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF EQN_PREFS opts 越界（位於位元組 %d）", recStart)
				}
				pos++ // options
				pos, err = skipDimArray(data, pos)
				if err != nil {
					return nil, pos, nil, err
				}
				pos, err = skipDimArray(data, pos)
				if err != nil {
					return nil, pos, nil, err
				}
				if pos >= len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF EQN_PREFS styles count 越界（位於位元組 %d）", pos)
				}
				ns := int(data[pos])
				pos++
				for s := 0; s < ns; s++ {
					if pos >= len(data) {
						return nil, pos, nil, fmt.Errorf("MTEF EQN_PREFS style 越界（位於位元組 %d）", pos)
					}
					if data[pos] == 0 {
						pos++
					} else {
						_, pos, err = readUint(data, pos)
						if err != nil {
							return nil, pos, nil, err
						}
						if pos+1 > len(data) {
							return nil, pos, nil, fmt.Errorf("MTEF EQN_PREFS char style 越界（位於位元組 %d）", pos)
						}
						pos++
					}
				}
				out = append(out, data[recStart:pos]...)

			case tag == 19: // ENCODING_DEF
				pos, err = skipNullTerminated(data, pos, "ENCODING_DEF name")
				if err != nil {
					return nil, pos, nil, err
				}
				out = append(out, data[recStart:pos]...)

			case tag >= 100: // FUTURE
				ln, nextPos, err := readUint(data, pos)
				if err != nil {
					return nil, nextPos, nil, err
				}
				pos = nextPos
				if pos+int(ln) > len(data) {
					return nil, pos, nil, fmt.Errorf("MTEF FUTURE payload 越界（位於位元組 %d）", pos)
				}
				payload := data[pos : pos+int(ln)]
				pos += int(ln)
				if !bytes.HasPrefix(payload, texInputLangPrefix) {
					out = append(out, data[recStart:pos]...)
				}

			default:
				return nil, recStart, nil, fmt.Errorf("未知的 MTEF 記錄標籤 %d（位於位元組 %d）", tag, recStart)
			}
		}
		return out, pos, directRoles, nil
	}

	body, endPos, _, err := walkList(p)
	if err != nil {
		return nil, err
	}
	if endPos != len(data) {
		return nil, fmt.Errorf("MTEF 解析未達檔尾：%d != %d", endPos, len(data))
	}
	res := make([]byte, 0, len(hdr)+len(body))
	res = append(res, hdr...)
	res = append(res, body...)
	return res, nil
}

// ParseSentinelSpecs parses CLI sentinel flags like "0x2663:align" or "9827:center".
func ParseSentinelSpecs(specs []string) (map[uint16]string, error) {
	roles := make(map[uint16]string, len(specs))
	for _, spec := range specs {
		parts := strings.SplitN(spec, ":", 2)
		if len(parts) != 2 {
			return nil, fmt.Errorf("無效的哨兵規格 %q（預期格式為 <code>:<role>，例如 0x2663:align）", spec)
		}
		v, err := strconv.ParseUint(strings.TrimSpace(parts[0]), 0, 16)
		if err != nil {
			return nil, fmt.Errorf("無效的哨兵代碼 %q：%w", parts[0], err)
		}
		role := strings.TrimSpace(parts[1])
		switch role {
		case "align", "center", "right":
			roles[uint16(v)] = role
		default:
			return nil, fmt.Errorf("不支援的哨兵角色 %q（僅支援 align、center、right）", role)
		}
	}
	return roles, nil
}
