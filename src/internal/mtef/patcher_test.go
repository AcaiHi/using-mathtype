package mtef

import (
	"bytes"
	"encoding/binary"
	"strings"
	"testing"
)

func buildHeader() []byte {
	// 5-byte MTEF v5 header + null-terminated app key "DSMT7\0" + eqn options (0x00)
	var b bytes.Buffer
	b.Write([]byte{5, 1, 0, 7, 4})
	b.WriteString("DSMT7\x00")
	b.WriteByte(0x00)
	return b.Bytes()
}

func buildChar(mtcode uint16) []byte {
	// tag=2 (CHAR), opts=0, typeface=0x81, mtcode (LE)
	b := []byte{2, 0x00, 0x81, 0, 0}
	binary.LittleEndian.PutUint16(b[3:5], mtcode)
	return b
}

func buildLine(records ...[]byte) []byte {
	// tag=1 (LINE), opts=0, body..., END(0)
	var b bytes.Buffer
	b.Write([]byte{1, 0x00})
	for _, r := range records {
		b.Write(r)
	}
	b.WriteByte(0)
	return b.Bytes()
}

func buildMatrix(opts byte, nudge []byte, rows, cols byte, cells ...[]byte) []byte {
	// tag=5 (MATRIX), opts, [nudge], valign, hjust, vjust, rows, cols, partition bytes, cells..., END(0)
	var b bytes.Buffer
	b.WriteByte(5)
	b.WriteByte(opts)
	b.Write(nudge)
	b.Write([]byte{0x01, 0x01, 0x01, rows, cols})
	partLen := (int(rows)+4)/4 + (int(cols)+4)/4
	for i := 0; i < partLen; i++ {
		b.WriteByte(0)
	}
	for _, c := range cells {
		b.Write(c)
	}
	b.WriteByte(0)
	return b.Bytes()
}

func buildFuture(payload []byte) []byte {
	var b bytes.Buffer
	b.WriteByte(100) // tag >= 100
	if len(payload) < 0xFF {
		b.WriteByte(byte(len(payload)))
	} else {
		b.WriteByte(0xFF)
		b.WriteByte(byte(len(payload) & 0xFF))
		b.WriteByte(byte(len(payload) >> 8))
	}
	b.Write(payload)
	return b.Bytes()
}

func TestPatchPiles_AlignCenterRightAndStripTeXFuture(t *testing.T) {
	cases := []struct {
		name        string
		sentinel    uint16
		role        string
		wantHAlign  byte
		expectAM    bool
		withNudge   bool
	}{
		{"align with 0xEF00", 0x2663, "align", 6, true, false},
		{"center strips sentinel", 0x2660, "center", 2, false, false},
		{"right preserves nudge", 0x2666, "right", 3, false, true},
	}

	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			var stream bytes.Buffer
			stream.Write(buildHeader())

			// Include TeX Input Language FUTURE (must be stripped) and custom FUTURE (must be kept).
			texFuture := buildFuture([]byte("TeX Input Language\x00\\begin{array}{l}x\\end{array}"))
			keepFuture := buildFuture([]byte("CustomMeta\x00v1"))

			opts := byte(0x00)
			var nudge []byte
			if tc.withNudge {
				opts = 0x08
				nudge = []byte{0x02, 0x03}
			}

			row1 := buildLine(buildChar('x'), buildChar(tc.sentinel), buildChar('='), buildChar('1'))
			row2 := buildLine(buildChar('y'), buildChar('='), buildChar('2'))
			mat := buildMatrix(opts, nudge, 2, 1, row1, row2)

			// Wrap in top-level LINE + END.
			stream.Write(texFuture)
			stream.Write(keepFuture)
			stream.Write(buildLine(mat))
			stream.WriteByte(0)

			patched, err := PatchPiles(stream.Bytes(), map[uint16]string{tc.sentinel: tc.role})
			if err != nil {
				t.Fatalf("PatchPiles failed: %v", err)
			}

			if bytes.Contains(patched, []byte("TeX Input Language\x00")) {
				t.Fatal("cached TeX Input Language FUTURE record was not stripped")
			}
			if !bytes.Contains(patched, []byte("CustomMeta\x00v1")) {
				t.Fatal("non-TeX FUTURE record was unexpectedly stripped")
			}

			// Verify MATRIX became PILE (0x04, opts&0x08, nudge..., halign, 0x01).
			wantPileHdr := []byte{0x04, opts & 0x08}
			wantPileHdr = append(wantPileHdr, nudge...)
			wantPileHdr = append(wantPileHdr, tc.wantHAlign, 0x01)
			if !bytes.Contains(patched, wantPileHdr) {
				t.Fatalf("expected PILE header %x in patched stream %x", wantPileHdr, patched)
			}

			hasAM := bytes.Contains(patched, AMBytes)
			if hasAM != tc.expectAM {
				t.Fatalf("AMBytes presence=%v, want %v", hasAM, tc.expectAM)
			}
			// Original sentinel CHAR must no longer exist.
			if bytes.Contains(patched, buildChar(tc.sentinel)) {
				t.Fatal("original sentinel CHAR still present after patching")
			}
		})
	}
}

func TestPatchPiles_MultiColumnMatrixPreserved(t *testing.T) {
	var stream bytes.Buffer
	stream.Write(buildHeader())
	// 2x2 matrix (cols=2) should stay MATRIX even if a sentinel appears inside.
	mat := buildMatrix(0x00, nil, 2, 2,
		buildLine(buildChar('a')), buildLine(buildChar('b')),
		buildLine(buildChar('c')), buildLine(buildChar('d')),
	)
	stream.Write(buildLine(mat))
	stream.WriteByte(0)

	orig := stream.Bytes()
	patched, err := PatchPiles(orig, map[uint16]string{0x2663: "align"})
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}
	if !bytes.Equal(patched, orig) {
		t.Fatalf("2x2 matrix should remain byte-identical\n got: %x\nwant: %x", patched, orig)
	}
}

func TestPatchPiles_AllMTEFRecordTypesRoundtrip(t *testing.T) {
	// Exercise every MTEF v5 record tag (1..19 + >=100) to guarantee full stream fidelity.
	var stream bytes.Buffer
	stream.Write(buildHeader())

	// 17: FONT_DEF (enc_def_index=1, name="Times New Roman\0")
	stream.Write([]byte{17, 1})
	stream.WriteString("Times New Roman\x00")
	// 19: ENCODING_DEF ("MTExtra\0")
	stream.WriteByte(19)
	stream.WriteString("MTExtra\x00")
	// 8: FONT_STYLE_DEF (font_def_index=1, char_style=0)
	stream.Write([]byte{8, 1, 0})
	// 16: COLOR_DEF RGB (opts=0x04 named, 6 bytes RGB, "Black\0")
	stream.Write([]byte{16, 0x04, 0, 0, 0, 0, 0, 0})
	stream.WriteString("Black\x00")
	// 16: COLOR_DEF CMYK (opts=0x01, 8 bytes)
	stream.Write([]byte{16, 0x01, 0, 0, 0, 0, 0, 0, 0, 0})
	// 15: COLOR (color_def_index=1)
	stream.Write([]byte{15, 1})
	// 18: EQN_PREFS (opts=0, 1 dim [0x1F], 1 dim [0x2F], 2 styles [0, font=1 style=2])
	stream.Write([]byte{18, 0, 1, 0x1F, 1, 0x2F, 2, 0, 1, 2})
	// 9: SIZE (ls=100 + 2 bytes, and normal ls=0)
	stream.Write([]byte{9, 100, 12, 0})
	stream.Write([]byte{9, 0})
	// 10..14: FULL..SUBSYM
	stream.Write([]byte{10, 11, 12, 13, 14})
	// 7: RULER (1 stop = 3 bytes)
	stream.Write([]byte{7, 1, 0, 0, 0})

	// 3: TMPL with 2-byte variation (0x80|0x01, 0x02) + 1 empty LINE inside
	tmpl := []byte{
		3, 0x08, 128, 128, 1, 0, 2, 0, // tag=3, opts=nudge (extended 6B),
		5, 0x81, 0x02, 0x00, // selector=5, 2-byte variation, tmpl_opts=0
		1, 0x01, // empty LINE (opts=0x01 null)
		0, // END TMPL
	}
	// 4: PILE with ruler (opts=0x02) + 1 empty LINE
	pile := []byte{
		4, 0x02, 2, 1, // tag=4, opts=ruler, halign=2, valign=1
		7, 1, 0, 0, 0, // ruler with 1 stop
		1, 0x01, // null LINE
		0, // END PILE
	}
	// 2: CHAR with emb (opts=0x01 | 0x04 | 0x10) + 6: EMBELL
	charWithEmb := []byte{
		2, 0x15, // opts: emb(0x01) + fontpos(0x04) + enc(0x10)
		0xFF, 0x01, 0x01, // 16-bit uint typeface
		'a', 0, // mtcode
		0x01,       // font pos
		0x02, 0x00, // enc
		6, 0x00, 0x03, // EMBELL
		0, // END emb list
	}
	// 1: LINE with spacing(0x04) + ruler(0x02)
	lineWithRuler := []byte{
		1, 0x06, // opts: spacing + ruler
		0x10, 0x00, // spacing
		7, 0, // ruler with 0 stops
	}
	lineWithRuler = append(lineWithRuler, tmpl...)
	lineWithRuler = append(lineWithRuler, pile...)
	lineWithRuler = append(lineWithRuler, charWithEmb...)
	lineWithRuler = append(lineWithRuler, 0) // END LINE

	stream.Write(lineWithRuler)
	stream.WriteByte(0) // END top-level

	orig := stream.Bytes()
	patched, err := PatchPiles(orig, map[uint16]string{})
	if err != nil {
		t.Fatalf("PatchPiles failed on full record suite: %v", err)
	}
	if !bytes.Equal(patched, orig) {
		t.Fatalf("expected identical roundtrip when no sentinels matched")
	}
}

func TestPatchPiles_MalformedInputsReturnErrorsWithoutPanic(t *testing.T) {
	hdr := buildHeader()
	cases := []struct {
		name    string
		data    []byte
		wantErr string
	}{
		{"too short header", []byte{5, 1, 0}, "標頭過短"},
		{"missing app key null", []byte{5, 1, 0, 7, 4, 'A', 'B', 'C'}, "缺少結尾空字元"},
		{"unknown tag 42", append(append([]byte(nil), hdr...), 42, 0), "未知的 MTEF 記錄標籤"},
		{"truncated CHAR", append(append([]byte(nil), hdr...), 2, 0x00, 0x81), "越界"},
		{"invalid LINE ruler tag", append(append([]byte(nil), hdr...), 1, 0x02, 99, 0), "ruler tag expected"},
		{"trailing garbage after END", append(append([]byte(nil), hdr...), 0, 99), "未達檔尾"},
	}

	for _, tc := range cases {
		t.Run(tc.name, func(t *testing.T) {
			_, err := PatchPiles(tc.data, map[uint16]string{0x2663: "align"})
			if err == nil {
				t.Fatalf("expected error containing %q, got nil", tc.wantErr)
			}
			if !strings.Contains(err.Error(), tc.wantErr) {
				t.Fatalf("error %q does not contain %q", err.Error(), tc.wantErr)
			}
		})
	}
}

func TestParseSentinelSpecs(t *testing.T) {
	roles, err := ParseSentinelSpecs([]string{"0x2663:align", "9824:center", "0x2666:right"})
	if err != nil {
		t.Fatalf("unexpected error: %v", err)
	}
	if roles[0x2663] != "align" || roles[0x2660] != "center" || roles[0x2666] != "right" {
		t.Fatalf("unexpected roles map: %v", roles)
	}

	for _, bad := range []string{"invalid", "0xZZZZ:align", "0x2663:justify"} {
		if _, err := ParseSentinelSpecs([]string{bad}); err == nil {
			t.Fatalf("expected error for bad spec %q", bad)
		}
	}
}
