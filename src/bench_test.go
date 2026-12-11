package main

import (
	"bytes"
	"encoding/binary"
	"testing"

	"github.com/AcaiHi/using-mathtype/internal/latex"
	"github.com/AcaiHi/using-mathtype/internal/mtef"
	"github.com/AcaiHi/using-mathtype/internal/prefs"
)

func BenchmarkRewritePileEnvs(b *testing.B) {
	sample := `\begin{aligned}
\min Z &= \sum_{i \in I} \sum_{j \in J} c_{ij} x_{ij} + \text{懲罰係數} \cdot \sum_{k} s_k \\
\text{s.t. } & \begin{cases} x_{ij} \ge 0, & \text{若 } i \ne j \\ x_{ij} = 0, & \text{否則} \end{cases} \\
& \sum_{j \in J} x_{ij} = 1, \quad \forall i \in I
\end{aligned}`
	b.SetBytes(int64(len(sample)))
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		if _, err := latex.RewritePileEnvs(sample); err != nil {
			b.Fatal(err)
		}
	}
}

func makeBenchMTEFStream(rows int) []byte {
	var buf bytes.Buffer
	buf.Write([]byte{5, 1, 0, 7, 4})
	buf.WriteString("DSMT7\x00")
	buf.WriteByte(0x00)
	// Cached TeX Input Language FUTURE
	texPayload := []byte("TeX Input Language\x00\\begin{array}{l}x \\clubsuit = 1\\end{array}")
	buf.WriteByte(100)
	buf.WriteByte(byte(len(texPayload)))
	buf.Write(texPayload)
	// Top LINE + 1-col MATRIX
	buf.Write([]byte{1, 0x00})
	buf.Write([]byte{5, 0x00, 0x01, 0x01, 0x01, byte(rows), 1})
	partLen := (rows+4)/4 + (1+4)/4
	for i := 0; i < partLen; i++ {
		buf.WriteByte(0)
	}
	charRec := func(code uint16) {
		var c [5]byte
		c[0], c[1], c[2] = 2, 0, 0x81
		binary.LittleEndian.PutUint16(c[3:5], code)
		buf.Write(c[:])
	}
	for r := 0; r < rows; r++ {
		buf.Write([]byte{1, 0x00})
		charRec('f')
		charRec('(')
		charRec('x')
		charRec(')')
		charRec(0x2663)
		charRec('=')
		charRec('a')
		charRec('+')
		charRec('b')
		buf.WriteByte(0)
	}
	buf.WriteByte(0) // END MATRIX
	buf.WriteByte(0) // END top LINE
	buf.WriteByte(0) // END stream
	return buf.Bytes()
}

func BenchmarkPatchMTEFPiles(b *testing.B) {
	stream := makeBenchMTEFStream(12)
	roles := map[uint16]string{0x2663: "align"}
	b.SetBytes(int64(len(stream)))
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		if _, err := mtef.PatchPiles(stream, roles); err != nil {
			b.Fatal(err)
		}
	}
}

func BenchmarkEditPrefs(b *testing.B) {
	raw := []byte("[Styles]\r\nText=Times New Roman\r\nFunction=Times New Roman\r\nVariable=Times New Roman,I\r\nLCGreek=Symbol,I\r\nUCGreek=Symbol\r\nSymbol=Symbol\r\nVector=Times New Roman,B\r\nNumber=Times New Roman\r\nUser2=Times New Roman\r\nTextFE=PMingLiU\r\n[Sizes]\r\nFull=12 pt\r\nSubscript=58%\r\n")
	b.SetBytes(int64(len(raw)))
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		_ = prefs.EditPrefs(raw, "Cambria Math", 11.5)
	}
}

func BenchmarkConvertMTextSpaces(b *testing.B) {
	mml := `<mml:math><mml:mtext>QZQ0QZ&#x00A0;&#x2003;QZQ1QZ</mml:mtext><mml:mo>=</mml:mo><mml:mtext>&#x00A0;&#x00A0;QZQ2QZ&#x2002;QZQ3QZ</mml:mtext></mml:math>`
	b.SetBytes(int64(len(mml)))
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		_ = latex.ConvertMTextSpacesToMSpace(mml)
	}
}
