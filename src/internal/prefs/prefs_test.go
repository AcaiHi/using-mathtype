package prefs

import (
	"bytes"
	"strings"
	"testing"
)

const sampleEQP = "[Styles]\r\n" +
	"Text=Times New Roman\r\n" +
	"Function=Times New Roman\r\n" +
	"Variable=Times New Roman,I\r\n" +
	"LCGreek=Symbol,I\r\n" +
	"UCGreek=Symbol\r\n" +
	"Symbol=Symbol\r\n" +
	"Vector=Times New Roman,B\r\n" +
	"Number=Times New Roman\r\n" +
	"User2=Times New Roman\r\n" +
	"TextFE=PMingLiU\r\n" +
	"[Sizes]\r\n" +
	"Full=12 pt\r\n" +
	"Subscript=58%\r\n"

func TestEditPrefs_FontAndSizePreserveUntouchedFieldsAndCRLF(t *testing.T) {
	edited := EditPrefs([]byte(sampleEQP), "Cambria Math", 14.5)
	s := string(edited)

	for _, want := range []string{
		"Text=Cambria Math\r\n",
		"Function=Cambria Math\r\n",
		"Number=Cambria Math\r\n",
		"User2=Cambria Math\r\n",
		"Variable=Cambria Math,I\r\n",
		"Vector=Cambria Math,B\r\n",
		"Full=14.5 pt\r\n",
		// Untouched fields:
		"LCGreek=Symbol,I\r\n",
		"UCGreek=Symbol\r\n",
		"Symbol=Symbol\r\n",
		"TextFE=PMingLiU\r\n",
		"Subscript=58%\r\n",
	} {
		if !strings.Contains(s, want) {
			t.Fatalf("expected %q in edited prefs:\n%s", want, s)
		}
	}

	font, size := ParseSummary(edited)
	if font != "Cambria Math" || size != "14.5 pt" {
		t.Fatalf("ParseSummary got (%q, %q), want (Cambria Math, 14.5 pt)", font, size)
	}
}

func TestEditPrefs_NoopAndLF(t *testing.T) {
	lf := []byte("[Styles]\nText=Arial\n[Sizes]\nFull=10 pt")
	same := EditPrefs(lf, "", 0)
	if !bytes.Equal(same, lf) {
		t.Fatalf("noop EditPrefs altered input")
	}

	sizeOnly := EditPrefs(lf, "", 16)
	if string(sizeOnly) != "[Styles]\nText=Arial\n[Sizes]\nFull=16 pt" {
		t.Fatalf("unexpected LF size-only edit: %q", string(sizeOnly))
	}
}
