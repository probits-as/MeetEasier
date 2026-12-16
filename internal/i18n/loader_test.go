package i18n

import (
	"encoding/json"
	"os"
	"path/filepath"
	"testing"
)

func TestExportTemplateAndLoadExternalLocale(t *testing.T) {
	t.Cleanup(ResetCustomLocales)

	// 1. Export template from English and verify it contains all keys
	tpl := ExportTemplate(LangEnglish)
	if tpl.Code != LangEnglish || len(tpl.Strings) < 50 {
		t.Fatalf("expected populated English template, got code=%q keys=%d", tpl.Code, len(tpl.Strings))
	}

	// 2. Build a partial Czech locale pack with:
	//    - valid translated strings
	//    - a missing key (should fall back to English)
	//    - an unknown key (should be reported & ignored)
	//    - an invalid printf placeholder in ExtendFmt (should be rejected & fall back to English)
	d24 := true
	csFile := LocaleFile{
		Code:          "cs",
		Name:          "Čeština",
		Locale:        "cs-CZ",
		Default24Hour: &d24,
		Strings: map[string]string{
			"DefaultStatusAvailable": "Volno",
			"DefaultStatusBusy":      "Obsazeno",
			"GlassFreeRestOfDay":     "Volno do konce dne",
			"FlashBookedNowFmt":      "Místnost rezervována na %d minut",
			"ExtendFmt":              "Prodloužit o %s minut", // wrong verb: expected %d, got %s
			"NonExistentKey":         "ignored",
		},
	}

	raw, err := json.Marshal(csFile)
	if err != nil {
		t.Fatalf("marshal csFile: %v", err)
	}

	dir := t.TempDir()
	// Also place a template.json in the same dir to verify it is skipped
	if err := os.WriteFile(filepath.Join(dir, "template.json"), []byte(`{"code":"zz","name":"SkipMe"}`), 0o644); err != nil {
		t.Fatalf("write template.json: %v", err)
	}
	if err := os.WriteFile(filepath.Join(dir, "cs.json"), raw, 0o644); err != nil {
		t.Fatalf("write cs.json: %v", err)
	}
	// Place a malformed JSON file to verify it is skipped gracefully without breaking valid files
	if err := os.WriteFile(filepath.Join(dir, "broken.json"), []byte(`{not valid json`), 0o644); err != nil {
		t.Fatalf("write broken.json: %v", err)
	}

	reports, err := LoadLocalesDir(dir)
	if err != nil {
		t.Fatalf("LoadLocalesDir: %v", err)
	}
	if len(reports) != 1 {
		t.Fatalf("expected 1 loaded locale report, got %d", len(reports))
	}
	rep := reports[0]
	if rep.Code != "cs" || rep.Name != "Čeština" {
		t.Fatalf("unexpected report identity: %+v", rep)
	}
	if rep.TranslatedKeys != 4 {
		t.Fatalf("expected 4 valid translated keys (ExtendFmt rejected, NonExistentKey ignored), got %d", rep.TranslatedKeys)
	}
	if len(rep.UnknownKeys) != 1 || rep.UnknownKeys[0] != "NonExistentKey" {
		t.Fatalf("expected UnknownKeys=[NonExistentKey], got %v", rep.UnknownKeys)
	}
	if !rep.HasFormatErrors() || len(rep.InvalidFormatKeys) != 1 || rep.InvalidFormatKeys[0].Key != "ExtendFmt" {
		t.Fatalf("expected InvalidFormatKeys for ExtendFmt, got %+v", rep.InvalidFormatKeys)
	}
	if len(rep.MissingKeys) == 0 {
		t.Fatalf("expected MissingKeys to be populated for partial locale")
	}

	// 3. Verify Normalize, SupportedLanguages, and For work with the loaded locale
	if got := Normalize("cs-CZ"); got != "cs" {
		t.Fatalf("Normalize(cs-CZ) = %q, want cs", got)
	}
	if got := Normalize("zz"); got != LangEnglish {
		t.Fatalf("Normalize(zz) = %q, want %q (template.json must be skipped)", got, LangEnglish)
	}

	langs := SupportedLanguages()
	foundCS := false
	for _, l := range langs {
		if l.Code == "cs" && l.Name == "Čeština" {
			foundCS = true
		}
	}
	if !foundCS {
		t.Fatalf("expected cs in SupportedLanguages(), got %+v", langs)
	}

	tr := For("cs")
	if tr.DefaultStatusAvailable != "Volno" || tr.GlassFreeRestOfDay != "Volno do konce dne" {
		t.Fatalf("expected translated Czech strings, got available=%q free=%q", tr.DefaultStatusAvailable, tr.GlassFreeRestOfDay)
	}
	if tr.FlashBookedNowFmt != "Místnost rezervována na %d minut" {
		t.Fatalf("expected valid format string to be applied, got %q", tr.FlashBookedNowFmt)
	}
	// Unsafe format string must have fallen back to English!
	if tr.ExtendFmt != catalog[LangEnglish].ExtendFmt {
		t.Fatalf("expected invalid ExtendFmt to fall back to English %q, got %q", catalog[LangEnglish].ExtendFmt, tr.ExtendFmt)
	}
	// Missing key must have fallen back to English!
	if tr.AdminHeader != catalog[LangEnglish].AdminHeader {
		t.Fatalf("expected missing AdminHeader to fall back to English %q, got %q", catalog[LangEnglish].AdminHeader, tr.AdminHeader)
	}
}

func TestParseLocaleRejectsInvalidCode(t *testing.T) {
	_, _, err := ParseLocaleBytes([]byte(`{"code":"../bad","name":"Bad","strings":{}}`), "bad.json")
	if err == nil {
		t.Fatal("expected error for invalid locale code")
	}
}
