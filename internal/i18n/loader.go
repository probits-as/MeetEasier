package i18n

import (
	"encoding/json"
	"errors"
	"fmt"
	"log/slog"
	"os"
	"path/filepath"
	"reflect"
	"regexp"
	"sort"
	"strings"
	"sync"
)

var (
	customMu      sync.RWMutex
	customCatalog = map[string]Translations{}
	customNames   = map[string]string{}
	customOrder   = []LanguageOption{}

	validLangCodeRe = regexp.MustCompile(`^[a-z]{2,8}(-[a-z0-9]{2,8})?$`)
	fmtVerbRe       = regexp.MustCompile(`%(\[\d+\])?([+\-#0 ]*)(\*|\d+)?(\.(\*|\d+))?([vTtbcdoOqxXUeEfFgGsp%])`)
)

func builtinNameLocked(code, fallback string) string {
	if name, ok := customNames[code]; ok && strings.TrimSpace(name) != "" {
		return name
	}
	return fallback
}

// LocaleFile is the portable JSON format for external language packs.
type LocaleFile struct {
	Code          string            `json:"code"`
	Name          string            `json:"name"`
	Locale        string            `json:"locale"`
	Default24Hour *bool             `json:"default_24_hour,omitempty"`
	Strings       map[string]string `json:"strings"`
}

// FormatMismatch describes an incompatible printf placeholder in a translated string.
type FormatMismatch struct {
	Key      string
	Expected []string
	Got      []string
}

// ValidationReport summarizes quality and safety checks for a parsed LocaleFile.
type ValidationReport struct {
	File              string
	Code              string
	Name              string
	TotalKeys         int
	TranslatedKeys    int
	MissingKeys       []string
	UnknownKeys       []string
	InvalidFormatKeys []FormatMismatch
	Warnings          []string
}

// HasFormatErrors reports whether any format string failed placeholder validation.
func (r ValidationReport) HasFormatErrors() bool {
	return len(r.InvalidFormatKeys) > 0
}

// ResetCustomLocales clears all runtime-loaded external locales (useful in tests).
func ResetCustomLocales() {
	customMu.Lock()
	defer customMu.Unlock()
	customCatalog = map[string]Translations{}
	customNames = map[string]string{}
	customOrder = nil
}

// ExportTemplate builds a LocaleFile pre-populated with all translatable keys from baseLang ("en" or "nb").
func ExportTemplate(baseLang string) LocaleFile {
	base := For(baseLang)
	d24 := base.Default24Hour
	strs := extractStringMap(base)
	return LocaleFile{
		Code:          base.LangCode,
		Name:          base.LangCode,
		Locale:        base.Locale,
		Default24Hour: &d24,
		Strings:       strs,
	}
}

// ParseLocaleBytes parses and validates a JSON locale pack, applying per-key fallback to English
// for any missing keys or unsafe printf format strings.
func ParseLocaleBytes(raw []byte, filename string) (Translations, ValidationReport, error) {
	var lf LocaleFile
	if err := json.Unmarshal(raw, &lf); err != nil {
		return Translations{}, ValidationReport{File: filename}, fmt.Errorf("parse locale JSON: %w", err)
	}
	return BuildTranslations(lf, filename)
}

// BuildTranslations validates lf against the English reference Translations and returns a safe Translations struct.
func BuildTranslations(lf LocaleFile, filename string) (Translations, ValidationReport, error) {
	code := strings.ToLower(strings.TrimSpace(strings.ReplaceAll(lf.Code, "_", "-")))
	if code == "" {
		return Translations{}, ValidationReport{File: filename}, errors.New("locale field \"code\" is required (e.g. \"cs\", \"de\", \"sv\")")
	}
	if !validLangCodeRe.MatchString(code) {
		return Translations{}, ValidationReport{File: filename}, fmt.Errorf("invalid locale code %q (expected 2-8 lowercase letters, optionally with region like \"pt-br\")", lf.Code)
	}

	name := strings.TrimSpace(lf.Name)
	var warnings []string
	if name == "" {
		name = strings.ToUpper(code)
		warnings = append(warnings, fmt.Sprintf("missing \"name\" field; defaulting display name to %q", name))
	}

	bcp47 := strings.TrimSpace(lf.Locale)
	if bcp47 == "" {
		bcp47 = code
		warnings = append(warnings, fmt.Sprintf("missing \"locale\" field; defaulting browser locale to %q", bcp47))
	}

	// Start from English reference so every missing or rejected key has a guaranteed safe fallback.
	ref := catalog[LangEnglish]
	out := ref
	out.LangCode = code
	out.Locale = bcp47
	if lf.Default24Hour != nil {
		out.Default24Hour = *lf.Default24Hour
	} else {
		out.Default24Hour = true
	}

	refVal := reflect.ValueOf(ref)
	outVal := reflect.ValueOf(&out).Elem()
	t := refVal.Type()

	knownFields := make(map[string]int, t.NumField())
	for i := 0; i < t.NumField(); i++ {
		f := t.Field(i)
		if !f.IsExported() || f.Type.Kind() != reflect.String {
			continue
		}
		if f.Name == "LangCode" || f.Name == "Locale" {
			continue
		}
		knownFields[f.Name] = i
	}

	report := ValidationReport{
		File:      filename,
		Code:      code,
		Name:      name,
		TotalKeys: len(knownFields),
		Warnings:  warnings,
	}

	// Detect unknown keys
	for k := range lf.Strings {
		if _, ok := knownFields[k]; !ok {
			report.UnknownKeys = append(report.UnknownKeys, k)
		}
	}
	sort.Strings(report.UnknownKeys)

	// Apply valid translations with placeholder safety validation
	for key, idx := range knownFields {
		val, provided := lf.Strings[key]
		if !provided || strings.TrimSpace(val) == "" {
			report.MissingKeys = append(report.MissingKeys, key)
			continue
		}

		refStr := refVal.Field(idx).String()
		expectedVerbs := extractFormatVerbs(refStr)
		if len(expectedVerbs) > 0 || strings.HasSuffix(key, "Fmt") {
			gotVerbs := extractFormatVerbs(val)
			if !equalStringSlices(expectedVerbs, gotVerbs) {
				report.InvalidFormatKeys = append(report.InvalidFormatKeys, FormatMismatch{
					Key:      key,
					Expected: expectedVerbs,
					Got:      gotVerbs,
				})
				// Keep safe English fallback in `out`
				continue
			}
		}

		outVal.Field(idx).SetString(val)
		report.TranslatedKeys++
	}
	sort.Strings(report.MissingKeys)
	sort.Slice(report.InvalidFormatKeys, func(i, j int) bool {
		return report.InvalidFormatKeys[i].Key < report.InvalidFormatKeys[j].Key
	})

	return out, report, nil
}

// RegisterCustom registers a validated Translations pack under its LangCode and display name.
func RegisterCustom(tr Translations, displayName string) {
	code := strings.ToLower(strings.TrimSpace(tr.LangCode))
	if code == "" {
		return
	}
	if strings.TrimSpace(displayName) == "" {
		displayName = strings.ToUpper(code)
	}

	customMu.Lock()
	defer customMu.Unlock()

	customCatalog[code] = tr
	customNames[code] = displayName

	updated := false
	for i := range customOrder {
		if customOrder[i].Code == code {
			customOrder[i].Name = displayName
			updated = true
			break
		}
	}
	if !updated {
		customOrder = append(customOrder, LanguageOption{Code: code, Name: displayName})
		sort.Slice(customOrder, func(i, j int) bool {
			return customOrder[i].Code < customOrder[j].Code
		})
	}
}

// LoadLocalesDir scans dir for *.json external locale packs, validates and registers each valid file,
// and logs warnings for missing keys, unknown keys, or format fallbacks.
// If dir is empty or does not exist, it returns nil without error.
func LoadLocalesDir(dir string) ([]ValidationReport, error) {
	dir = strings.TrimSpace(dir)
	if dir == "" {
		return nil, nil
	}
	info, err := os.Stat(dir)
	if errors.Is(err, os.ErrNotExist) {
		return nil, nil
	}
	if err != nil {
		return nil, fmt.Errorf("stat locales dir %q: %w", dir, err)
	}
	if !info.IsDir() {
		return nil, fmt.Errorf("locales path %q is not a directory", dir)
	}

	entries, err := os.ReadDir(dir)
	if err != nil {
		return nil, fmt.Errorf("read locales dir %q: %w", dir, err)
	}

	var reports []ValidationReport
	for _, entry := range entries {
		if entry.IsDir() {
			continue
		}
		lower := strings.ToLower(entry.Name())
		if !strings.HasSuffix(lower, ".json") {
			continue
		}
		if lower == "template.json" || strings.HasSuffix(lower, ".template.json") {
			continue
		}

		fullPath := filepath.Join(dir, entry.Name())
		raw, err := os.ReadFile(fullPath)
		if err != nil {
			slog.Warn("Failed to read locale file, skipping", "file", fullPath, "error", err)
			continue
		}

		tr, report, err := ParseLocaleBytes(raw, fullPath)
		if err != nil {
			slog.Warn("Invalid locale file, skipping", "file", fullPath, "error", err)
			continue
		}

		RegisterCustom(tr, report.Name)
		reports = append(reports, report)

		if len(report.InvalidFormatKeys) > 0 || len(report.UnknownKeys) > 0 || len(report.Warnings) > 0 {
			slog.Warn("Loaded external locale pack with warnings (unsafe/missing keys fell back to English)",
				"code", report.Code,
				"name", report.Name,
				"file", fullPath,
				"translated", report.TranslatedKeys,
				"total", report.TotalKeys,
				"missing", len(report.MissingKeys),
				"unknown", len(report.UnknownKeys),
				"invalid_format", len(report.InvalidFormatKeys),
			)
		} else {
			slog.Info("Loaded external locale pack",
				"code", report.Code,
				"name", report.Name,
				"file", fullPath,
				"translated", report.TranslatedKeys,
				"total", report.TotalKeys,
				"missing", len(report.MissingKeys),
			)
		}
	}

	return reports, nil
}

func extractStringMap(tr Translations) map[string]string {
	v := reflect.ValueOf(tr)
	t := v.Type()
	out := make(map[string]string, t.NumField())
	for i := 0; i < t.NumField(); i++ {
		f := t.Field(i)
		if !f.IsExported() || f.Type.Kind() != reflect.String {
			continue
		}
		if f.Name == "LangCode" || f.Name == "Locale" {
			continue
		}
		out[f.Name] = v.Field(i).String()
	}
	return out
}

func extractFormatVerbs(s string) []string {
	matches := fmtVerbRe.FindAllStringSubmatch(s, -1)
	var verbs []string
	for _, m := range matches {
		if len(m) < 7 {
			continue
		}
		verb := m[6]
		if verb == "%" {
			// Escaped literal "%%"
			continue
		}
		verbs = append(verbs, "%"+verb)
	}
	return verbs
}

func equalStringSlices(a, b []string) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if a[i] != b[i] {
			return false
		}
	}
	return true
}
