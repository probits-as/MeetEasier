package model

import (
	"encoding/json"
	"fmt"
	"net"
	"net/netip"
	"strings"
	"time"
)

const (
	ProviderMock    = "mock"
	ProviderMSGraph = "msgraph"

	PrivacyNormal             = "normal"
	PrivacyOrganizerAsSubject = "organizer_as_subject"
	PrivacyHideSubject        = "hide_subject"

	PresetStandard = "standard"
	PresetCompact  = "compact"
	PresetGlass    = "glass"
	PresetCustom   = "custom"

	TemplateClassic = "classic"
	TemplateGlass   = "glass"

	RowLayoutStandard = "standard"
	RowLayoutCompact  = "compact"

	TimeFormatAuto = ""
	TimeFormat24H  = "24h"
	TimeFormat12H  = "12h"

	BookingActionBookNow   = "book_now"
	BookingActionExtend    = "extend"
	BookingActionEndNow    = "end_now"
	BookingActionBookAfter = "book_after"
	BookingPINClearMarker  = "__CLEAR__"
)

// ThemeLabels holds all configurable UI strings for a tenant.
type ThemeLabels struct {
	NavbarTitle     string `json:"navbar_title"`
	FilterTitle     string `json:"filter_title"`
	FilterAllTitle  string `json:"filter_all_title"`
	StatusAvailable string `json:"status_available"`
	StatusBusy      string `json:"status_busy"`
	StatusError     string `json:"status_error"`
	NextUp          string `json:"next_up"`
	NowPrefix       string `json:"now_prefix"`
	UpcomingTitle   string `json:"upcoming_title"`
}

// ThemeConfig holds styling, layout, branding assets, and labels for a tenant.
type ThemeConfig struct {
	Template                 string      `json:"template,omitempty"`
	RowLayout                string      `json:"row_layout"`
	LogoURL                  string      `json:"logo_url"`
	FooterImageURL           string      `json:"footer_image_url"`
	SingleRoomLogoURL        string      `json:"single_room_logo_url"`
	SingleRoomStatusFontSize string      `json:"single_room_status_font_size"`
	ShowWeekdayInTime        bool        `json:"show_weekday_in_time"`
	TimeFormat               string      `json:"time_format,omitempty"`
	BodyBg                   string      `json:"body_bg"`
	CardBg                   string      `json:"card_bg"`
	CardBorder               string      `json:"card_border"`
	TitleBarBg               string      `json:"title_bar_bg"`
	PrimaryFont              string      `json:"primary_font"`
	OpenColor                string      `json:"open_color"`
	OpenDarkColor            string      `json:"open_dark_color"`
	BusyColor                string      `json:"busy_color"`
	UpcomingColor            string      `json:"upcoming_color"`
	ErrorColor               string      `json:"error_color"`
	Labels                   ThemeLabels `json:"labels"`
}

// DefaultStandardTheme returns the default MeetEasier theme configuration.
func DefaultStandardTheme() ThemeConfig {
	return ThemeConfig{
		Template:                 TemplateClassic,
		RowLayout:                RowLayoutStandard,
		LogoURL:                  "/img/logo.png",
		FooterImageURL:           "",
		SingleRoomLogoURL:        "",
		SingleRoomStatusFontSize: "18vw",
		ShowWeekdayInTime:        false,
		BodyBg:                   "#191919",
		CardBg:                   "#333333",
		CardBorder:               "#474747",
		TitleBarBg:               "#333333",
		PrimaryFont:              "#ffffff",
		OpenColor:                "#3adb76",
		OpenDarkColor:            "#289952",
		BusyColor:                "#f04124",
		UpcomingColor:            "#ffae00",
		ErrorColor:               "#f3840e",
		Labels:                   ThemeLabels{},
	}
}

// DefaultCompactTheme returns a compact, responsive, two-column theme preset (compact two-column layout).
func DefaultCompactTheme() ThemeConfig {
	return ThemeConfig{
		Template:                 TemplateClassic,
		RowLayout:                RowLayoutCompact,
		LogoURL:                  "/img/logo.png",
		FooterImageURL:           "",
		SingleRoomLogoURL:        "",
		SingleRoomStatusFontSize: "10vw",
		ShowWeekdayInTime:        true,
		BodyBg:                   "#191919",
		CardBg:                   "#333333",
		CardBorder:               "#474747",
		TitleBarBg:               "#333333",
		PrimaryFont:              "#ffffff",
		OpenColor:                "#3adb76",
		OpenDarkColor:            "#289952",
		BusyColor:                "#f04124",
		UpcomingColor:            "#ffae00",
		ErrorColor:               "#f3840e",
		Labels:                   ThemeLabels{},
	}
}

func clearBuiltInLabel(dst *string, defaults ...string) bool {
	cur := strings.TrimSpace(*dst)
	if cur == "" {
		return false
	}
	for _, d := range defaults {
		if cur == d {
			*dst = ""
			return true
		}
	}
	return false
}

// StripBuiltInDefaultLabels clears legacy hardcoded Standard/Compact preset label values
// so uncustomized tenant labels automatically follow the active language.
func StripBuiltInDefaultLabels(l *ThemeLabels) bool {
	if l == nil {
		return false
	}
	changed := false
	if clearBuiltInLabel(&l.NavbarTitle, "Conference Room Availability", "Møterom") {
		changed = true
	}
	if clearBuiltInLabel(&l.FilterTitle, "Locations", "Lokasjoner") {
		changed = true
	}
	if clearBuiltInLabel(&l.FilterAllTitle, "All Conference Rooms", "Alle rom") {
		changed = true
	}
	if clearBuiltInLabel(&l.StatusAvailable, "Open", "Ledig") {
		changed = true
	}
	if clearBuiltInLabel(&l.StatusBusy, "Busy", "Opptatt") {
		changed = true
	}
	if clearBuiltInLabel(&l.StatusError, "Error", "Feil") {
		changed = true
	}
	if clearBuiltInLabel(&l.NextUp, "Next Up", "Neste") {
		changed = true
	}
	if clearBuiltInLabel(&l.NowPrefix, "Now", "Nå") {
		changed = true
	}
	if clearBuiltInLabel(&l.UpcomingTitle, "Upcoming", "Kommer") {
		changed = true
	}
	return changed
}

// DefaultGlassTheme returns a modern OLED dark glass theme preset with ambient status glow.
func DefaultGlassTheme() ThemeConfig {
	return ThemeConfig{
		Template:                 TemplateGlass,
		RowLayout:                RowLayoutStandard,
		LogoURL:                  "/img/logo.png",
		FooterImageURL:           "",
		SingleRoomLogoURL:        "",
		SingleRoomStatusFontSize: "4.2rem",
		ShowWeekdayInTime:        false,
		BodyBg:                   "#050608",
		CardBg:                   "#111318",
		CardBorder:               "#262a33",
		TitleBarBg:               "#111318",
		PrimaryFont:              "#ffffff",
		OpenColor:                "#22c55e",
		OpenDarkColor:            "#16a34a",
		BusyColor:                "#ef4444",
		UpcomingColor:            "#f59e0b",
		ErrorColor:               "#f97316",
		Labels:                   ThemeLabels{},
	}
}

// NormalizeTemplate maps an arbitrary template name to a supported template ID, defaulting to TemplateClassic.
func NormalizeTemplate(tpl string) string {
	switch strings.ToLower(strings.TrimSpace(tpl)) {
	case TemplateGlass:
		return TemplateGlass
	default:
		return TemplateClassic
	}
}

// ThemeForPreset returns a copy of the preset theme or falls back to Standard.
func ThemeForPreset(preset string) ThemeConfig {
	switch strings.ToLower(strings.TrimSpace(preset)) {
	case PresetCompact:
		return DefaultCompactTheme()
	case PresetGlass:
		return DefaultGlassTheme()
	default:
		return DefaultStandardTheme()
	}
}

// ThemeAssetData represents a base64-encoded image bundled inside a ThemeBundle JSON.
type ThemeAssetData struct {
	ContentType string `json:"content_type"`
	DataBase64  string `json:"data_base64"`
}

// ThemeBundle is a portable JSON package for exporting and importing tenant themes and assets.
type ThemeBundle struct {
	Version             int                       `json:"version"`
	Slug                string                    `json:"slug,omitempty"`
	Name                string                    `json:"name,omitempty"`
	Domains             string                    `json:"domains,omitempty"`
	AllowedIPs          string                    `json:"allowed_ips,omitempty"`
	IsDefault           *bool                     `json:"is_default,omitempty"`
	ProviderType        string                    `json:"provider_type,omitempty"`
	OAuthClientID       string                    `json:"oauth_client_id,omitempty"`
	OAuthAuthority      string                    `json:"oauth_authority,omitempty"`
	ExchangeDomain      string                    `json:"exchange_domain,omitempty"`
	MaxDays             int                       `json:"max_days,omitempty"`
	MaxRoomLists        int                       `json:"max_room_lists,omitempty"`
	MaxRooms            int                       `json:"max_rooms,omitempty"`
	MaxItems            int                       `json:"max_items,omitempty"`
	RoomBlacklist       string                    `json:"room_blacklist,omitempty"`
	PollIntervalSeconds   int                       `json:"poll_interval_seconds,omitempty"`
	PrivacyMode           string                    `json:"privacy_mode,omitempty"`
	Language              string                    `json:"language,omitempty"`
	BookingEnabled        *bool                     `json:"booking_enabled,omitempty"`
	BookingOrganizerEmail string                    `json:"booking_organizer_email,omitempty"`
	BookingDefaultSubject string                    `json:"booking_default_subject,omitempty"`
	ThemePreset           string                    `json:"theme_preset,omitempty"`
	Theme               ThemeConfig               `json:"theme"`
	CustomCSS           string                    `json:"custom_css,omitempty"`
	Assets              map[string]ThemeAssetData `json:"assets,omitempty"`
}

// Tenant represents an isolated tenant with custom domains, backend credentials, and styling.
type Tenant struct {
	ID                  int64       `json:"id"`
	Slug                string      `json:"slug"`
	Name                string      `json:"name"`
	Domains             string      `json:"domains"`
	AllowedIPs          string      `json:"allowed_ips"`
	IsDefault           bool        `json:"is_default"`
	ProviderType        string      `json:"provider_type"`
	OAuthClientID       string      `json:"oauth_client_id"`
	OAuthAuthority      string      `json:"oauth_authority"`
	OAuthClientSecret   string      `json:"-"`
	HasClientSecret     bool        `json:"has_client_secret"`
	ExchangeDomain      string      `json:"exchange_domain"`
	MaxDays             int         `json:"max_days"`
	MaxRoomLists        int         `json:"max_room_lists"`
	MaxRooms            int         `json:"max_rooms"`
	MaxItems            int         `json:"max_items"`
	RoomBlacklist       string      `json:"room_blacklist"`
	PrivacyMode           string      `json:"privacy_mode"`
	Language              string      `json:"language"`
	BookingEnabled        bool        `json:"booking_enabled"`
	BookingPIN            string      `json:"-"`
	HasBookingPIN         bool        `json:"has_booking_pin"`
	BookingOrganizerEmail string      `json:"booking_organizer_email"`
	BookingDefaultSubject string      `json:"booking_default_subject"`
	ThemePreset           string      `json:"theme_preset"`
	Theme               ThemeConfig `json:"theme"`
	CustomCSS           string      `json:"custom_css"`
	PollIntervalSeconds int         `json:"poll_interval_seconds"`
	CreatedAt           time.Time   `json:"created_at"`
	UpdatedAt           time.Time   `json:"updated_at"`
}

func splitAllowedIPTokens(raw string) []string {
	normalized := strings.ReplaceAll(raw, "\r\n", "\n")
	normalized = strings.ReplaceAll(normalized, ",", "\n")
	var out []string
	for _, line := range strings.Split(normalized, "\n") {
		for _, tok := range strings.Fields(line) {
			if tok != "" {
				out = append(out, tok)
			}
		}
	}
	return out
}

// ValidateAllowedIPs checks that every configured IP or CIDR entry in raw is valid.
func ValidateAllowedIPs(raw string) error {
	for _, tok := range splitAllowedIPTokens(raw) {
		if strings.Contains(tok, "/") {
			if _, err := netip.ParsePrefix(tok); err != nil {
				return fmt.Errorf("%q: %w", tok, err)
			}
		} else {
			if _, err := netip.ParseAddr(tok); err != nil {
				return fmt.Errorf("%q: %w", tok, err)
			}
		}
	}
	return nil
}

// ExtractClientIP normalizes a host:port or raw IP string into a clean IP address string.
func ExtractClientIP(remoteAddr string) string {
	raw := strings.TrimSpace(remoteAddr)
	if idx := strings.Index(raw, ","); idx != -1 {
		raw = strings.TrimSpace(raw[:idx])
	}
	if host, _, err := net.SplitHostPort(raw); err == nil {
		raw = host
	}
	raw = strings.Trim(raw, "[]")
	if addr, err := netip.ParseAddr(raw); err == nil {
		return addr.Unmap().String()
	}
	return raw
}

// IsIPAllowed returns true if AllowedIPs is empty or if clientIP matches any configured IP or CIDR range.
func (t Tenant) IsIPAllowed(clientIP string) bool {
	tokens := splitAllowedIPTokens(t.AllowedIPs)
	if len(tokens) == 0 {
		return true
	}
	cleanIP := ExtractClientIP(clientIP)
	addr, err := netip.ParseAddr(cleanIP)
	if err != nil {
		return false
	}
	addr = addr.Unmap()

	for _, tok := range tokens {
		if strings.Contains(tok, "/") {
			if pfx, err := netip.ParsePrefix(tok); err == nil {
				if pfx.Masked().Contains(addr) {
					return true
				}
			}
		} else {
			if ruleAddr, err := netip.ParseAddr(tok); err == nil {
				if ruleAddr.Unmap() == addr {
					return true
				}
			}
		}
	}
	return false
}

// DomainList returns normalized lowercased hostnames configured for this tenant.
func (t Tenant) DomainList() []string {
	var out []string
	for _, part := range strings.Split(t.Domains, ",") {
		d := strings.ToLower(strings.TrimSpace(part))
		if d != "" {
			out = append(out, d)
		}
	}
	return out
}

// BlacklistSet returns lowercased room emails on the blacklist.
func (t Tenant) BlacklistSet() map[string]struct{} {
	res := make(map[string]struct{})
	normalized := strings.ReplaceAll(t.RoomBlacklist, "\r\n", "\n")
	normalized = strings.ReplaceAll(normalized, ",", "\n")
	for _, line := range strings.Split(normalized, "\n") {
		email := strings.ToLower(strings.TrimSpace(line))
		if email != "" {
			res[email] = struct{}{}
		}
	}
	return res
}

// MarshalTheme serializes the ThemeConfig into JSON.
func (t Tenant) MarshalTheme() (string, error) {
	b, err := json.Marshal(t.Theme)
	if err != nil {
		return "", err
	}
	return string(b), nil
}

// Appointment mirrors the calendar event contract used by MeetEasier UI and API.
type Appointment struct {
	ID        string `json:"ID,omitempty"`
	Subject   string `json:"Subject"`
	Organizer string `json:"Organizer"`
	Start     int64  `json:"Start"`
	End       int64  `json:"End"`
	Private   bool   `json:"Private"`
}

// BookingRequest represents a room booking, extension, or early termination command from a room display or API.
type BookingRequest struct {
	RoomAlias       string `json:"room_alias"`
	Action          string `json:"action"`
	DurationMinutes int    `json:"duration_minutes"`
	Subject         string `json:"subject,omitempty"`
	PIN             string `json:"pin,omitempty"`
}

// Room mirrors the room object returned by /api/rooms and rendered by templates.
type Room struct {
	Roomlist     string        `json:"Roomlist"`
	Name         string        `json:"Name"`
	RoomAlias    string        `json:"RoomAlias"`
	Email        string        `json:"Email"`
	Busy         bool          `json:"Busy"`
	ErrorMessage string        `json:"ErrorMessage,omitempty"`
	Appointments []Appointment `json:"Appointments"`
}

// RoomlistSlug returns the CSS-safe filter slug for the room's roomlist.
func (r Room) RoomlistSlug() string {
	return Slugify(r.Roomlist)
}

// Slugify converts a display name to a URL/CSS-safe lowercased hyphenated slug.
func Slugify(input string) string {
	fields := strings.Fields(strings.ToLower(strings.TrimSpace(input)))
	return strings.Join(fields, "-")
}

// AvailableBookingDurations returns candidate quick-booking durations (in minutes)
// that fit cleanly before the next scheduled meeting.
func AvailableBookingDurations(room Room, afterCurrent bool, now time.Time) []int {
	nowMs := now.UnixMilli()
	var presets []int
	var gapMinutes int
	hasGapLimit := false

	if !afterCurrent {
		if room.Busy {
			return nil
		}
		presets = []int{15, 30, 45, 60, 90, 120}
		for _, a := range room.Appointments {
			if a.Start > nowMs {
				gapMinutes = int(time.UnixMilli(a.Start).Sub(now).Minutes())
				hasGapLimit = true
				break
			}
		}
	} else {
		if !room.Busy || len(room.Appointments) == 0 {
			return nil
		}
		presets = []int{15, 30, 60}
		currEnd := room.Appointments[0].End
		if len(room.Appointments) > 1 && room.Appointments[1].Start >= currEnd {
			gapMinutes = int(time.UnixMilli(room.Appointments[1].Start).Sub(time.UnixMilli(currEnd)).Minutes())
			hasGapLimit = true
		}
	}

	if !hasGapLimit {
		if !afterCurrent {
			return []int{15, 30, 60, 120}
		}
		return presets
	}

	var out []int
	for _, p := range presets {
		if p <= gapMinutes {
			out = append(out, p)
			if len(out) == 4 {
				break
			}
		}
	}
	if len(out) == 0 && gapMinutes >= 5 {
		out = append(out, gapMinutes)
	}
	return out
}

// TenantStatus summarizes cached calendar sync status for a tenant.
type TenantStatus struct {
	TenantID      int64     `json:"tenant_id"`
	TenantSlug    string    `json:"tenant_slug"`
	Rooms         []Room    `json:"rooms"`
	Roomlists     []string  `json:"roomlists"`
	LastSync      time.Time `json:"last_sync"`
	LastError     string    `json:"last_error"`
	IsStale                 bool      `json:"is_stale"`
	Syncing                 bool      `json:"syncing"`
	Initialized             bool      `json:"initialized"`
	LastSyncDurationSeconds float64   `json:"last_sync_duration_seconds,omitempty"`
	SyncSuccessTotal        uint64    `json:"sync_success_total,omitempty"`
	SyncErrorTotal          uint64    `json:"sync_error_total,omitempty"`
}

// AdminUser represents an administrator account stored in SQLite.
type AdminUser struct {
	ID           int64
	Username     string
	PasswordHash string
	CreatedAt    time.Time
}

// TenantAsset stores uploaded tenant images (logo, footer, etc.) in SQLite.
type TenantAsset struct {
	TenantSlug  string
	AssetKey    string
	ContentType string
	Data        []byte
	UpdatedAt   time.Time
}

