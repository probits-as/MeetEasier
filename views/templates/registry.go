package templates

import (
	"github.com/a-h/templ"

	"github.com/probits-as/meeteasier/internal/i18n"
	"github.com/probits-as/meeteasier/internal/model"
	"github.com/probits-as/meeteasier/views/flightboard"
	"github.com/probits-as/meeteasier/views/singleroom"
	"github.com/probits-as/meeteasier/views/templates/glass"
)

// DisplayTemplate defines a full-page display template (flightboard + single-room).
type DisplayTemplate interface {
	ID() string
	FlightboardPage(tenant model.Tenant, status model.TenantStatus, activeFilter string, explicitTenant bool, tr i18n.Translations) templ.Component
	FlightboardPartial(tenant model.Tenant, status model.TenantStatus, activeFilter string, explicitTenant bool, tr i18n.Translations) templ.Component
	SingleRoomPage(tenant model.Tenant, room model.Room, alias string, found bool, initialized bool, explicitTenant bool, tr i18n.Translations, flashMsg string, errMsg string) templ.Component
	SingleRoomPartial(tenant model.Tenant, room model.Room, found bool, initialized bool, explicitTenant bool, tr i18n.Translations, flashMsg string, errMsg string) templ.Component
}

type classicTemplate struct{}

func (classicTemplate) ID() string { return model.TemplateClassic }

func (classicTemplate) FlightboardPage(tenant model.Tenant, status model.TenantStatus, activeFilter string, explicitTenant bool, tr i18n.Translations) templ.Component {
	return flightboard.FlightboardPage(tenant, status, activeFilter, explicitTenant, tr)
}

func (classicTemplate) FlightboardPartial(tenant model.Tenant, status model.TenantStatus, activeFilter string, explicitTenant bool, tr i18n.Translations) templ.Component {
	return flightboard.FlightboardRows(tenant, status, activeFilter, explicitTenant, tr)
}

func (classicTemplate) SingleRoomPage(tenant model.Tenant, room model.Room, alias string, found bool, initialized bool, explicitTenant bool, tr i18n.Translations, flashMsg string, errMsg string) templ.Component {
	return singleroom.SingleRoomPage(tenant, room, alias, found, initialized, explicitTenant, tr, flashMsg, errMsg)
}

func (classicTemplate) SingleRoomPartial(tenant model.Tenant, room model.Room, found bool, initialized bool, explicitTenant bool, tr i18n.Translations, flashMsg string, errMsg string) templ.Component {
	return singleroom.SingleRoomContent(tenant, room, found, initialized, explicitTenant, tr, flashMsg, errMsg)
}

type glassTemplate struct{}

func (glassTemplate) ID() string { return model.TemplateGlass }

func (glassTemplate) FlightboardPage(tenant model.Tenant, status model.TenantStatus, activeFilter string, explicitTenant bool, tr i18n.Translations) templ.Component {
	return glass.FlightboardPage(tenant, status, activeFilter, explicitTenant, tr)
}

func (glassTemplate) FlightboardPartial(tenant model.Tenant, status model.TenantStatus, activeFilter string, explicitTenant bool, tr i18n.Translations) templ.Component {
	return glass.FlightboardPartial(tenant, status, activeFilter, explicitTenant, tr)
}

func (glassTemplate) SingleRoomPage(tenant model.Tenant, room model.Room, alias string, found bool, initialized bool, explicitTenant bool, tr i18n.Translations, flashMsg string, errMsg string) templ.Component {
	return glass.SingleRoomPage(tenant, room, alias, found, initialized, explicitTenant, tr, flashMsg, errMsg)
}

func (glassTemplate) SingleRoomPartial(tenant model.Tenant, room model.Room, found bool, initialized bool, explicitTenant bool, tr i18n.Translations, flashMsg string, errMsg string) templ.Component {
	return glass.SingleRoomPartial(tenant, room, found, initialized, explicitTenant, tr, flashMsg, errMsg)
}

var registry = map[string]DisplayTemplate{
	model.TemplateClassic: classicTemplate{},
	model.TemplateGlass:   glassTemplate{},
}

// Resolve returns the DisplayTemplate configured for theme, falling back to classic.
func Resolve(theme model.ThemeConfig) DisplayTemplate {
	if tpl, ok := registry[model.NormalizeTemplate(theme.Template)]; ok {
		return tpl
	}
	return registry[model.TemplateClassic]
}

// Available returns supported template IDs in display order.
func Available() []string {
	return []string{model.TemplateClassic, model.TemplateGlass}
}
