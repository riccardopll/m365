package watch

import (
	"encoding/json"
	"net/url"
	"slices"
	"strings"

	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/web"
)

const (
	settingsFile = "watch.json"
	stateFile    = "watch-state.json"
	lockFile     = "watch.lock"

	AuthSignature = "signature"
	AuthBearer    = "bearer"
)

type Route struct {
	Account    string `json:"account"`
	Kind       string `json:"kind"`
	URL        string `json:"url"`
	Secret     string `json:"secret"`
	Auth       string `json:"auth,omitempty"`
	FolderID   string `json:"folder_id,omitempty"`
	Folder     string `json:"folder,omitempty"`
	Unfiltered bool   `json:"unfiltered,omitempty"`
}

func (r Route) Watching() string {
	if r.Kind == KindMail {
		return "new mail in " + r.Folder
	}
	if r.Unfiltered {
		return "all chats and channels"
	}
	return "direct chats, mentions of the account or of a group, and threads it wrote in"
}

type SkipRule struct {
	Account string `json:"account"`
	Kind    string `json:"kind"`
	Rule    string `json:"rule"`
	Created string `json:"created"`
}

type Settings struct {
	Version   int        `json:"version"`
	Routes    []Route    `json:"routes"`
	SkipRules []SkipRule `json:"skip_rules"`
}

func LoadSettings(dir string) (Settings, error) {
	raw, err := config.Read(dir, settingsFile)
	if err != nil {
		return Settings{}, err
	}
	settings := Settings{Version: 1}
	if raw == nil {
		return settings, nil
	}
	if json.Unmarshal(raw, &settings) != nil || settings.Version != 1 {
		return Settings{}, config.Errorf("The m365 watch settings in %s are invalid.", settingsFile)
	}
	return settings, nil
}

func SaveSettings(dir string, settings Settings) error {
	settings.Version = 1
	raw, err := json.MarshalIndent(settings, "", "  ")
	if err != nil {
		return config.Errorf("Could not save the m365 watch settings.")
	}
	return config.Write(dir, settingsFile, raw)
}

func (s Settings) Route(account, kind string) (Route, bool) {
	for _, route := range s.Routes {
		if route.Account == account && route.Kind == kind {
			return route, true
		}
	}
	return Route{}, false
}

func (s *Settings) SetRoute(route Route) {
	s.RemoveRoute(route.Account, route.Kind)
	s.Routes = append(s.Routes, route)
	slices.SortFunc(s.Routes, func(left, right Route) int {
		return strings.Compare(left.Account+"\n"+left.Kind, right.Account+"\n"+right.Kind)
	})
}

func (s *Settings) RemoveRoute(account, kind string) bool {
	before := len(s.Routes)
	s.Routes = slices.DeleteFunc(s.Routes, func(route Route) bool {
		return route.Account == account && route.Kind == kind
	})
	return len(s.Routes) != before
}

func (s *Settings) AddSkipRule(rule SkipRule) bool {
	for _, existing := range s.SkipRules {
		if existing.Account == rule.Account && existing.Kind == rule.Kind && existing.Rule == rule.Rule {
			return false
		}
	}
	s.SkipRules = append(s.SkipRules, rule)
	slices.SortFunc(s.SkipRules, func(left, right SkipRule) int {
		return strings.Compare(left.Account+"\n"+left.Kind+"\n"+left.Rule, right.Account+"\n"+right.Kind+"\n"+right.Rule)
	})
	return true
}

func (s *Settings) RemoveSkipRule(account, kind, rule string) bool {
	before := len(s.SkipRules)
	s.SkipRules = slices.DeleteFunc(s.SkipRules, func(existing SkipRule) bool {
		return existing.Account == account && existing.Kind == kind && existing.Rule == rule
	})
	return len(s.SkipRules) != before
}

func ValidateRoute(raw, secret, auth string) (string, error) {
	target, err := url.Parse(strings.TrimSpace(raw))
	if err != nil || target.Host == "" {
		return "", config.Errorf("The webhook URL is not a URL.")
	}
	if !web.IsSecureOrLocal(target) {
		return "", config.Errorf("The webhook URL must start with https://.")
	}
	if len(secret) < 16 {
		return "", config.Errorf("The route secret must be at least 16 characters long.")
	}
	if auth == AuthBearer && strings.ContainsFunc(secret, func(r rune) bool { return r <= ' ' || r > '~' }) {
		return "", config.Errorf("The bearer key must be the key alone, without spaces or an \"Authorization: Bearer\" prefix.")
	}
	return target.String(), nil
}

func ValidateSkipRule(kind, value string) (string, error) {
	rule, ok := NormalizeSkipRule(value)
	if !ok {
		return "", config.Errorf("The skip rule is empty, too long, or has control characters.")
	}
	if kind == KindMail && strings.ContainsFunc(rule, isJSSpace) {
		return "", config.Errorf("A mail skip rule is an address, a domain, or a pattern with *, without spaces.")
	}
	return rule, nil
}
