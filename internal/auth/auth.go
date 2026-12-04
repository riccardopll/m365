// Package auth signs Microsoft accounts in once and renews their mail and Teams credentials.
package auth

import (
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"sort"
	"strings"
	"time"

	"github.com/riccardopll/m365/internal/config"
)

const (
	// DefaultClientID is the Microsoft Teams client. Its sign-in covers both the Teams
	// messaging service and Microsoft Graph mail.
	DefaultClientID = "1fec8e78-bce4-4aaf-ab1b-5451cc387264"
	graphScope      = "https://graph.microsoft.com/.default offline_access openid profile"
	teamsScope      = "https://api.spaces.skype.com/.default offline_access openid profile"
	sessionFile     = "session.json"
	minLifetime     = 300 * time.Second
	verificationURL = "https://microsoft.com/devicelogin"
)

var requiredMailScopes = []string{"Mail.ReadWrite", "Mail.Send"}

// Session is one signed-in account as saved on disk.
type Session struct {
	Tenant         string  `json:"tenant"`
	ClientID       string  `json:"client_id"`
	RefreshToken   string  `json:"refresh_token"`
	DisplayName    string  `json:"display_name"`
	Username       string  `json:"username"`
	AccountID      string  `json:"account_id"`
	GraphToken     string  `json:"graph_token"`
	GraphExpiresAt float64 `json:"graph_expires_at"`
	GraphScopes    string  `json:"graph_scopes"`
	SkypeToken     string  `json:"skype_token"`
	SkypeID        string  `json:"skype_id"`
}

// Name is what `--account` selects a login by.
func (s Session) Name() string {
	if s.Username != "" {
		return s.Username
	}
	return s.AccountID
}

type sessionFileContent struct {
	Version  int       `json:"version"`
	Accounts []Session `json:"accounts"`
}

// GraphCredentials authorize Microsoft Graph calls for one account.
type GraphCredentials struct {
	AccessToken string
	ExpiresAt   time.Time
	DisplayName string
	Username    string
	Scopes      []string
}

// TeamsCredentials authorize Teams messaging calls for one account.
type TeamsCredentials struct {
	SkypeToken  string
	ExpiresAt   time.Time
	DisplayName string
	Username    string
	Region      string
	SkypeID     string
}

// Account describes a signed-in account without its secrets.
type Account struct {
	Name        string
	DisplayName string
	Tenant      string
}

// SignIn reports what a new or imported login can do.
type SignIn struct {
	DisplayName string
	Username    string
	MailError   error
	TeamsError  error
}

// Manager reads, renews, and saves logins.
type Manager struct {
	Dir         string
	LoginURL    string
	AuthzURL    string
	HTTP        *http.Client
	Stderr      io.Writer
	OpenBrowser func(target string)
	Sleep       func(time.Duration)
}

func NewManager() *Manager {
	return &Manager{
		Dir:      config.Dir(),
		LoginURL: "https://login.microsoftonline.com",
		AuthzURL: "https://authsvc.teams.microsoft.com/v1.0/authz",
		HTTP: &http.Client{
			Timeout: 20 * time.Second,
			CheckRedirect: func(*http.Request, []*http.Request) error {
				return http.ErrUseLastResponse
			},
		},
		Stderr:      os.Stderr,
		OpenBrowser: openBrowser,
		Sleep:       time.Sleep,
	}
}

func openBrowser(target string) {
	opener := "xdg-open"
	if runtime.GOOS == "darwin" {
		opener = "open"
	}
	// The printed URL and code also work when no browser can be opened.
	if command := exec.Command(opener, target); command.Start() == nil {
		go func() { _ = command.Wait() }()
	}
}

func (m *Manager) endpoint(tenant, operation string) string {
	return fmt.Sprintf("%s/%s/oauth2/v2.0/%s", m.LoginURL, tenant, operation)
}

type invalidStoreError struct{ error }

func (e invalidStoreError) Unwrap() error { return e.error }

func (m *Manager) readSessions() ([]Session, error) {
	raw, err := config.Read(m.Dir, sessionFile)
	if err != nil || raw == nil {
		return nil, err
	}
	invalid := invalidStoreError{config.Errorf(
		"The saved m365 logins are invalid. Run `m365 login` again.",
	)}
	var content sessionFileContent
	if json.Unmarshal(raw, &content) != nil || content.Version != 1 {
		return nil, invalid
	}
	for _, session := range content.Accounts {
		_, tenantErr := validateTenant(session.Tenant)
		_, clientErr := validateClientID(session.ClientID)
		if session.RefreshToken == "" || tenantErr != nil || clientErr != nil {
			return nil, invalid
		}
	}
	return content.Accounts, nil
}

func (m *Manager) writeSessions(sessions []Session) error {
	if len(sessions) == 0 {
		return config.Remove(m.Dir, sessionFile)
	}
	raw, err := json.Marshal(sessionFileContent{Version: 1, Accounts: sessions})
	if err != nil {
		return config.Errorf("Could not save the m365 logins.")
	}
	return config.Write(m.Dir, sessionFile, raw)
}

// withSession adds a session, replacing an earlier one for the same account.
func withSession(sessions []Session, session Session) []Session {
	updated := []Session{session}
	for _, other := range sessions {
		if !strings.EqualFold(other.Name(), session.Name()) {
			updated = append(updated, other)
		}
	}
	sort.Slice(updated, func(i, j int) bool {
		return strings.ToLower(updated[i].Name()) < strings.ToLower(updated[j].Name())
	})
	return updated
}

func selectSession(sessions []Session, account string) (Session, error) {
	if len(sessions) == 0 {
		return Session{}, config.Errorf("No saved login was found. Run `m365 login` to sign in.")
	}
	names := make([]string, len(sessions))
	for i, session := range sessions {
		names[i] = session.Name()
	}
	signedIn := strings.Join(names, ", ")
	if account == "" {
		if len(sessions) == 1 {
			return sessions[0], nil
		}
		return Session{}, config.Errorf(
			"More than one account is signed in. Pass `--account` with one of: %s", signedIn,
		)
	}
	wanted := strings.ToLower(account)
	var exact, partial []Session
	for _, session := range sessions {
		name := strings.ToLower(session.Name())
		if name == wanted {
			exact = append(exact, session)
		}
		if strings.Contains(name, wanted) {
			partial = append(partial, session)
		}
	}
	matches := exact
	if len(matches) == 0 {
		matches = partial
	}
	if len(matches) == 1 {
		return matches[0], nil
	}
	problem := "No signed-in account matches"
	if len(matches) > 1 {
		problem = "More than one signed-in account matches"
	}
	return Session{}, config.Errorf("%s %q. Signed in: %s", problem, account, signedIn)
}

// GrantedScopes shortens permission names, e.g. `Mail.Send` for
// `https://graph.microsoft.com/Mail.Send`.
func GrantedScopes(scopes string) []string {
	unique := map[string]bool{}
	for _, scope := range strings.Fields(scopes) {
		unique[scope[strings.LastIndex(scope, "/")+1:]] = true
	}
	short := make([]string, 0, len(unique))
	for scope := range unique {
		short = append(short, scope)
	}
	sort.Strings(short)
	return short
}

func graphCredentials(session Session) (GraphCredentials, error) {
	scopes := GrantedScopes(session.GraphScopes)
	granted := map[string]bool{}
	for _, scope := range scopes {
		granted[strings.ToLower(scope)] = true
	}
	var missing []string
	for _, scope := range requiredMailScopes {
		if !granted[strings.ToLower(scope)] {
			missing = append(missing, scope)
		}
	}
	if len(missing) > 0 {
		return GraphCredentials{}, config.Errorf(
			"This sign-in was not granted Outlook mail access (missing %s). Your organization "+
				"may restrict it. Sign in through an app registration that has those delegated "+
				"Microsoft Graph permissions: `m365 login --client-id <application-id>`.",
			strings.Join(missing, ", "),
		)
	}
	return GraphCredentials{
		AccessToken: session.GraphToken,
		ExpiresAt:   unixTime(session.GraphExpiresAt),
		DisplayName: session.DisplayName,
		Username:    session.Username,
		Scopes:      scopes,
	}, nil
}

func teamsCredentials(session Session) (TeamsCredentials, error) {
	claims, err := jwtClaims(session.SkypeToken)
	if err != nil {
		return TeamsCredentials{}, err
	}
	expiresAt, err := positiveNumber(claims, "exp")
	if err != nil {
		return TeamsCredentials{}, err
	}
	region, _ := claims["rgn"].(string)
	if !regionPattern.MatchString(region) {
		return TeamsCredentials{}, config.Errorf("The Teams token has no valid messaging region.")
	}
	skypeID, _ := claims["skypeid"].(string)
	if skypeID == "" {
		return TeamsCredentials{}, config.Errorf("The Teams token names no account.")
	}
	if session.SkypeID != "" && skypeID != session.SkypeID {
		return TeamsCredentials{}, config.Errorf(
			"The renewed Teams credential belongs to a different account.",
		)
	}
	return TeamsCredentials{
		SkypeToken:  session.SkypeToken,
		ExpiresAt:   unixTime(expiresAt),
		DisplayName: session.DisplayName,
		Username:    session.Username,
		Region:      region,
		SkypeID:     skypeID,
	}, nil
}

func unixTime(seconds float64) time.Time {
	return time.Unix(0, int64(seconds*float64(time.Second)))
}

func withGraphTokens(session Session, result map[string]any) (Session, error) {
	accessToken, err := requiredText(result, "access_token")
	if err != nil {
		return session, err
	}
	lifetime, err := positiveNumber(result, "expires_in")
	if err != nil {
		return session, err
	}
	if lifetime < minLifetime.Seconds() {
		return session, config.Errorf(
			"Microsoft returned an access token that is already near expiry.",
		)
	}
	scopes, err := requiredText(result, "scope")
	if err != nil {
		return session, err
	}
	session.GraphToken = accessToken
	session.GraphExpiresAt = float64(time.Now().UnixNano())/float64(time.Second) + lifetime
	session.GraphScopes = scopes
	return withRotatedRefreshToken(session, result)
}

func withRotatedRefreshToken(session Session, result map[string]any) (Session, error) {
	if _, rotated := result["refresh_token"]; rotated {
		refreshToken, err := requiredText(result, "refresh_token")
		if err != nil {
			return session, err
		}
		session.RefreshToken = refreshToken
	}
	return session, nil
}

func (m *Manager) refresh(session Session, scope string) (map[string]any, error) {
	result, err := m.post(m.endpoint(session.Tenant, "token"), url.Values{
		"client_id":     {session.ClientID},
		"grant_type":    {"refresh_token"},
		"refresh_token": {session.RefreshToken},
		"scope":         {scope},
	}, "")
	if err != nil {
		return nil, err
	}
	if _, present := result["id_token"]; present && session.AccountID != "" {
		idToken, err := requiredText(result, "id_token")
		if err != nil {
			return nil, err
		}
		claims, err := jwtClaims(idToken)
		if err != nil {
			return nil, err
		}
		if renewedAccount, _ := claims["oid"].(string); renewedAccount != session.AccountID {
			return nil, config.Errorf("The renewed credential belongs to a different account.")
		}
	}
	return result, nil
}

// renewGraph refreshes the Graph access token. The returned session carries the rotated
// refresh token even when the granted permissions are then rejected by the caller.
func (m *Manager) renewGraph(session Session) (Session, error) {
	result, err := m.refresh(session, graphScope)
	if err != nil {
		return session, err
	}
	return withGraphTokens(session, result)
}

// renewTeams exchanges the sign-in for a Teams messaging token. `save` persists the rotated
// refresh token before the exchange, so a later service failure cannot lose it.
func (m *Manager) renewTeams(session Session, save func(Session) error) (Session, error) {
	result, err := m.refresh(session, teamsScope)
	if err != nil {
		return session, err
	}
	accessToken, err := requiredText(result, "access_token")
	if err != nil {
		return session, err
	}
	session, err = withRotatedRefreshToken(session, result)
	if err != nil {
		return session, err
	}
	session.SkypeToken = ""
	if err := save(session); err != nil {
		return session, err
	}
	exchanged, err := m.post(m.AuthzURL, nil, accessToken)
	if err != nil {
		return session, err
	}
	tokens, _ := exchanged["tokens"].(map[string]any)
	if tokens == nil {
		return session, config.Errorf("Teams authentication returned no tokens.")
	}
	skypeToken, err := requiredText(tokens, "skypeToken")
	if err != nil {
		return session, err
	}
	updated := session
	updated.SkypeToken = skypeToken
	credentials, err := teamsCredentials(updated)
	if err != nil {
		return session, err
	}
	if time.Until(credentials.ExpiresAt) < minLifetime {
		return session, config.Errorf("Microsoft returned a Teams token that is already near expiry.")
	}
	updated.SkypeID = credentials.SkypeID
	return updated, nil
}

// LoginOptions configure a device-code sign-in.
type LoginOptions struct {
	Tenant      string
	ClientID    string
	OpenBrowser bool
}

// Login signs an account in with a device code and saves it next to the existing logins.
func (m *Manager) Login(options LoginOptions) (SignIn, error) {
	tenant, clientID := "organizations", DefaultClientID
	var err error
	if options.Tenant != "" {
		if tenant, err = validateTenant(options.Tenant); err != nil {
			return SignIn{}, err
		}
	}
	if options.ClientID != "" {
		if clientID, err = validateClientID(options.ClientID); err != nil {
			return SignIn{}, err
		}
	}
	device, err := m.post(m.endpoint(tenant, "devicecode"), url.Values{
		"client_id": {clientID}, "scope": {graphScope},
	}, "")
	if err != nil {
		return SignIn{}, err
	}
	deviceCode, err := requiredText(device, "device_code")
	if err != nil {
		return SignIn{}, err
	}
	userCode, err := requiredText(device, "user_code")
	if err != nil {
		return SignIn{}, err
	}
	interval, err := positiveNumber(device, "interval")
	if err != nil {
		return SignIn{}, err
	}
	lifetime, err := positiveNumber(device, "expires_in")
	if err != nil {
		return SignIn{}, err
	}
	deadline := time.Now().Add(seconds(lifetime))
	fmt.Fprintf(m.Stderr, "Open %s and enter code: %s\n", verificationURL, userCode)
	fmt.Fprintln(m.Stderr, "Sign in to the account you want m365 to use.")
	if options.OpenBrowser {
		m.OpenBrowser(verificationURL)
	}
	var result map[string]any
	for {
		remaining := time.Until(deadline)
		if remaining <= 0 {
			return SignIn{}, config.Errorf("The sign-in code expired. Run `m365 login` again.")
		}
		m.Sleep(min(seconds(interval), remaining))
		result, err = m.post(m.endpoint(tenant, "token"), url.Values{
			"client_id":   {clientID},
			"grant_type":  {"urn:ietf:params:oauth:grant-type:device_code"},
			"device_code": {deviceCode},
		}, "")
		var oauthErr *OAuthError
		if errors.As(err, &oauthErr) && oauthErr.Code == "authorization_pending" {
			continue
		}
		if errors.As(err, &oauthErr) && oauthErr.Code == "slow_down" {
			interval += 5
			continue
		}
		if err != nil {
			return SignIn{}, err
		}
		break
	}
	refreshToken, err := requiredText(result, "refresh_token")
	if err != nil {
		return SignIn{}, err
	}
	idToken, err := requiredText(result, "id_token")
	if err != nil {
		return SignIn{}, err
	}
	identity, err := jwtClaims(idToken)
	if err != nil {
		return SignIn{}, err
	}
	session := Session{ClientID: clientID, RefreshToken: refreshToken}
	session.DisplayName, _ = identity["name"].(string)
	session.Username, _ = identity["preferred_username"].(string)
	session.AccountID, _ = identity["oid"].(string)
	session.Tenant = tenant
	if actualTenant, ok := identity["tid"].(string); ok {
		session.Tenant = actualTenant
	}
	if _, err := validateTenant(session.Tenant); err != nil {
		return SignIn{}, err
	}
	if session.Name() == "" {
		return SignIn{}, config.Errorf("Microsoft returned no account name for this sign-in.")
	}
	if session, err = withGraphTokens(session, result); err != nil {
		return SignIn{}, err
	}
	return m.completeSignIn(session)
}

func seconds(value float64) time.Duration {
	return time.Duration(value * float64(time.Second))
}

// completeSignIn fetches the Teams credential for a freshly authenticated session and saves
// it. A sign-in that can reach only one of mail and Teams is still saved.
func (m *Manager) completeSignIn(session Session) (SignIn, error) {
	signIn := SignIn{DisplayName: session.DisplayName, Username: session.Name()}
	_, signIn.MailError = graphCredentials(session)
	withTeams, teamsErr := m.renewTeams(session, func(Session) error { return nil })
	signIn.TeamsError = teamsErr
	unlock, err := config.Lock(m.Dir)
	if err != nil {
		return signIn, err
	}
	defer unlock()
	sessions, err := m.readSessions()
	if err != nil {
		var invalid invalidStoreError
		if !errors.As(err, &invalid) {
			return signIn, err
		}
		sessions = nil
	}
	return signIn, m.writeSessions(withSession(sessions, withTeams))
}

// ImportOutlookCLI adopts the logins saved by outlook-cli, without a new sign-in.
func (m *Manager) ImportOutlookCLI() ([]SignIn, error) {
	source := filepath.Join(config.BaseDir(), "outlook-cli")
	raw, err := config.Read(source, sessionFile)
	if err != nil {
		return nil, err
	}
	if raw == nil {
		return nil, config.Errorf("No outlook-cli login was found in %s.", source)
	}
	type outlookSession struct {
		Version      int    `json:"version"`
		Tenant       string `json:"tenant"`
		ClientID     string `json:"client_id"`
		RefreshToken string `json:"refresh_token"`
		DisplayName  string `json:"display_name"`
		Username     string `json:"username"`
		AccountID    string `json:"account_id"`
	}
	var store struct {
		outlookSession
		Accounts []outlookSession `json:"accounts"`
	}
	if err := json.Unmarshal(raw, &store); err != nil {
		return nil, config.Errorf("The outlook-cli login in %s is invalid.", source)
	}
	saved := store.Accounts
	if store.Version == 1 {
		// A file saved before outlook-cli supported several accounts holds a single login.
		saved = []outlookSession{store.outlookSession}
	}
	if len(saved) == 0 {
		return nil, config.Errorf("No outlook-cli login was found in %s.", source)
	}
	var signIns []SignIn
	for _, each := range saved {
		session := Session{
			Tenant:       each.Tenant,
			ClientID:     each.ClientID,
			RefreshToken: each.RefreshToken,
			DisplayName:  each.DisplayName,
			Username:     each.Username,
			AccountID:    each.AccountID,
		}
		_, tenantErr := validateTenant(session.Tenant)
		_, clientErr := validateClientID(session.ClientID)
		if tenantErr != nil || clientErr != nil || session.RefreshToken == "" || session.Name() == "" {
			return signIns, config.Errorf("The outlook-cli login in %s is invalid.", source)
		}
		session, err := m.renewGraph(session)
		if err != nil {
			return signIns, fmt.Errorf("%s: %w", each.Username, err)
		}
		signIn, err := m.completeSignIn(session)
		if err != nil {
			return signIns, err
		}
		signIns = append(signIns, signIn)
	}
	return signIns, nil
}

// update runs `change` on the selected session under the store lock and saves the result.
// The session that `change` returns is saved even when it also returns an error, so a
// rotated refresh token is never lost.
func (m *Manager) update(
	account string, change func(session Session, save func(Session) error) (Session, error),
) (Session, error) {
	unlock, err := config.Lock(m.Dir)
	if err != nil {
		return Session{}, err
	}
	defer unlock()
	sessions, err := m.readSessions()
	if err != nil {
		return Session{}, err
	}
	session, err := selectSession(sessions, account)
	if err != nil {
		return Session{}, err
	}
	save := func(updated Session) error {
		sessions = withSession(sessions, updated)
		return m.writeSessions(sessions)
	}
	updated, changeErr := change(session, save)
	if updated != session {
		if err := save(updated); err != nil {
			return updated, err
		}
	}
	return updated, changeErr
}

// Graph returns Microsoft Graph credentials for an account, renewing them when needed.
func (m *Manager) Graph(account string, forceRefresh bool) (GraphCredentials, error) {
	session, err := m.update(account, func(session Session, _ func(Session) error) (Session, error) {
		fresh := time.Until(unixTime(session.GraphExpiresAt)) >= minLifetime
		if session.GraphToken != "" && fresh && !forceRefresh {
			return session, nil
		}
		return m.renewGraph(session)
	})
	if err != nil {
		return GraphCredentials{}, err
	}
	return graphCredentials(session)
}

// Teams returns Teams messaging credentials for an account, renewing them when needed.
func (m *Manager) Teams(account string, forceRefresh bool) (TeamsCredentials, error) {
	session, err := m.update(account, func(session Session, save func(Session) error) (Session, error) {
		if session.SkypeToken != "" && !forceRefresh {
			credentials, err := teamsCredentials(session)
			if err != nil {
				return session, err
			}
			if time.Until(credentials.ExpiresAt) >= minLifetime {
				return session, nil
			}
		}
		return m.renewTeams(session, save)
	})
	if err != nil {
		return TeamsCredentials{}, err
	}
	return teamsCredentials(session)
}

// Resolve returns the signed-in account that `account` selects.
func (m *Manager) Resolve(account string) (Account, error) {
	sessions, err := m.readSessions()
	if err != nil {
		return Account{}, err
	}
	session, err := selectSession(sessions, account)
	if err != nil {
		return Account{}, err
	}
	return describe(session), nil
}

// RenewedSession renews an account's sign-in and returns it with its secrets, for handing
// the sign-in to the push Worker.
func (m *Manager) RenewedSession(account string) (Session, error) {
	return m.update(account, func(session Session, _ func(Session) error) (Session, error) {
		return m.renewGraph(session)
	})
}

func describe(session Session) Account {
	return Account{Name: session.Name(), DisplayName: session.DisplayName, Tenant: session.Tenant}
}

func (m *Manager) Accounts() ([]Account, error) {
	sessions, err := m.readSessions()
	if err != nil {
		return nil, err
	}
	accounts := make([]Account, len(sessions))
	for i, session := range sessions {
		accounts[i] = describe(session)
	}
	return accounts, nil
}

// Logout removes one saved login and returns its account name, or "" when nothing was
// signed in.
func (m *Manager) Logout(account string) (string, error) {
	unlock, err := config.Lock(m.Dir)
	if err != nil {
		return "", err
	}
	defer unlock()
	sessions, err := m.readSessions()
	var invalid invalidStoreError
	if errors.As(err, &invalid) || (err == nil && len(sessions) == 0) {
		return "", config.Remove(m.Dir, sessionFile)
	}
	if err != nil {
		return "", err
	}
	session, err := selectSession(sessions, account)
	if err != nil {
		return "", err
	}
	var remaining []Session
	for _, other := range sessions {
		if other != session {
			remaining = append(remaining, other)
		}
	}
	return session.Name(), m.writeSessions(remaining)
}
