package cli

import (
	"bytes"
	"encoding/base64"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"net/http/httptest"
	"net/url"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/riccardopll/m365/internal/auth"
)

type object = map[string]any

type identity struct {
	Name     string
	Username string
	OID      string
	Tenant   string
}

var (
	work       = identity{"Ada Work", "Ada@work.example", "oid-work", "aaaaaaaa-0000-0000-0000-000000000001"}
	university = identity{"Ada Student", "ada@university.example", "oid-university", "bbbbbbbb-0000-0000-0000-000000000002"}
)

type request struct {
	Method string
	Path   string
	Query  url.Values
	Body   object
	Token  string
	Prefer string
}

// microsoft fakes the sign-in service, Microsoft Graph mail, and Teams messaging.
type microsoft struct {
	t      *testing.T
	server *httptest.Server
	mu     sync.Mutex

	nextLogin       identity
	pendingPolls    int
	renewals        int
	revoked         map[string]bool
	rejectedTokens  map[string]bool
	withoutMail     bool
	teamsAuthzFails bool

	requests      []request
	messages      map[string]object
	listed        []string
	attachments   map[string][]object
	drafts        int
	conversations []object
	chatMessages  map[string][]object
}

func newMicrosoft(t *testing.T) *microsoft {
	fake := &microsoft{
		t:              t,
		nextLogin:      work,
		revoked:        map[string]bool{},
		rejectedTokens: map[string]bool{},
		messages:       map[string]object{},
		attachments:    map[string][]object{},
		chatMessages:   map[string][]object{},
	}
	fake.server = httptest.NewServer(http.HandlerFunc(fake.serve))
	t.Cleanup(fake.server.Close)
	return fake
}

func jwt(claims object) string {
	payload, _ := json.Marshal(claims)
	return "header." + base64.RawURLEncoding.EncodeToString(payload) + ".signature"
}

func (m *microsoft) identities() []identity { return []identity{work, university} }

func (m *microsoft) identityByOID(oid string) (identity, bool) {
	for _, each := range m.identities() {
		if each.OID == oid {
			return each, true
		}
	}
	return identity{}, false
}

func (m *microsoft) tokens(who identity, scope string) object {
	m.renewals++
	resource := "teams"
	scopes := "https://api.spaces.skype.com/user_impersonation"
	if strings.Contains(scope, "graph.microsoft.com") {
		resource = "graph"
		scopes = "openid profile https://graph.microsoft.com/Mail.ReadWrite " +
			"https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/User.Read"
		if m.withoutMail {
			scopes = "openid profile https://graph.microsoft.com/User.Read"
		}
	}
	return object{
		"access_token":  fmt.Sprintf("%s:%s:%d", resource, who.OID, m.renewals),
		"refresh_token": fmt.Sprintf("refresh:%s:%d", who.OID, m.renewals),
		"expires_in":    3600,
		"scope":         scopes,
		"id_token": jwt(object{
			"name": who.Name, "preferred_username": who.Username, "oid": who.OID, "tid": who.Tenant,
		}),
	}
}

func respond(writer http.ResponseWriter, status int, body any) {
	writer.Header().Set("Content-Type", "application/json")
	writer.WriteHeader(status)
	if body != nil {
		_ = json.NewEncoder(writer).Encode(body)
	}
}

func (m *microsoft) serve(writer http.ResponseWriter, incoming *http.Request) {
	m.mu.Lock()
	defer m.mu.Unlock()
	raw, _ := io.ReadAll(incoming.Body)
	path := incoming.URL.Path
	switch {
	case strings.HasSuffix(path, "/oauth2/v2.0/devicecode"):
		respond(writer, 200, object{
			"device_code": "device-code", "user_code": "ABCD1234", "interval": 1, "expires_in": 900,
		})
	case strings.HasSuffix(path, "/oauth2/v2.0/token"):
		form, _ := url.ParseQuery(string(raw))
		if form.Get("grant_type") != "refresh_token" {
			if m.pendingPolls > 0 {
				m.pendingPolls--
				respond(writer, 400, object{"error": "authorization_pending"})
				return
			}
			respond(writer, 200, m.tokens(m.nextLogin, "graph.microsoft.com"))
			return
		}
		parts := strings.Split(form.Get("refresh_token"), ":")
		who, known := identity{}, false
		if len(parts) == 3 {
			who, known = m.identityByOID(parts[1])
		}
		if !known || m.revoked[who.OID] {
			respond(writer, 400, object{
				"error": "invalid_grant", "error_codes": []int{50173},
				"error_description": "must never be shown: " + form.Get("refresh_token"),
			})
			return
		}
		respond(writer, 200, m.tokens(who, form.Get("scope")))
	case path == "/authz":
		who, ok := m.caller(incoming, "teams")
		if !ok || m.teamsAuthzFails {
			respond(writer, 401, nil)
			return
		}
		respond(writer, 200, object{"tokens": object{"skypeToken": jwt(object{
			"sub": "skype:" + who.OID, "exp": time.Now().Add(time.Hour).Unix(),
			"rgn": "emea", "skypeid": "orgid:" + who.OID,
		})}})
	case strings.HasPrefix(path, "/v1.0/"):
		m.serveGraph(writer, incoming, raw)
	case strings.HasPrefix(path, "/v1/users/ME/conversations"):
		m.serveTeams(writer, incoming, raw)
	default:
		respond(writer, 404, nil)
	}
}

// caller identifies who a request's token belongs to.
func (m *microsoft) caller(incoming *http.Request, resource string) (identity, bool) {
	token := strings.TrimPrefix(incoming.Header.Get("Authorization"), "Bearer ")
	if resource == "skype" {
		token = strings.TrimPrefix(incoming.Header.Get("Authentication"), "skypetoken=")
		if parts := strings.Split(token, "."); len(parts) == 3 {
			payload, _ := base64.RawURLEncoding.DecodeString(parts[1])
			var claims struct {
				Sub string `json:"sub"`
			}
			_ = json.Unmarshal(payload, &claims)
			token = claims.Sub + ":0"
		}
	}
	parts := strings.Split(token, ":")
	if len(parts) != 3 || parts[0] != resource || m.rejectedTokens[token] {
		return identity{}, false
	}
	return m.identityByOID(parts[1])
}

var itemNotFound = object{"error": object{"code": "ErrorItemNotFound", "message": "The item was not found."}}

func (m *microsoft) serveGraph(writer http.ResponseWriter, incoming *http.Request, raw []byte) {
	if _, ok := m.caller(incoming, "graph"); !ok {
		respond(writer, 401, object{"error": object{"code": "InvalidAuthenticationToken", "message": "Expired."}})
		return
	}
	var body object
	_ = json.Unmarshal(raw, &body)
	path := strings.TrimPrefix(incoming.URL.EscapedPath(), "/v1.0")
	m.requests = append(m.requests, request{
		Method: incoming.Method, Path: path, Query: incoming.URL.Query(), Body: body,
		Token:  strings.TrimPrefix(incoming.Header.Get("Authorization"), "Bearer "),
		Prefer: incoming.Header.Get("Prefer"),
	})
	segments := strings.Split(strings.Trim(path, "/"), "/")
	method := incoming.Method
	switch {
	case path == "/me/mailFolders":
		respond(writer, 200, object{"value": []object{
			{"id": "folder-inbox", "displayName": "Inbox", "childFolderCount": 1, "totalItemCount": 12, "unreadItemCount": 3},
			{"id": "folder-archive", "displayName": "Archive", "childFolderCount": 0, "totalItemCount": 40, "unreadItemCount": 0},
		}})
	case path == "/me/mailFolders/folder-inbox/childFolders":
		respond(writer, 200, object{"value": []object{
			{"id": "folder-clients", "displayName": "Clients", "childFolderCount": 0, "totalItemCount": 5, "unreadItemCount": 1},
		}})
	case len(segments) == 3 && segments[1] == "mailFolders":
		respond(writer, 200, object{"id": segments[2], "totalItemCount": 12, "unreadItemCount": 3})
	case (len(segments) == 4 && segments[3] == "messages") || path == "/me/messages" && method == http.MethodGet:
		listed := []object{}
		for _, id := range m.listed {
			listed = append(listed, m.messages[id])
		}
		respond(writer, 200, object{"value": listed, "@odata.nextLink": m.server.URL + "/v1.0/next"})
	case path == "/me/messages" && method == http.MethodPost:
		m.drafts++
		id := fmt.Sprintf("draft-%d", m.drafts)
		body["id"], body["isDraft"] = id, true
		m.messages[id] = body
		respond(writer, 201, body)
	case len(segments) == 4 && strings.HasPrefix(segments[3], "createReply"):
		m.drafts++
		id := fmt.Sprintf("draft-%d", m.drafts)
		m.messages[id] = object{"id": id, "isDraft": true, "body": object{
			"contentType": "html", "content": `<html><body class="quoted"><hr>original</body></html>`,
		}}
		respond(writer, 201, m.messages[id])
	case len(segments) == 4 && segments[3] == "send":
		m.messages[segments[2]]["isDraft"] = false
		m.messages[segments[2]]["sentDateTime"] = "2026-12-04T12:00:00Z"
		respond(writer, 202, nil)
	case len(segments) == 4 && segments[3] == "attachments":
		id, _ := url.PathUnescape(segments[2])
		respond(writer, 200, object{"value": m.attachments[id]})
	case len(segments) == 4 && segments[3] == "move":
		id, _ := url.PathUnescape(segments[2])
		message, found := m.messages[id]
		if !found {
			respond(writer, 404, itemNotFound)
			return
		}
		message["parentFolderId"] = body["destinationId"]
		respond(writer, 201, message)
	case len(segments) == 3 && segments[1] == "messages":
		id, _ := url.PathUnescape(segments[2])
		message, found := m.messages[id]
		if !found {
			respond(writer, 404, itemNotFound)
			return
		}
		if method == http.MethodDelete {
			delete(m.messages, id)
			respond(writer, 204, nil)
			return
		}
		if method == http.MethodPatch {
			for key, value := range body {
				message[key] = value
			}
		}
		respond(writer, 200, message)
	default:
		respond(writer, 400, object{"error": object{"code": "BadRequest", "message": "Unexpected " + path}})
	}
}

func (m *microsoft) serveTeams(writer http.ResponseWriter, incoming *http.Request, raw []byte) {
	if _, ok := m.caller(incoming, "skype"); !ok {
		respond(writer, 401, nil)
		return
	}
	segments := strings.Split(strings.Trim(incoming.URL.EscapedPath(), "/"), "/")
	if len(segments) == 4 {
		conversations := m.conversations
		if conversations == nil {
			conversations = []object{}
		}
		respond(writer, 200, object{"conversations": conversations})
		return
	}
	chatID, _ := url.PathUnescape(segments[4])
	if incoming.Method == http.MethodPost {
		var body object
		_ = json.Unmarshal(raw, &body)
		body["id"] = "9000"
		body["originalarrivaltime"] = "2026-12-04T12:00:00.000Z"
		m.chatMessages[chatID] = append([]object{body}, m.chatMessages[chatID]...)
		respond(writer, 201, object{"OriginalArrivalTime": 9000})
		return
	}
	messages := m.chatMessages[chatID]
	if messages == nil {
		messages = []object{}
	}
	respond(writer, 200, object{"messages": messages})
}

func (m *microsoft) addMail(id string, fields object) {
	message := object{
		"id": id, "conversationId": "conversation-" + id, "subject": "Subject " + id,
		"from":         object{"emailAddress": object{"name": "Grace Hopper", "address": "grace@example.com"}},
		"toRecipients": []object{{"emailAddress": object{"name": "ada@work.example", "address": "ada@work.example"}}},
		"ccRecipients": []object{}, "bccRecipients": []object{}, "replyTo": []object{},
		"sentDateTime": "2026-12-04T10:00:00Z", "receivedDateTime": "2026-12-04T10:00:05Z",
		"isRead": false, "isDraft": false, "importance": "normal", "hasAttachments": false,
		"webLink": "https://outlook.example/" + id, "bodyPreview": "Preview of " + id,
		"body": object{"contentType": "text", "content": "Body of " + id},
	}
	for key, value := range fields {
		message[key] = value
	}
	m.messages[id] = message
	m.listed = append(m.listed, id)
}

func (m *microsoft) graphRequests(method, pathSuffix string) []request {
	m.mu.Lock()
	defer m.mu.Unlock()
	var matching []request
	for _, each := range m.requests {
		if each.Method == method && strings.HasSuffix(each.Path, pathSuffix) {
			matching = append(matching, each)
		}
	}
	return matching
}

// session is an App wired to the fake services with its own config directory.
type session struct {
	t      *testing.T
	fake   *microsoft
	app    *App
	stdin  string
	stderr bytes.Buffer
}

func newSession(t *testing.T) *session {
	t.Setenv("XDG_CONFIG_HOME", t.TempDir())
	fake := newMicrosoft(t)
	manager := auth.NewManager()
	manager.LoginURL = fake.server.URL
	manager.AuthzURL = fake.server.URL + "/authz"
	manager.Sleep = func(time.Duration) {}
	manager.OpenBrowser = func(string) { t.Error("the browser was opened") }
	current := &session{t: t, fake: fake}
	manager.Stderr = &current.stderr
	current.app = &App{
		Auth:      manager,
		GraphURL:  fake.server.URL + "/v1.0",
		TeamsHost: fake.server.URL,
	}
	return current
}

// run executes a command line and returns its exit code, standard output, and standard error.
func (s *session) run(args ...string) (int, string, string) {
	var stdout bytes.Buffer
	s.stderr.Reset()
	s.app.account = ""
	s.app.Stdin = strings.NewReader(s.stdin)
	s.app.Stdout = &stdout
	s.app.Stderr = &s.stderr
	code := s.app.Execute(args)
	return code, stdout.String(), s.stderr.String()
}

// ok runs a command that must succeed and returns its output.
func (s *session) ok(args ...string) string {
	s.t.Helper()
	code, stdout, stderr := s.run(args...)
	if code != 0 {
		s.t.Fatalf("m365 %s exited %d\nstdout: %s\nstderr: %s", strings.Join(args, " "), code, stdout, stderr)
	}
	return stdout
}

func (s *session) login(who identity) {
	s.t.Helper()
	s.fake.nextLogin = who
	s.ok("login", "--no-browser")
}

func expect(t *testing.T, got, want string) {
	t.Helper()
	if got != want {
		t.Fatalf("got:\n%s\nwant:\n%s", got, want)
	}
}

func expectContains(t *testing.T, text, part string) {
	t.Helper()
	if !strings.Contains(text, part) {
		t.Fatalf("expected %q in:\n%s", part, text)
	}
}
