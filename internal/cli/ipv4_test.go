package cli

import (
	"encoding/json"
	"net"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"

	"github.com/riccardopll/m365/internal/config"
)

type ipv6Endpoint struct {
	URL      string
	requests atomic.Int32
}

func newIPv6Endpoint(t *testing.T, fake *microsoft) *ipv6Endpoint {
	t.Helper()
	listener, err := net.Listen("tcp6", "[::1]:0")
	if err != nil {
		t.Skipf("IPv6 is not available: %v", err)
	}
	endpoint := &ipv6Endpoint{}
	server := httptest.NewUnstartedServer(http.HandlerFunc(func(writer http.ResponseWriter, incoming *http.Request) {
		endpoint.requests.Add(1)
		fake.serve(writer, incoming)
	}))
	server.Listener.Close()
	server.Listener = listener
	server.Start()
	t.Cleanup(server.Close)
	endpoint.URL = server.URL
	return endpoint
}

func (e *ipv6Endpoint) expectUnused(t *testing.T) {
	t.Helper()
	if count := e.requests.Load(); count != 0 {
		t.Fatalf("%d requests were sent over IPv6", count)
	}
}

func (e *ipv6Endpoint) expectUsed(t *testing.T) {
	t.Helper()
	if e.requests.Swap(0) == 0 {
		t.Fatal("no request was sent over IPv6")
	}
}

func (s *session) expectFailure(parts ...string) func(args ...string) {
	return func(args ...string) {
		s.t.Helper()
		code, stdout, stderr := s.run(args...)
		if code != 1 {
			s.t.Fatalf("m365 %s exited %d\nstdout: %s\nstderr: %s", strings.Join(args, " "), code, stdout, stderr)
		}
		for _, part := range parts {
			expectContains(s.t, stdout+stderr, part)
		}
	}
}

func TestIPv4OnlyIsSetPerAccount(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.login(university)
	expect(t, s.ok("accounts", "set", "--account", "work", "--ipv4-only"),
		"ok: true\naccount: Ada@work.example\nipv4_only: true\n")
	expect(t, s.ok("accounts"), `[2]{account,name,tenant,ipv4_only}:
  ada@university.example,Ada Student,bbbbbbbb-0000-0000-0000-000000000002,false
  Ada@work.example,Ada Work,aaaaaaaa-0000-0000-0000-000000000001,true
`)

	s.ok("doctor", "--account", "work", "--refresh")
	expectContains(t, s.ok("accounts"), "-000000000001,true\n")

	expect(t, s.ok("accounts", "set", "--account", "work", "--ipv4-only=false"),
		"ok: true\naccount: Ada@work.example\nipv4_only: false\n")
	expectContains(t, s.ok("accounts"), "-000000000001,false\n")

	s.expectFailure("More than one account is signed in.")("accounts", "set", "--ipv4-only")
	for _, args := range [][]string{
		{"accounts", "set", "--account", "work"},
		{"accounts", "set", "--account", "work", "--ipv4-only", "false"},
		{"accounts", "set", "--account", "work", "--ipv4-only=maybe"},
	} {
		if code, _, _ := s.run(args...); code != 2 {
			t.Fatalf("m365 %s should be a usage error, got exit %d", strings.Join(args, " "), code)
		}
	}
}

func TestIPv4OnlyDefaultsToOffForSavedLogins(t *testing.T) {
	s := newSession(t)
	s.login(work)
	path := filepath.Join(config.Dir(), "session.json")
	raw, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	var saved struct {
		Version  int      `json:"version"`
		Accounts []object `json:"accounts"`
	}
	if err := json.Unmarshal(raw, &saved); err != nil {
		t.Fatal(err)
	}
	if saved.Accounts[0]["ipv4_only"] != false {
		t.Fatalf("unexpected default: %v", saved.Accounts[0]["ipv4_only"])
	}
	delete(saved.Accounts[0], "ipv4_only")
	if raw, err = json.Marshal(saved); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, raw, 0o600); err != nil {
		t.Fatal(err)
	}
	expectContains(t, s.ok("accounts"), "-000000000001,false\n")
	s.ok("doctor")
}

func TestLoginSetsAndKeepsIPv4Only(t *testing.T) {
	s := newSession(t)
	expectContains(t, s.ok("login", "--no-browser", "--ipv4-only"), "ipv4_only: true\n")
	expectContains(t, s.ok("login", "--no-browser"), "ipv4_only: true\n")

	s.fake.nextLogin = university
	expectContains(t, s.ok("login", "--no-browser"), "ipv4_only: false\n")
	expect(t, s.ok("accounts"), `[2]{account,name,tenant,ipv4_only}:
  ada@university.example,Ada Student,bbbbbbbb-0000-0000-0000-000000000002,false
  Ada@work.example,Ada Work,aaaaaaaa-0000-0000-0000-000000000001,true
`)

	s.fake.nextLogin = work
	expectContains(t, s.ok("login", "--no-browser", "--ipv4-only=false"), "ipv4_only: false\n")
	expectContains(t, s.ok("accounts"), "-000000000001,false\n")
}

func TestIPv4OnlySignInNeverUsesIPv6(t *testing.T) {
	s := newSession(t)
	ipv6 := newIPv6Endpoint(t, s.fake)
	unreachable := s.expectFailure("Could not reach Microsoft authentication.")
	ipv4Login := s.app.Auth.LoginURL

	s.app.Auth.LoginURL = ipv6.URL
	unreachable("login", "--no-browser", "--ipv4-only")
	ipv6.expectUnused(t)

	s.app.Auth.LoginURL = ipv4Login
	s.app.Auth.AuthzURL = ipv6.URL + "/authz"
	expectContains(t, s.ok("login", "--no-browser", "--ipv4-only"), "teams: false\n")
	ipv6.expectUnused(t)

	s.app.Auth.LoginURL = ipv6.URL
	unreachable("login", "--no-browser")
	unreachable("doctor", "--refresh")
	unreachable("teams", "chats")
	ipv6.expectUnused(t)

	expectContains(t, s.ok("login", "--no-browser", "--ipv4-only=false"), "teams: true\n")
	ipv6.expectUsed(t)
}

func TestIPv4OnlyMailAndTeamsNeverUseIPv6(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.login(university)
	ipv6 := newIPv6Endpoint(t, s.fake)
	s.app.GraphURL = ipv6.URL + "/v1.0"
	s.app.TeamsHost = ipv6.URL
	s.ok("accounts", "set", "--account", "work", "--ipv4-only")

	refused := s.expectFailure("dial tcp4", "no suitable address")
	refused("mail", "folders", "--account", "work")
	refused("mail", "messages", "--account", "work")
	refused("teams", "chats", "--account", "work")
	refused("doctor", "--account", "work")
	ipv6.expectUnused(t)

	s.ok("mail", "folders", "--account", "university")
	ipv6.expectUsed(t)
	s.ok("teams", "chats", "--account", "university")
	ipv6.expectUsed(t)

	s.ok("accounts", "set", "--account", "work", "--ipv4-only=false")
	s.ok("doctor", "--account", "work")
	ipv6.expectUsed(t)
}

func TestWatchAppliesIPv4OnlyAtTheNextCheck(t *testing.T) {
	s, _ := watching(t, "mail,teams")
	ipv6 := newIPv6Endpoint(t, s.fake)
	s.app.GraphURL = ipv6.URL + "/v1.0"
	s.app.TeamsHost = ipv6.URL
	watcher, err := s.app.watcher()
	if err != nil {
		t.Fatal(err)
	}
	summary, err := watcher.Cycle(t.Context())
	if err != nil || len(summary.Errors) != 0 {
		t.Fatalf("the first check failed: %v %v", summary.Errors, err)
	}
	ipv6.expectUsed(t)

	if _, err := s.app.Auth.SetIPv4Only("", true); err != nil {
		t.Fatal(err)
	}
	summary, err = watcher.Cycle(t.Context())
	if err != nil {
		t.Fatal(err)
	}
	if len(summary.Errors) != 2 {
		t.Fatalf("mail and Teams should both fail without IPv4: %v", summary.Errors)
	}
	for _, message := range summary.Errors {
		expectContains(t, message, "dial tcp4")
	}
	ipv6.expectUnused(t)

	s.app.GraphURL = s.fake.server.URL + "/v1.0"
	s.app.TeamsHost = s.fake.server.URL
	expect(t, s.ok("watch", "--once"), quietCycle)
}
