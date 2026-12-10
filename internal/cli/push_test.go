package cli

import (
	"encoding/json"
	"io"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/riccardopll/m365/internal/config"
)

type workerCall struct {
	Method string
	Path   string
	Body   object
}

// pushWorker fakes the Worker's admin API.
type pushWorker struct {
	server    *httptest.Server
	calls     []workerCall
	responses map[string]any
}

func newPushWorker(t *testing.T) *pushWorker {
	worker := &pushWorker{responses: map[string]any{}}
	worker.server = httptest.NewServer(http.HandlerFunc(func(writer http.ResponseWriter, incoming *http.Request) {
		if incoming.Header.Get("Authorization") != "Bearer admin-token" {
			respond(writer, 401, object{"error": "The admin token is missing or wrong."})
			return
		}
		raw, _ := io.ReadAll(incoming.Body)
		var body object
		_ = json.Unmarshal(raw, &body)
		path := incoming.URL.EscapedPath()
		worker.calls = append(worker.calls, workerCall{incoming.Method, path, body})
		response, known := worker.responses[incoming.Method+" "+path]
		if !known {
			response = object{"ok": true}
		}
		if failure, failed := response.(error); failed {
			respond(writer, 502, object{"error": failure.Error()})
			return
		}
		respond(writer, 200, response)
	}))
	t.Cleanup(worker.server.Close)
	return worker
}

func writeFile(t *testing.T, content string) string {
	t.Helper()
	path := filepath.Join(t.TempDir(), "secret")
	if err := os.WriteFile(path, []byte(content), 0o600); err != nil {
		t.Fatal(err)
	}
	return path
}

func connected(t *testing.T) (*session, *pushWorker) {
	s := newSession(t)
	worker := newPushWorker(t)
	s.login(work)
	s.ok("push", "connect", worker.server.URL+"/", "--token-file", writeFile(t, "admin-token\n"))
	worker.calls = nil
	return s, worker
}

func TestPushConnect(t *testing.T) {
	s := newSession(t)
	worker := newPushWorker(t)

	code, _, stderr := s.run("push", "status")
	if code != 1 || !strings.Contains(stderr, "No push Worker is connected. Run `m365 push connect <worker-url> --token-file <file>`.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	code, _, stderr = s.run("push", "connect", worker.server.URL, "--token-file", writeFile(t, "wrong"))
	if code != 1 || !strings.Contains(stderr, "The push Worker returned HTTP 401: The admin token is missing or wrong.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	code, _, stderr = s.run("push", "connect", "http://worker.example", "--token-file", writeFile(t, "admin-token"))
	if code != 1 || !strings.Contains(stderr, "The Worker URL must start with https://.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}

	s.stdin = "admin-token\n"
	expect(t, s.ok("push", "connect", worker.server.URL, "--token-file", "-"), "ok: true\nworker: \""+worker.server.URL+"\"\n")
	saved, err := os.Stat(filepath.Join(config.Dir(), "push.json"))
	if err != nil || saved.Mode().Perm() != 0o600 {
		t.Fatalf("the connection file is not private: %v", err)
	}
}

func TestPushRoutes(t *testing.T) {
	s, worker := connected(t)
	secret := "0123456789abcdef0123456789abcdef"
	stdout := s.ok("push", "route", "set", "--kind", "mail,teams", "--url", "https://hooks.example/work",
		"--secret-file", writeFile(t, secret+"\n"))
	expect(t, stdout, "ok: true\naccount: ada@work.example\nkinds[2]: mail,teams\nurl: \"https://hooks.example/work\"\n")
	if len(worker.calls) != 2 {
		t.Fatalf("expected one request per kind: %+v", worker.calls)
	}
	for index, kind := range []string{"mail", "teams"} {
		call := worker.calls[index]
		if call.Method != "PUT" || call.Path != "/admin/routes/ada@work.example/"+kind ||
			call.Body["url"] != "https://hooks.example/work" || call.Body["secret"] != secret {
			t.Fatalf("unexpected request: %+v", call)
		}
	}

	worker.responses["DELETE /admin/routes/ada@work.example/teams"] = object{"removed": true}
	expect(t, s.ok("push", "route", "remove", "--kind", "teams"),
		"[1]{account,kind,removed}:\n  ada@work.example,teams,true\n")

	for _, invalid := range [][]string{
		{"push", "route", "set", "--kind", "calendar", "--url", "https://x.example", "--secret-file", writeFile(t, secret)},
		{"push", "route", "set", "--url", "https://x.example", "--secret-file", writeFile(t, secret)},
		{"push", "route", "set", "--kind", "mail", "--url", "https://x.example"},
	} {
		if code, _, _ := s.run(invalid...); code != 2 {
			t.Fatalf("m365 %s: expected a usage error, got exit %d", strings.Join(invalid, " "), code)
		}
	}
	code, _, stderr := s.run("push", "route", "set", "--kind", "mail", "--url", "https://x.example", "--secret-file", writeFile(t, " \n"))
	if code != 1 || !strings.Contains(stderr, "The file for the route secret is empty.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
}

func TestPushSubscribeHandsTheSignInToTheWorker(t *testing.T) {
	s, worker := connected(t)
	worker.responses["PUT /admin/subscriptions/ada@work.example/mail"] = object{
		"account": "ada@work.example", "kind": "mail", "source": "graph change notifications",
		"watching": "new mail in Inbox/Clients", "subscription_id": "subscription-1",
		"expires": "2026-12-07T10:00:00.000Z", "last_ok": "2026-12-04T12:00:00.000Z", "error": nil, "routed": true,
	}
	worker.responses["PUT /admin/subscriptions/ada@work.example/teams"] = object{
		"account": "ada@work.example", "kind": "teams", "source": "polled every minute",
		"watching": "all chats and channels", "subscription_id": nil, "expires": nil,
		"last_ok": "2026-12-04T12:00:00.000Z", "error": nil, "routed": false,
	}
	renewalsBefore := s.fake.renewals
	stdout := s.ok("push", "subscribe", "--kind", "mail,teams", "--folder", "Inbox/Clients", "--unfiltered")
	expect(t, stdout, `ok: true
subscriptions[2]{account,kind,source,watching,routed,expires,last_ok,error,subscription_id}:
  ada@work.example,mail,graph change notifications,new mail in Inbox/Clients,true,"2026-12-07T10:00:00.000Z","2026-12-04T12:00:00.000Z",null,subscription-1
  ada@work.example,teams,polled every minute,all chats and channels,false,null,"2026-12-04T12:00:00.000Z",null,null
`)
	if s.fake.renewals != renewalsBefore+1 {
		t.Fatalf("the sign-in should be renewed once before the handover, got %d", s.fake.renewals-renewalsBefore)
	}
	if len(worker.calls) != 3 {
		t.Fatalf("unexpected requests: %+v", worker.calls)
	}
	account := worker.calls[0]
	if account.Method != "PUT" || account.Path != "/admin/accounts/ada@work.example" ||
		account.Body["refresh_token"] != "refresh:oid-work:3" || account.Body["tenant"] != work.Tenant ||
		account.Body["client_id"] != "1fec8e78-bce4-4aaf-ab1b-5451cc387264" || account.Body["display_name"] != "Ada Work" {
		t.Fatalf("unexpected sign-in handover: %+v", account)
	}
	mail := worker.calls[1]
	if mail.Body["folder_id"] != "folder-clients" || mail.Body["folder"] != "Inbox/Clients" || mail.Body["unfiltered"] != nil {
		t.Fatalf("unexpected mail subscription: %+v", mail)
	}
	if teams := worker.calls[2]; teams.Body["unfiltered"] != "true" {
		t.Fatalf("unexpected Teams subscription: %+v", teams)
	}
	if strings.Contains(stdout, "refresh:") {
		t.Fatal("the sign-in was printed")
	}

	worker.responses["PUT /admin/subscriptions/ada@work.example/mail"] =
		config.Errorf("Microsoft Graph returned HTTP 403 (Forbidden): Refused.")
	code, _, stderr := s.run("push", "subscribe", "--kind", "mail")
	if code != 1 || !strings.Contains(stderr, "The push Worker returned HTTP 502: Microsoft Graph returned HTTP 403 (Forbidden): Refused.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}

	worker.responses["DELETE /admin/subscriptions/ada@work.example/mail"] = object{"removed": true}
	expect(t, s.ok("push", "unsubscribe", "--kind", "mail"), "[1]{account,kind,removed}:\n  ada@work.example,mail,true\n")
}

func TestPushStatusRenewRetryAndTest(t *testing.T) {
	s, worker := connected(t)
	failing := object{
		"account": "ada@work.example", "kind": "mail", "source": "graph change notifications",
		"watching": "new mail in inbox", "subscription_id": "subscription-1", "expires": "2026-12-07T10:00:00.000Z",
		"last_ok": nil, "error": "Microsoft Graph returned HTTP 503", "routed": true,
	}
	worker.responses["GET /admin/status"] = object{
		"accounts":      []object{{"account": "ada@work.example", "display_name": "Ada Work"}},
		"routes":        []object{{"account": "ada@work.example", "kind": "mail", "url": "https://hooks.example/work"}},
		"subscriptions": []object{failing},
		"pending":       1,
		"deliveries": []object{{
			"at": "2026-12-04T12:00:00.000Z", "account": "ada@work.example", "kind": "mail",
			"event_id": "evt_1", "outcome": "retrying", "detail": "the webhook returned HTTP 500",
		}},
		"skipped": []object{{
			"at": "2026-12-04T12:01:00.000Z", "account": "ada@work.example", "kind": "teams",
			"event_id": "evt_2", "outcome": "skipped", "detail": "Workflows in Deploys: sent by an app or bot",
		}},
	}
	expect(t, s.ok("push", "status"), `worker: "`+worker.server.URL+`"
routes[1]{account,kind,url}:
  ada@work.example,mail,"https://hooks.example/work"
subscriptions[1]{account,kind,source,watching,routed,expires,last_ok,error,subscription_id}:
  ada@work.example,mail,graph change notifications,new mail in inbox,true,"2026-12-07T10:00:00.000Z",null,Microsoft Graph returned HTTP 503,subscription-1
pending_deliveries: 1
recent_deliveries[1]{at,account,kind,outcome,detail,event_id}:
  "2026-12-04T12:00:00.000Z",ada@work.example,mail,retrying,the webhook returned HTTP 500,evt_1
recent_skipped[1]{at,account,kind,detail,event_id}:
  "2026-12-04T12:01:00.000Z",ada@work.example,teams,"Workflows in Deploys: sent by an app or bot",evt_2
`)

	worker.responses["POST /admin/renew"] = object{"subscriptions": []object{failing}}
	code, stdout, _ := s.run("push", "renew")
	if code != 1 || !strings.Contains(stdout, "Microsoft Graph returned HTTP 503") {
		t.Fatalf("a failed renewal should exit 1, got %d: %s", code, stdout)
	}
	failing["error"] = nil
	s.ok("push", "renew")

	worker.responses["POST /admin/retry"] = object{"pending": 0}
	expect(t, s.ok("push", "retry"), "pending_deliveries: 0\n")

	worker.responses["POST /admin/test/ada@work.example/mail"] = object{
		"delivered": true, "detail": "HTTP 200", "event_id": "evt_test",
	}
	expect(t, s.ok("push", "test", "--kind", "mail"),
		"[1]{account,kind,delivered,detail,event_id}:\n  ada@work.example,mail,true,HTTP 200,evt_test\n")
	worker.responses["POST /admin/test/ada@work.example/mail"] = object{
		"delivered": false, "detail": "HTTP 500", "event_id": "evt_test",
	}
	if code, _, _ := s.run("push", "test", "--kind", "mail"); code != 1 {
		t.Fatalf("an undelivered test event should exit 1, got %d", code)
	}
}
