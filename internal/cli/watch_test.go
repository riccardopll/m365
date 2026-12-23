package cli

import (
	"context"
	"encoding/json"
	"io"
	"net/http"
	"net/http/httptest"
	"strconv"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/riccardopll/m365/internal/watch"
)

const watchSecret = "0123456789abcdef0123456789abcdef"

type delivery struct {
	Body      string
	Signature string
	Event     object
}

type webhook struct {
	t        *testing.T
	server   *httptest.Server
	mu       sync.Mutex
	status   int
	received []delivery
}

func newWebhook(t *testing.T) *webhook {
	hook := &webhook{t: t, status: http.StatusOK}
	hook.server = httptest.NewServer(http.HandlerFunc(func(writer http.ResponseWriter, incoming *http.Request) {
		raw, _ := io.ReadAll(incoming.Body)
		var event object
		if err := json.Unmarshal(raw, &event); err != nil {
			t.Errorf("the webhook received invalid JSON: %s", raw)
		}
		if incoming.Header.Get("Content-Type") != "application/json" {
			t.Errorf("unexpected content type %q", incoming.Header.Get("Content-Type"))
		}
		hook.mu.Lock()
		defer hook.mu.Unlock()
		hook.received = append(hook.received, delivery{string(raw), incoming.Header.Get("X-M365-Signature"), event})
		if hook.status != http.StatusOK {
			writer.WriteHeader(hook.status)
			_, _ = writer.Write([]byte("  not   now \n"))
		}
	}))
	t.Cleanup(hook.server.Close)
	return hook
}

func (h *webhook) take() []delivery {
	h.t.Helper()
	h.mu.Lock()
	defer h.mu.Unlock()
	taken := h.received
	h.received = nil
	for _, each := range taken {
		timestamp, mac, found := strings.Cut(strings.TrimPrefix(each.Signature, "t="), ",v1=")
		seconds, err := strconv.ParseInt(timestamp, 10, 64)
		if !found || err != nil || watch.Signature(watchSecret, []byte(each.Body), seconds) != each.Signature || mac == "" {
			h.t.Fatalf("bad signature %q for %s", each.Signature, each.Body)
		}
	}
	return taken
}

func data(t *testing.T, received delivery) object {
	t.Helper()
	found, ok := received.Event["data"].(map[string]any)
	if !ok {
		t.Fatalf("no data in %s", received.Body)
	}
	return found
}

func watching(t *testing.T, kinds string) (*session, *webhook) {
	s := newSession(t)
	s.login(work)
	hook := newWebhook(t)
	s.ok("watch", "route", "set", "--kind", kinds, "--url", hook.server.URL, "--secret-file", writeFile(t, watchSecret+"\n"))
	return s, hook
}

func soon() string { return time.Now().UTC().Add(time.Minute).Format("2006-01-02T15:04:05Z") }

const quietCycle = "delivered: 0\nskipped: 0\nretrying: 0\ndropped: 0\npending_deliveries: 0\nerrors: []\n"

func TestWatchForwardsNewMailAndTeamsMessages(t *testing.T) {
	s := newSession(t)
	s.login(work)
	hook := newWebhook(t)
	s.fake.addMail("old", nil)
	direct := object{"id": "19:ada_grace@unq.gbl.spaces", "lastMessage": object{"id": "100"}}
	channel := object{"id": "19:deploys@thread.tacv2", "threadProperties": object{"topic": "Deploys"},
		"lastMessage": object{"id": "100"}}
	s.fake.conversations = []object{direct, channel, {"id": "48:calllogs", "lastMessage": object{"id": "999"}}}

	expect(t, s.ok("watch", "route", "set", "--kind", "mail,teams", "--folder", "Inbox/Clients",
		"--url", hook.server.URL, "--secret-file", writeFile(t, watchSecret)), `ok: true
routes[2]{account,kind,url,watching}:
  ada@work.example,mail,"`+hook.server.URL+`",new mail in Inbox/Clients
  ada@work.example,teams,"`+hook.server.URL+`","direct chats, mentions of the account or of a group, and threads it wrote in"
`)
	expect(t, s.ok("watch", "--once"), quietCycle)
	if received := hook.take(); len(received) != 0 {
		t.Fatalf("items from before the first check were sent: %+v", received)
	}

	s.fake.addMail("noisy", object{"receivedDateTime": soon(),
		"from": object{"emailAddress": object{"name": "Alerts", "address": "alerts@noisy.example"}}})
	s.fake.addMail("wanted", object{"receivedDateTime": soon(), "hasAttachments": true, "body": object{
		"contentType": "html",
		"content": `<p>See <a href="https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fdocs.example%2Fa` +
			`&amp;data=1">the doc</a> &amp; reply</p>`,
	}})
	s.fake.attachments["wanted"] = []object{{"name": "a.pdf", "contentType": "application/pdf", "size": 10, "isInline": false}}

	grace := "https://teams.example/v1/users/ME/contacts/8:orgid:grace"
	ada := "https://teams.example/v1/users/ME/contacts/8:orgid:oid-work"
	s.fake.chatMessages["19:ada_grace@unq.gbl.spaces"] = []object{
		{"id": "101", "from": grace, "imdisplayname": "Grace Hopper", "messagetype": "RichText/Html",
			"content": "<p>Lunch?</p>", "originalarrivaltime": "2026-12-04T12:00:00.000Z"},
		{"id": "100", "from": grace, "imdisplayname": "Grace Hopper", "messagetype": "Text", "content": "Old"},
	}
	direct["lastMessage"] = object{"id": "101"}
	s.fake.chatMessages["19:deploys@thread.tacv2"] = []object{
		{"id": "201", "from": ada, "messagetype": "Text", "content": "Deploying"},
		{"id": "202", "from": grace, "rootMessageId": "201", "imdisplayname": "Grace Hopper", "messagetype": "Text", "content": "Done?"},
		{"id": "203", "from": grace, "imdisplayname": "Grace Hopper", "messagetype": "Text", "content": "Unrelated"},
		{"id": "204", "from": "https://teams.example/v1/users/ME/contacts/28:bot", "imdisplayname": "Build Bot",
			"messagetype": "Text", "content": "Build passed"},
		{"id": "205", "from": grace, "imdisplayname": "Grace Hopper", "messagetype": "Text", "content": "Everyone, look",
			"properties": object{"mentions": `[{"mri":"19:deploys@thread.tacv2","mentionType":"channel"}]`}},
	}
	channel["lastMessage"] = object{"id": "205"}

	expect(t, s.ok("watch", "skip", "add", "--kind", "mail", "Alerts@Noisy.example"),
		"[1]{account,kind,rule,added}:\n  ada@work.example,mail,alerts@noisy.example,true\n")
	expect(t, s.ok("watch", "skip", "check", "--kind", "mail", "Alerts <alerts@noisy.example>", "grace@example.com"),
		"[2]{account,kind,sender,skipped,rule}:\n  ada@work.example,mail,Alerts <alerts@noisy.example>,true,alerts@noisy.example\n"+
			"  ada@work.example,mail,grace@example.com,false,null\n")

	expect(t, s.ok("watch", "--once"),
		"delivered: 4\nskipped: 3\nretrying: 0\ndropped: 0\npending_deliveries: 0\nerrors: []\n")
	received := hook.take()
	if len(received) != 4 {
		t.Fatalf("expected four deliveries, got %d", len(received))
	}

	mail := received[0]
	prefix := `{"id":"` + watch.EventID("ada@work.example", "mail", "wanted") +
		`","kind":"mail","account":"ada@work.example","created":"`
	if !strings.HasPrefix(mail.Body, prefix) || !strings.Contains(mail.Body, `","data":{"preview":"See the doc & reply","id":"wanted",`) {
		t.Fatalf("unexpected mail event: %s", mail.Body)
	}
	mailData := data(t, mail)
	if mailData["body"] != "See the doc<https://docs.example/a> & reply" || mailData["from"] != "Grace Hopper <grace@example.com>" ||
		mailData["body_type"] != "text" || len(mailData["attachments"].([]any)) != 1 {
		t.Fatalf("unexpected mail data: %v", mailData)
	}

	var teamsIDs []string
	for _, each := range received[1:] {
		if each.Event["kind"] != "teams" {
			t.Fatalf("unexpected event: %s", each.Body)
		}
		teamsIDs = append(teamsIDs, data(t, each)["id"].(string))
	}
	if strings.Join(teamsIDs, ",") != "101,202,205" {
		t.Fatalf("unexpected Teams messages: %v", teamsIDs)
	}
	lunch := data(t, received[1])
	if chat := lunch["chat"].(map[string]any); chat["name"] != "Grace Hopper" || chat["id"] != "19:ada_grace@unq.gbl.spaces" ||
		lunch["sender_id"] != grace || lunch["content"] != "<p>Lunch?</p>" {
		t.Fatalf("unexpected Teams data: %v", lunch)
	}
	if received[1].Event["id"] != watch.EventID("ada@work.example", "teams", "19:ada_grace@unq.gbl.spaces/101") {
		t.Fatalf("unexpected Teams event ID: %s", received[1].Body)
	}

	expect(t, s.ok("watch", "--once"), quietCycle)
	if again := hook.take(); len(again) != 0 {
		t.Fatalf("items were sent twice: %+v", again)
	}

	status := s.ok("watch", "status")
	for _, part := range []string{
		"running: false\n",
		"skip_rules[1]{account,kind,rule}:\n  ada@work.example,mail,alerts@noisy.example\n",
		"pending_deliveries: 0\n",
		"ada@work.example,mail,alerts@noisy.example,\"Alerts <alerts@noisy.example>: Subject noisy\"",
		"ada@work.example,teams,null,\"Build Bot in Deploys: sent by an app or bot\"",
	} {
		expectContains(t, status, part)
	}
	if strings.Contains(status, watchSecret) {
		t.Fatal("the route secret was printed")
	}

	expect(t, s.ok("watch", "route", "remove", "--kind", "teams"), "[1]{account,kind,removed}:\n  ada@work.example,teams,true\n")
	expect(t, s.ok("watch", "skip", "remove", "--kind", "mail", "alerts@noisy.example"),
		"[1]{account,kind,rule,removed}:\n  ada@work.example,mail,alerts@noisy.example,true\n")
	expect(t, s.ok("watch", "skip", "list"), "[]\n")
}

func TestWatchRetriesAFailedDelivery(t *testing.T) {
	s, hook := watching(t, "mail")
	s.ok("watch", "--once")
	hook.status = http.StatusServiceUnavailable
	s.fake.addMail("m1", object{"receivedDateTime": soon()})
	expect(t, s.ok("watch", "--once"), "delivered: 0\nskipped: 0\nretrying: 1\ndropped: 0\npending_deliveries: 1\nerrors: []\n")
	if received := hook.take(); len(received) != 1 {
		t.Fatalf("expected one attempt, got %d", len(received))
	}
	expectContains(t, s.ok("watch", "status"), "retrying,\"the webhook returned HTTP 503: not now\",")

	hook.status = http.StatusOK
	expect(t, s.ok("watch", "--once"), "delivered: 0\nskipped: 0\nretrying: 0\ndropped: 0\npending_deliveries: 1\nerrors: []\n")
	watcher, err := s.app.watcher()
	if err != nil {
		t.Fatal(err)
	}
	watcher.Now = func() time.Time { return time.Now().Add(2 * time.Minute) }
	summary, err := watcher.Cycle(context.Background())
	if err != nil || summary.Delivered != 1 || summary.Pending != 0 {
		t.Fatalf("the retry was not delivered: %+v %v", summary, err)
	}
	if received := hook.take(); len(received) != 1 || data(t, received[0])["id"] != "m1" {
		t.Fatalf("unexpected retry: %+v", received)
	}
}

func TestWatchSendsMailReceivedInTheSameSecondOnce(t *testing.T) {
	s, hook := watching(t, "mail")
	s.ok("watch", "--once")
	first, later := soon(), time.Now().UTC().Add(time.Hour).Format("2006-01-02T15:04:05Z")
	for _, arrival := range []struct{ id, received string }{{"m1", first}, {"m2", first}, {"m3", later}} {
		s.fake.addMail(arrival.id, object{"receivedDateTime": arrival.received})
		s.ok("watch", "--once")
		if received := hook.take(); len(received) != 1 || data(t, received[0])["id"] != arrival.id {
			t.Fatalf("expected only %s: %+v", arrival.id, received)
		}
	}
	state, err := watch.LoadState(s.app.Auth.Dir)
	if err != nil {
		t.Fatal(err)
	}
	if seen := state.Accounts["ada@work.example"].Mail.Seen; len(seen) != 1 || seen["m3"] == 0 {
		t.Fatalf("mail from before the cursor is still remembered: %v", seen)
	}
}

func TestWatchTriesAnUnreachableWebhookOncePerCheck(t *testing.T) {
	s, dead := watching(t, "mail")
	live := newWebhook(t)
	s.ok("watch", "route", "set", "--kind", "teams", "--unfiltered", "--url", live.server.URL, "--secret-file", writeFile(t, watchSecret))
	chat := object{"id": "19:ada_grace@unq.gbl.spaces", "lastMessage": object{"id": "100"}}
	s.fake.conversations = []object{chat}
	s.ok("watch", "--once")
	dead.server.Close()
	s.fake.addMail("m1", object{"receivedDateTime": soon()})
	s.fake.addMail("m2", object{"receivedDateTime": soon()})
	s.fake.chatMessages["19:ada_grace@unq.gbl.spaces"] = []object{chatMessage("101", "Grace", "hi")}
	chat["lastMessage"] = object{"id": "101"}
	expect(t, s.ok("watch", "--once"), "delivered: 1\nskipped: 0\nretrying: 1\ndropped: 0\npending_deliveries: 2\nerrors: []\n")
	expect(t, s.ok("watch", "--once"), "delivered: 0\nskipped: 0\nretrying: 1\ndropped: 0\npending_deliveries: 2\nerrors: []\n")
	if received := live.take(); len(received) != 1 {
		t.Fatalf("the reachable webhook was held up: %+v", received)
	}
}

func TestWatchAlertsWhenTheSignInIsRefusedAndRestored(t *testing.T) {
	s, hook := watching(t, "mail,teams")
	s.ok("watch", "--once")
	listings := s.fake.graphRequests("GET", "/messages")
	s.fake.rejectedTokens[listings[len(listings)-1].Token] = true
	s.fake.revoked[work.OID] = true
	s.fake.addMail("meanwhile", object{"receivedDateTime": soon()})

	code, stdout, _ := s.run("watch", "--once")
	if code != 1 || !strings.Contains(stdout, "delivered: 1\n") || !strings.Contains(stdout, "Run `m365 login` to sign in again.") {
		t.Fatalf("exit %d: %s", code, stdout)
	}
	received := hook.take()
	if len(received) != 1 || received[0].Event["kind"] != "alert" {
		t.Fatalf("expected one alert for the shared webhook, got %+v", received)
	}
	alert := data(t, received[0])
	if !strings.Contains(received[0].Body, `"data":{"preview":"m365 watch can no longer sign in to ada@work.example`) ||
		alert["alert"] != "sign_in_failed" || alert["fix"].([]any)[0] != "m365 login" ||
		len(alert["affected"].([]any)) != 2 || !strings.Contains(alert["error"].(string), "invalid_grant") {
		t.Fatalf("unexpected alert: %s", received[0].Body)
	}

	if code, _, _ := s.run("watch", "--once"); code != 1 {
		t.Fatalf("a refused sign-in should fail the check, got exit %d", code)
	}
	if again := hook.take(); len(again) != 0 {
		t.Fatalf("the alert was repeated: %+v", again)
	}
	expectContains(t, s.ok("watch", "status"), "Run `m365 login` to sign in again.")

	delete(s.fake.revoked, work.OID)
	s.login(work)
	expect(t, s.ok("watch", "--once"), "delivered: 2\nskipped: 0\nretrying: 0\ndropped: 0\npending_deliveries: 0\nerrors: []\n")
	received = hook.take()
	if len(received) != 2 || data(t, received[0])["alert"] != "sign_in_restored" || data(t, received[1])["id"] != "meanwhile" {
		t.Fatalf("expected the restored alert, then the mail that waited: %+v", received)
	}
}

func TestWatchSendsABearerKey(t *testing.T) {
	s := newSession(t)
	s.login(work)
	const key = "crsr_0123456789abcdef"
	var headers []http.Header
	server := httptest.NewServer(http.HandlerFunc(func(writer http.ResponseWriter, incoming *http.Request) {
		headers = append(headers, incoming.Header.Clone())
		if incoming.Header.Get("Authorization") != "Bearer "+key {
			writer.WriteHeader(http.StatusUnauthorized)
		}
	}))
	t.Cleanup(server.Close)
	set := []string{"watch", "route", "set", "--kind", "mail", "--url", server.URL, "--secret-file"}

	s.ok(append(set, writeFile(t, key+"\n"))...)
	if code, stdout, _ := s.run("watch", "test", "--kind", "mail"); code != 1 || !strings.Contains(stdout, "HTTP 401") {
		t.Fatalf("a signed route should be refused, got exit %d: %s", code, stdout)
	}
	s.ok(append(set, writeFile(t, key+"\n"), "--auth", "bearer")...)
	expectContains(t, s.ok("watch", "test", "--kind", "mail"), "ada@work.example,mail,true,HTTP 200,evt_")
	s.ok("watch", "--once")
	s.fake.addMail("new", object{"receivedDateTime": soon()})
	expectContains(t, s.ok("watch", "--once"), "delivered: 1\n")

	if len(headers) != 3 {
		t.Fatalf("expected 3 requests, got %d", len(headers))
	}
	if headers[0].Get("Authorization") != "" || headers[0].Get("X-M365-Signature") == "" {
		t.Fatalf("a signed route must not send its secret: %v", headers[0])
	}
	for _, header := range headers[1:] {
		if header.Get("X-M365-Signature") != "" {
			t.Fatalf("a bearer route should not be signed: %v", header)
		}
	}
	if strings.Contains(s.ok("watch", "status"), key) {
		t.Fatal("the bearer key was printed")
	}

	code, _, stderr := s.run(append(set, writeFile(t, "Authorization: Bearer "+key), "--auth", "bearer")...)
	if code != 1 || !strings.Contains(stderr, "The bearer key must be the key alone") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	if code, _, _ := s.run(append(set, writeFile(t, key), "--auth", "basic")...); code != 2 {
		t.Fatalf("an unknown --auth should be a usage error, got exit %d", code)
	}
}

func TestWatchCommandChecks(t *testing.T) {
	s := newSession(t)
	s.login(work)
	code, _, stderr := s.run("watch", "--once")
	if code != 1 || !strings.Contains(stderr, "No webhook route is set for m365 watch.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	if code, _, _ := s.run("watch", "--interval", "1s"); code != 2 {
		t.Fatalf("a too short interval should be a usage error, got exit %d", code)
	}
	code, _, stderr = s.run("watch", "route", "set", "--kind", "mail", "--url", "http://hooks.example", "--secret-file", writeFile(t, watchSecret))
	if code != 1 || !strings.Contains(stderr, "The webhook URL must start with https://.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	code, _, stderr = s.run("watch", "route", "set", "--kind", "mail", "--url", "https://hooks.example", "--secret-file", writeFile(t, "short"))
	if code != 1 || !strings.Contains(stderr, "The route secret must be at least 16 characters long.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	code, _, stderr = s.run("watch", "skip", "add", "--kind", "mail", "a b")
	if code != 1 || !strings.Contains(stderr, "without spaces") {
		t.Fatalf("exit %d: %s", code, stderr)
	}

	hook := newWebhook(t)
	s.ok("watch", "route", "set", "--kind", "mail", "--url", hook.server.URL, "--secret-file", writeFile(t, watchSecret))
	tested := s.ok("watch", "test", "--kind", "mail")
	expectContains(t, tested, "ada@work.example,mail,true,HTTP 200,evt_")
	received := hook.take()
	if len(received) != 1 || !strings.Contains(received[0].Body, `"test":true,"data":{"note":"A test event from`) {
		t.Fatalf("unexpected test event: %+v", received)
	}
	code, _, stderr = s.run("watch", "test", "--kind", "teams")
	if code != 1 || !strings.Contains(stderr, "No route is set for ada@work.example teams.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}

	watcher, err := s.app.watcher()
	if err != nil {
		t.Fatal(err)
	}
	stopped, stop := context.WithCancel(context.Background())
	stop()
	if err := watcher.Run(stopped, time.Hour); err != nil {
		t.Fatalf("a stopped watcher should end without an error: %v", err)
	}
	unlock, err := watcher.Lock()
	if err != nil {
		t.Fatal(err)
	}
	defer unlock()
	code, _, stderr = s.run("watch", "--once")
	if code != 1 || !strings.Contains(stderr, "Another `m365 watch` is already running") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	expectContains(t, s.ok("watch", "status"), "running: true\n")
}
