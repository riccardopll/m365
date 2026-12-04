package cli

import (
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/riccardopll/m365/internal/config"
)

func TestLoginGivesMailAndTeamsFromOneSignIn(t *testing.T) {
	s := newSession(t)
	s.fake.pendingPolls = 2
	code, stdout, stderr := s.run("login", "--no-browser")
	if code != 0 {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	expect(t, stdout, "ok: true\naccount: Ada Work\nusername: Ada@work.example\nmail: true\nteams: true\n")
	expect(t, stderr, "Open https://microsoft.com/devicelogin and enter code: ABCD1234\n"+
		"Sign in to the account you want m365 to use.\n")

	expect(t, s.ok("doctor"), `ok: true
account: Ada Work
username: Ada@work.example
mail:
  ok: true
  token_expires_in_minutes: 60
  permissions[2]: Mail.ReadWrite,Mail.Send
  inbox_message_count: 12
  inbox_unread_count: 3
teams:
  ok: true
  token_expires_in_minutes: 60
  message_host: "`+s.fake.server.URL+`"
  conversation_count: 0
`)
	if s.fake.renewals != 2 {
		t.Fatalf("expected one sign-in and one Teams exchange, got %d token requests", s.fake.renewals)
	}
}

func TestSavedLoginsArePrivate(t *testing.T) {
	s := newSession(t)
	s.login(work)
	directory, err := os.Stat(config.Dir())
	if err != nil || directory.Mode().Perm() != 0o700 {
		t.Fatalf("config directory: %v %v", directory.Mode().Perm(), err)
	}
	file, err := os.Stat(filepath.Join(config.Dir(), "session.json"))
	if err != nil || file.Mode().Perm() != 0o600 {
		t.Fatalf("session file: %v %v", file.Mode().Perm(), err)
	}
}

func TestSeveralAccountsAreSelectedWithAccountFlag(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.login(university)
	s.fake.addMail("message-1", nil)

	expect(t, s.ok("accounts"), `[2]{account,name,tenant}:
  ada@university.example,Ada Student,bbbbbbbb-0000-0000-0000-000000000002
  Ada@work.example,Ada Work,aaaaaaaa-0000-0000-0000-000000000001
`)

	code, _, stderr := s.run("mail", "messages")
	if code != 1 {
		t.Fatalf("expected exit 1, got %d", code)
	}
	expect(t, stderr, "ok: false\nerror: \"More than one account is signed in. Pass `--account` with one of: "+
		"ada@university.example, Ada@work.example\"\n")

	s.ok("mail", "messages", "--account", "university")
	s.ok("--account", "WORK", "teams", "chats")
	listing := s.fake.graphRequests("GET", "/messages")
	if len(listing) != 1 || !strings.HasPrefix(listing[0].Token, "graph:oid-university:") {
		t.Fatalf("the mail request used the wrong account: %+v", listing)
	}

	code, _, stderr = s.run("mail", "messages", "--account", "ada")
	if code != 1 || !strings.Contains(stderr, `More than one signed-in account matches \"ada\"`) {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	code, _, stderr = s.run("doctor", "--account", "nobody")
	if code != 1 || !strings.Contains(stderr, `No signed-in account matches \"nobody\"`) {
		t.Fatalf("exit %d: %s", code, stderr)
	}

	expect(t, s.ok("logout", "--account", "work"), "ok: true\nlogin_removed: true\naccount: Ada@work.example\n")
	expect(t, s.ok("accounts"), "[1]{account,name,tenant}:\n"+
		"  ada@university.example,Ada Student,bbbbbbbb-0000-0000-0000-000000000002\n")
	s.ok("logout")
	expect(t, s.ok("logout"), "ok: true\nlogin_removed: false\naccount: null\n")
	code, _, stderr = s.run("mail", "folders")
	if code != 1 || !strings.Contains(stderr, "No saved login was found. Run `m365 login` to sign in.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
}

func TestLoginIsSavedEvenWhenOneServiceIsUnavailable(t *testing.T) {
	s := newSession(t)
	s.fake.withoutMail = true
	s.fake.teamsAuthzFails = true
	code, stdout, _ := s.run("login", "--no-browser")
	if code != 0 {
		t.Fatalf("exit %d", code)
	}
	expectContains(t, stdout, "mail: false\nteams: false\n")
	expectContains(t, stdout, "mail_error: \"This sign-in was not granted Outlook mail access (missing Mail.ReadWrite, Mail.Send).")
	expectContains(t, stdout, "teams_error: \"Microsoft authentication failed (HTTP 401, request_failed).\"")

	s.fake.teamsAuthzFails = false
	code, stdout, _ = s.run("doctor")
	if code != 1 {
		t.Fatalf("doctor should fail when mail is unavailable, got exit %d", code)
	}
	expectContains(t, stdout, "ok: false\n")
	expectContains(t, stdout, "teams:\n  ok: true\n")
	s.ok("teams", "chats")
}

func TestCredentialsRenewAndKeepTheRotatedRefreshToken(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.fake.addMail("message-1", nil)
	before := s.fake.renewals
	s.ok("mail", "messages")
	s.ok("teams", "chats")
	if s.fake.renewals != before {
		t.Fatal("valid credentials were renewed")
	}

	// Graph rejects the saved token, so the CLI renews it once and repeats the request.
	s.fake.rejectedTokens["graph:oid-work:1"] = true
	s.ok("mail", "messages")
	if s.fake.renewals != before+1 {
		t.Fatalf("expected one renewal, got %d", s.fake.renewals-before)
	}
	raw, _ := os.ReadFile(filepath.Join(config.Dir(), "session.json"))
	var saved struct {
		Accounts []struct {
			RefreshToken string `json:"refresh_token"`
		} `json:"accounts"`
	}
	if json.Unmarshal(raw, &saved) != nil || saved.Accounts[0].RefreshToken != "refresh:oid-work:3" {
		t.Fatalf("the rotated refresh token was not saved: %+v", saved)
	}

	s.ok("doctor", "--refresh")
	if s.fake.renewals != before+3 {
		t.Fatalf("doctor --refresh should renew both credentials, got %d", s.fake.renewals-before-1)
	}

	s.fake.revoked[work.OID] = true
	code, stdout, stderr := s.run("doctor", "--refresh")
	if code != 1 {
		t.Fatalf("exit %d", code)
	}
	expectContains(t, stdout, "Microsoft authentication failed (HTTP 400, invalid_grant, AADSTS50173). Run `m365 login` to sign in again.")
	if strings.Contains(stdout+stderr, "must never be shown") || strings.Contains(stdout+stderr, "refresh:") {
		t.Fatalf("the server's response leaked: %s %s", stdout, stderr)
	}
}

func TestMailReading(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.fake.addMail("message-1", object{"hasAttachments": true})
	s.fake.attachments["message-1"] = []object{
		{"name": "report.pdf", "contentType": "application/pdf", "size": 1234, "isInline": false},
	}

	expect(t, s.ok("mail", "folders"), `[3]{path,total,unread,id}:
  Archive,40,0,folder-archive
  Inbox,12,3,folder-inbox
  Inbox/Clients,5,1,folder-clients
`)

	expect(t, s.ok("mail", "messages", "--unread", "--limit", "5"), `folder: inbox
message_count: 1
has_more: true
messages[1]{id,received,from,to,subject,is_read,has_attachments,preview}:
  message-1,"2026-12-04T10:00:05Z",Grace Hopper <grace@example.com>,ada@work.example,Subject message-1,false,true,Preview of message-1
`)
	listing := s.fake.graphRequests("GET", "/me/mailFolders/inbox/messages")[0]
	if listing.Query.Get("$top") != "5" || listing.Query.Get("$orderby") != "receivedDateTime desc" ||
		listing.Query.Get("$filter") != "receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false" {
		t.Fatalf("unexpected query: %v", listing.Query)
	}
	if listing.Prefer != `IdType="ImmutableId"` {
		t.Fatalf("unexpected Prefer header: %s", listing.Prefer)
	}

	s.ok("mail", "messages", "--folder", "Inbox/Clients")
	if len(s.fake.graphRequests("GET", "/me/mailFolders/folder-clients/messages")) != 1 {
		t.Fatal("the folder path was not resolved to its ID")
	}
	code, _, stderr := s.run("mail", "messages", "--folder", "Missing")
	if code != 1 || !strings.Contains(stderr, `No mail folder was named exactly \"Missing\"`) {
		t.Fatalf("exit %d: %s", code, stderr)
	}

	expectContains(t, s.ok("mail", "search", `from:grace "budget"`, "--folder", "archive"),
		"query: \"from:grace \\\"budget\\\"\"\nfolder: archive\nmessage_count: 1\n")
	search := s.fake.graphRequests("GET", "/me/mailFolders/archive/messages")[0]
	if search.Query.Get("$search") != `"from:grace \"budget\""` {
		t.Fatalf("unexpected search: %s", search.Query.Get("$search"))
	}
	expectContains(t, s.ok("mail", "search", "budget"), "folder: all\n")

	expect(t, s.ok("mail", "read", "message-1"), `id: message-1
conversation_id: conversation-message-1
subject: Subject message-1
from: Grace Hopper <grace@example.com>
to: ada@work.example
cc: ""
bcc: ""
reply_to: ""
sent: "2026-12-04T10:00:00Z"
received: "2026-12-04T10:00:05Z"
is_read: false
is_draft: false
importance: normal
web_link: "https://outlook.example/message-1"
attachments[1]{name,content_type,size,inline}:
  report.pdf,application/pdf,1234,false
body_type: text
body: Body of message-1
`)
	read := s.fake.graphRequests("GET", "/me/messages/message-1")[0]
	if read.Prefer != `IdType="ImmutableId", outlook.body-content-type="text"` {
		t.Fatalf("unexpected Prefer header: %s", read.Prefer)
	}
	if len(s.fake.graphRequests("PATCH", "")) != 0 {
		t.Fatal("reading a message changed it")
	}

	expectContains(t, s.ok("mail", "read", "message-1", "--html", "--mark-read"), "is_read: true\n")
	marked := s.fake.graphRequests("PATCH", "/me/messages/message-1")
	if len(marked) != 1 || marked[0].Body["isRead"] != true {
		t.Fatalf("--mark-read did not mark the message: %+v", marked)
	}

	code, _, stderr = s.run("mail", "read", "missing")
	if code != 1 || !strings.Contains(stderr, "Microsoft Graph returned HTTP 404 (ErrorItemNotFound): The item was not found.") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
}

func TestMailSending(t *testing.T) {
	s := newSession(t)
	s.login(work)

	expect(t, s.ok("mail", "send", "--to", "bob@example.com, eve@example.com", "--cc", "carol@example.com",
		"-s", "Hello", "-m", "Body text"),
		"sent: true\nverified: true\nmessage_id: draft-1\nsent_time: \"2026-12-04T12:00:00Z\"\n")
	draft := s.fake.graphRequests("POST", "/me/messages")[0].Body
	encoded, _ := json.Marshal(draft)
	want := `{"bccRecipients":[],"body":{"content":"Body text","contentType":"Text"},` +
		`"ccRecipients":[{"emailAddress":{"address":"carol@example.com"}}],"id":"draft-1","isDraft":false,` +
		`"sentDateTime":"2026-12-04T12:00:00Z","subject":"Hello","toRecipients":[{"emailAddress":` +
		`{"address":"bob@example.com"}},{"emailAddress":{"address":"eve@example.com"}}]}`
	expect(t, string(encoded), want)
	if len(s.fake.graphRequests("POST", "/send")) != 1 {
		t.Fatal("the draft was not sent exactly once")
	}

	s.stdin = "<p>From standard input</p>\n"
	expect(t, s.ok("mail", "send", "--to", "bob@example.com", "-s", "Draft", "--body-file", "-", "--html", "--draft"),
		"sent: false\nsaved_as_draft: true\nmessage_id: draft-2\n")
	if len(s.fake.graphRequests("POST", "/send")) != 1 {
		t.Fatal("--draft sent the message")
	}
	if body := s.fake.messages["draft-2"]["body"].(object); body["contentType"] != "HTML" {
		t.Fatalf("unexpected body: %v", body)
	}

	s.fake.addMail("message-1", nil)
	expect(t, s.ok("mail", "reply", "message-1", "--all", "-m", "Thanks <all>\nSee you & bye"),
		"sent: true\nverified: true\nmessage_id: draft-3\nsent_time: \"2026-12-04T12:00:00Z\"\n")
	if len(s.fake.graphRequests("POST", "/me/messages/message-1/createReplyAll")) != 1 {
		t.Fatal("the reply was not created as a reply to all")
	}
	reply := s.fake.graphRequests("PATCH", "/me/messages/draft-3")[0].Body["body"].(object)
	expect(t, reply["content"].(string), `<html><body class="quoted"><div>Thanks &lt;all&gt;<br>See you &amp; bye</div><br><hr>original</body></html>`)

	for _, invalid := range [][]string{
		{"mail", "send", "--to", "not-an-address", "-s", "x", "-m", "y"},
		{"mail", "send", "--to", "bob@example.com", "-s", "x"},
		{"mail", "send", "--to", "bob@example.com", "-s", "x", "-m", "y", "--body-file", "z"},
		{"mail", "send", "--to", "bob@example.com", "-s", " ", "-m", "y"},
		{"mail", "send", "-s", "x", "-m", "y"},
		{"mail", "messages", "--limit", "201"},
		{"mail", "read"},
		{"mail", "delete"},
		{"mail", "delete", "message-1", "message-2"},
		{"mail"},
		{"mail", "nonsense"},
	} {
		if code, _, stderr := s.run(invalid...); code != 2 {
			t.Fatalf("m365 %s: expected a usage error, got exit %d: %s", strings.Join(invalid, " "), code, stderr)
		}
	}
	if len(s.fake.graphRequests("POST", "/send")) != 2 {
		t.Fatal("an invalid command sent mail")
	}
}

func chatMessage(id, sender, content string) object {
	return object{
		"id": id, "imdisplayname": sender, "from": "https://teams.example/contacts/8:orgid:" + sender,
		"originalarrivaltime": "2026-12-04T10:00:0" + id[len(id)-1:] + ".000Z", "messagetype": "RichText/Html",
		"content": content, "properties": object{"importance": "high", "subject": ""},
	}
}

func TestTeams(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.fake.conversations = []object{
		{"id": "19:project", "threadProperties": object{"topic": "Project", "productThreadType": "Chat"},
			"properties": object{"consumptionhorizon": "1001;1;1"}, "lastMessage": object{"id": "1003"}},
		{"id": "19:read", "threadProperties": object{"topic": "Read already", "threadType": "chat"},
			"properties": object{"consumptionhorizon": "5000;1;1"}, "lastMessage": object{"id": "5000"}},
		{"id": "19:direct", "threadProperties": object{"productThreadType": "OneToOneChat"},
			"properties": object{}, "lastMessage": object{"id": "7000"}},
		{"id": "48:notes", "threadProperties": object{"productThreadType": "StreamOfNotes"},
			"properties": object{"consumptionhorizon": "1;1;1"}, "lastMessage": object{"id": "8000"}},
	}
	s.fake.chatMessages["19:project"] = []object{
		chatMessage("1003", "Grace", "<p>third</p>"),
		chatMessage("1002", "Grace", "<p>second</p>"),
		chatMessage("1001", "Ada", "<p>first</p>"),
	}

	expect(t, s.ok("teams", "chats"), `[3]{name,id,type}:
  Ada Work (You),"48:notes",self
  Project,"19:project",Chat
  Read already,"19:read",chat
`)

	expect(t, s.ok("teams", "messages", "Project", "--limit", "3"), `chat:
  name: Project
  id: "19:project"
  type: Chat
message_count: 3
possibly_truncated: true
messages[3]{id,sender,sender_id,timestamp,type,reply_to,importance,subject,content}:
  "1001",Ada,"https://teams.example/contacts/8:orgid:Ada","2026-12-04T10:00:01.000Z",RichText/Html,null,high,"",<p>first</p>
  "1002",Grace,"https://teams.example/contacts/8:orgid:Grace","2026-12-04T10:00:02.000Z",RichText/Html,null,high,"",<p>second</p>
  "1003",Grace,"https://teams.example/contacts/8:orgid:Grace","2026-12-04T10:00:03.000Z",RichText/Html,null,high,"",<p>third</p>
`)

	unread := s.ok("teams", "unread")
	expectContains(t, unread, "unread_chat_count: 1\nunread_message_count: 2\nunknown_chat_count: 1\n")
	expectContains(t, unread, "name: Project")
	if strings.Contains(unread, "<p>first</p>") || !strings.Contains(unread, "<p>second</p>") {
		t.Fatalf("unread should hold only the messages after the read horizon:\n%s", unread)
	}

	sent := s.ok("teams", "send", "chat", "me", "-m", "note <to> self & co")
	expectContains(t, sent, "sent: true\nverified: true\nmessage_id: \"9000\"\n")
	expectContains(t, sent, "target:\n  name: Ada Work (You)\n  id: \"48:notes\"\n  type: self\n")
	posted := s.fake.chatMessages["48:notes"][0]
	if posted["content"] != "<p>note &lt;to&gt; self &amp; co</p>" || posted["imdisplayname"] != "Ada Work" {
		t.Fatalf("unexpected message: %v", posted)
	}

	code, _, stderr := s.run("teams", "messages", "Nope")
	if code != 1 || !strings.Contains(stderr, `No Teams group chat was named exactly \"Nope\"`) {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	if code, _, _ := s.run("teams", "send", "chat", "me", "-m", ""); code != 2 {
		t.Fatalf("an empty message should be a usage error, got exit %d", code)
	}
}

func TestMailDeleting(t *testing.T) {
	s := newSession(t)
	s.login(work)
	s.fake.addMail("message-1", object{"parentFolderId": "folder-inbox"})

	expect(t, s.ok("mail", "delete", "message-1"),
		"deleted: true\npermanent: false\nmessage_id: message-1\nsubject: Subject message-1\n")
	moves := s.fake.graphRequests("POST", "/me/messages/message-1/move")
	if len(moves) != 1 || moves[0].Body["destinationId"] != "deleteditems" {
		t.Fatalf("the message was not moved to Deleted Items exactly once: %+v", moves)
	}
	if len(s.fake.graphRequests("DELETE", "")) != 0 {
		t.Fatal("deleting without --permanent removed the message")
	}
	expectContains(t, s.ok("mail", "read", "message-1"), "subject: Subject message-1\n")

	code, _, stderr := s.run("mail", "delete", "message-1")
	if code != 1 || !strings.Contains(stderr, "already in Deleted Items") {
		t.Fatalf("exit %d: %s", code, stderr)
	}
	if len(s.fake.graphRequests("POST", "/move")) != 1 {
		t.Fatal("a message already in Deleted Items was moved again")
	}

	expect(t, s.ok("mail", "delete", "message-1", "--permanent"),
		"deleted: true\npermanent: true\nmessage_id: message-1\nsubject: Subject message-1\n")
	if len(s.fake.graphRequests("DELETE", "/me/messages/message-1")) != 1 {
		t.Fatal("--permanent did not remove the message exactly once")
	}

	for _, gone := range [][]string{
		{"mail", "read", "message-1"},
		{"mail", "delete", "message-1"},
		{"mail", "delete", "message-1", "--permanent"},
	} {
		code, _, stderr := s.run(gone...)
		if code != 1 || !strings.Contains(stderr, "Microsoft Graph returned HTTP 404 (ErrorItemNotFound)") {
			t.Fatalf("m365 %s: exit %d: %s", strings.Join(gone, " "), code, stderr)
		}
	}
	if len(s.fake.graphRequests("POST", "/move"))+len(s.fake.graphRequests("DELETE", "")) != 2 {
		t.Fatal("a missing message was deleted")
	}
}
