package watch

import (
	"slices"
	"strings"
	"testing"
	"time"
)

func TestEventIDAndSignatureMatchThePushWorker(t *testing.T) {
	if got := EventID("ada@work.example", "mail", "message-1"); got != "evt_7cc311ecfbb1401b4d4e93fb360815ce" {
		t.Fatalf("event ID: %s", got)
	}
	got := Signature("0123456789abcdef0123456789abcdef", []byte(`{"a":1}`), 1700000000)
	want := "t=1700000000,v1=f05f2539e3ae1c49aec5f8cfdad75ef6b06480b133973ffbb7ec9e18827af177"
	if got != want {
		t.Fatalf("signature: %s", got)
	}
}

func TestEventsKeepTheirFieldOrderAndDoNotEscapeHTML(t *testing.T) {
	data, err := encodeJSON(Object{{"preview", "a <b> & c"}, {"id", "m"}, {"nested", Object{{"z", 1}, {"a", nil}}}})
	if err != nil {
		t.Fatal(err)
	}
	event := Event{ID: "evt_1", Kind: "mail", Account: "ada@work.example", Created: "2026-12-04T10:00:00.000Z", Data: data}
	body, err := event.Body()
	if err != nil {
		t.Fatal(err)
	}
	want := `{"id":"evt_1","kind":"mail","account":"ada@work.example","created":"2026-12-04T10:00:00.000Z",` +
		`"data":{"preview":"a <b> & c","id":"m","nested":{"z":1,"a":null}}}`
	if string(body) != want {
		t.Fatalf("got  %s\nwant %s", body, want)
	}
	if Timestamp(time.Date(2026, 12, 4, 10, 0, 0, 0, time.FixedZone("", 3600))) != "2026-12-04T09:00:00.000Z" {
		t.Fatal("timestamps must be in UTC with milliseconds")
	}
}

func TestMailDataStartsWithAPreviewOfThePlainBody(t *testing.T) {
	message := map[string]any{
		"id":           "message-1",
		"subject":      "Hello",
		"from":         map[string]any{"emailAddress": map[string]any{"name": "Grace", "address": "grace@example.com"}},
		"toRecipients": []any{map[string]any{"emailAddress": map[string]any{"address": "ada@work.example"}}},
		"body":         map[string]any{"contentType": "html", "content": "<p>Hi &amp; welcome</p><p>Second</p>"},
	}
	data := MailData(message, []map[string]any{{"name": "a.pdf", "contentType": "application/pdf", "size": 10.0, "isInline": false}})
	encoded, _ := encodeJSON(data)
	want := `{"preview":"Hi & welcome Second","id":"message-1","conversation_id":null,"subject":"Hello",` +
		`"from":"Grace <grace@example.com>","to":"ada@work.example","cc":"","bcc":"","reply_to":"","sent":null,` +
		`"received":null,"is_read":null,"is_draft":null,"importance":null,"web_link":null,` +
		`"attachments":[{"name":"a.pdf","content_type":"application/pdf","size":10,"inline":false}],` +
		`"body_type":"text","body":"Hi & welcome\nSecond"}`
	if string(encoded) != want {
		t.Fatalf("got  %s\nwant %s", encoded, want)
	}
	if got := SendersOf(KindMail, data); !slices.Equal(got, []string{"grace@example.com"}) {
		t.Fatalf("senders: %v", got)
	}
	if got := skippedDetail(KindMail, data); got != "Grace <grace@example.com>: Hello" {
		t.Fatalf("detail: %s", got)
	}
	withoutBody, _ := encodeJSON(MailData(map[string]any{"id": "m"}, nil))
	if !strings.HasPrefix(string(withoutBody), `{"preview":null,`) || !strings.HasSuffix(string(withoutBody), `"attachments":[],"body_type":null,"body":null}`) {
		t.Fatalf("got %s", withoutBody)
	}
}

func TestTeamsFilter(t *testing.T) {
	const account = "8:orgid:ada"
	from := func(id string) string { return "https://teams.example/v1/users/ME/contacts/" + id }
	direct := map[string]any{"id": "19:ada_grace@unq.gbl.spaces"}
	channel := map[string]any{"id": "19:deploys@thread.tacv2", "threadProperties": map[string]any{"topic": "Deploys"}}
	person := map[string]any{"id": "7", "from": from("8:orgid:grace"), "messagetype": "RichText/Html"}
	bot := map[string]any{"id": "8", "from": from("28:bot"), "messagetype": "Text"}

	cases := []struct {
		name         string
		conversation map[string]any
		message      map[string]any
		inThread     bool
		want         string
	}{
		{"a person in a direct chat", direct, person, false, ""},
		{"a bot in a direct chat", direct, bot, false, "sent by an app or bot"},
		{"a person in a channel", channel, person, false, "does not mention the account or a group and is not in a thread it wrote in"},
		{"a reply in the account's thread", channel, person, true, ""},
		{"a mention of the account", channel, with(person, "properties", map[string]any{"mentions": `[{"mri":"8:orgid:ADA","mentionType":"person"}]`}), false, ""},
		{"a mention of a tag", channel, with(person, "properties", map[string]any{"mentions": []any{map[string]any{"mri": "x", "mentionType": "tag"}}}), false, ""},
		{"a mention of someone else", channel, with(person, "properties", map[string]any{"mentions": `[{"mri":"8:orgid:other","mentionType":"person"}]`}), false, "does not mention the account or a group and is not in a thread it wrote in"},
	}
	for _, each := range cases {
		if got := TeamsSkipReason(each.conversation, each.message, account, each.inThread); got != each.want {
			t.Errorf("%s: got %q, want %q", each.name, got, each.want)
		}
	}

	if !IsNewMessageForAccount(direct, person, account) {
		t.Error("a message someone wrote is new")
	}
	if IsNewMessageForAccount(direct, with(person, "from", from(account)), account) {
		t.Error("the account's own message is not new")
	}
	if !IsNewMessageForAccount(map[string]any{"id": selfChatID}, with(person, "from", from(account)), account) {
		t.Error("a note to self is new")
	}
	if IsNewMessageForAccount(direct, with(person, "messagetype", "ThreadActivity/AddMember"), account) {
		t.Error("membership changes are not new messages")
	}
	if IsNewMessageForAccount(direct, with(person, "properties", map[string]any{"deletetime": "1"}), account) {
		t.Error("deleted messages are not new")
	}
	if !IsWatchedConversation(channel) || IsWatchedConversation(map[string]any{"id": "48:calllogs"}) {
		t.Error("only chats, channels, and notes to self are watched")
	}

	if got := ThreadOf(with(person, "rootMessageId", "5")); got != "5" {
		t.Errorf("thread: %s", got)
	}
	if got := ThreadOf(with(person, "conversationLink", "https://teams.example/19:x;messageid=4")); got != "4" {
		t.Errorf("thread: %s", got)
	}
	if got := ThreadOf(person); got != "7" {
		t.Errorf("thread: %s", got)
	}

	data := TeamsData(channel, with(person, "imdisplayname", "Grace"))
	if got := SendersOf(KindTeams, data); !slices.Equal(got, []string{"Grace", "8:orgid:grace"}) {
		t.Errorf("senders: %v", got)
	}
	if got := skippedDetail(KindTeams, data); got != "Grace in Deploys" {
		t.Errorf("detail: %s", got)
	}
}

func with(message map[string]any, key string, value any) map[string]any {
	copied := map[string]any{}
	for k, v := range message {
		copied[k] = v
	}
	copied[key] = value
	return copied
}

func TestSkipRules(t *testing.T) {
	if rule, ok := NormalizeSkipRule("  Alerts@Example.NET "); !ok || rule != "alerts@example.net" {
		t.Fatalf("rule: %q", rule)
	}
	for _, invalid := range []string{"   ", "a\nb", strings.Repeat("x", 321)} {
		if _, ok := NormalizeSkipRule(invalid); ok {
			t.Fatalf("%q is not a rule", invalid)
		}
	}
	if _, err := ValidateSkipRule(KindMail, "a b"); err == nil {
		t.Fatal("a mail rule cannot have spaces")
	}
	if _, err := ValidateSkipRule(KindTeams, "Build Bot"); err != nil {
		t.Fatalf("a Teams rule can have spaces: %v", err)
	}

	cases := []struct {
		rule, sender string
		want         bool
	}{
		{"alerts@example.net", "Alerts@Example.net", true},
		{"alerts@example.net", "alerts@example.net.example", false},
		{"alerts@example.net", "other@example.net", false},
		{"alerts@example.net", "alerts@mail.example.net", false},
		{"alerts@example.net", "", false},
		{"example.net", "privacy@example.net", true},
		{"@example.net", "alerts@mail.example.net", true},
		{"example.net", "someone@notexample.net", false},
		{"@example.net", "example.net@example.com", false},
		{"no-reply@*", "no-reply@example.org", true},
		{"no-reply@*", "noreply@example.org", false},
		{"*@*.example.com", "no-reply@sns.example.com", true},
		{"*@*.example.com", "no-reply@example.com", false},
		{"a.b@example.com", "axb@example.com", false},
		{"a.*@example.com", "axb@example.com", false},
		{"workflows*", "Workflows", true},
		{"*", "anyone@example.com", true},
	}
	for _, each := range cases {
		if got := SkipRuleMatches(each.rule, each.sender); got != each.want {
			t.Errorf("%q against %q: got %v", each.rule, each.sender, got)
		}
	}

	if AddressOf("Alerts <alerts@example.net>") != "alerts@example.net" || AddressOf("alerts@example.net") != "alerts@example.net" || AddressOf(nil) != "" {
		t.Fatal("addresses are read out of mailboxes")
	}
	rules := []SkipRule{{Account: "ada", Kind: KindMail, Rule: "example.net"}, {Account: "ada", Kind: KindTeams, Rule: "workflows"}}
	if MatchingSkipRule(rules, "ada", KindMail, []string{"x@example.net"}) != "example.net" ||
		MatchingSkipRule(rules, "grace", KindMail, []string{"x@example.net"}) != "" ||
		MatchingSkipRule(rules, "ada", KindTeams, []string{"x@example.net"}) != "" {
		t.Fatal("rules apply only to their own account and kind")
	}
}
