package watch

import (
	"bytes"
	"crypto/hmac"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"fmt"
	"regexp"
	"strings"
	"time"

	"github.com/riccardopll/m365/internal/mail"
	"github.com/riccardopll/m365/internal/teams"
)

const (
	KindMail  = "mail"
	KindTeams = "teams"
	KindAlert = "alert"

	AlertSignInFailed   = "sign_in_failed"
	AlertSignInRestored = "sign_in_restored"

	selfChatID = teams.SelfChatID
)

type Field struct {
	Key   string
	Value any
}

type Object []Field

func (o Object) MarshalJSON() ([]byte, error) {
	var buffer bytes.Buffer
	buffer.WriteByte('{')
	for i, entry := range o {
		if i > 0 {
			buffer.WriteByte(',')
		}
		key, err := encodeJSON(entry.Key)
		if err != nil {
			return nil, err
		}
		value, err := encodeJSON(entry.Value)
		if err != nil {
			return nil, err
		}
		buffer.Write(key)
		buffer.WriteByte(':')
		buffer.Write(value)
	}
	buffer.WriteByte('}')
	return buffer.Bytes(), nil
}

func (o Object) Get(key string) any {
	for _, entry := range o {
		if entry.Key == key {
			return entry.Value
		}
	}
	return nil
}

func encodeJSON(value any) ([]byte, error) {
	var buffer bytes.Buffer
	encoder := json.NewEncoder(&buffer)
	encoder.SetEscapeHTML(false)
	if err := encoder.Encode(value); err != nil {
		return nil, err
	}
	return bytes.TrimRight(buffer.Bytes(), "\n"), nil
}

type Event struct {
	ID      string          `json:"id"`
	Kind    string          `json:"kind"`
	Account string          `json:"account"`
	Created string          `json:"created"`
	Test    bool            `json:"test,omitempty"`
	Data    json.RawMessage `json:"data"`
}

func (e Event) Body() ([]byte, error) { return encodeJSON(e) }

func EventID(account, kind, itemID string) string {
	digest := sha256.Sum256([]byte(account + "\n" + kind + "\n" + itemID))
	return "evt_" + hex.EncodeToString(digest[:])[:32]
}

func Signature(secret string, body []byte, unixSeconds int64) string {
	mac := hmac.New(sha256.New, []byte(secret))
	fmt.Fprintf(mac, "%d.", unixSeconds)
	mac.Write(body)
	return fmt.Sprintf("t=%d,v1=%s", unixSeconds, hex.EncodeToString(mac.Sum(nil)))
}

func Timestamp(at time.Time) string { return at.UTC().Format("2006-01-02T15:04:05.000Z") }

func object(value any) map[string]any {
	found, _ := value.(map[string]any)
	return found
}

func truthy(value any) bool {
	switch v := value.(type) {
	case nil:
		return false
	case string:
		return v != ""
	case bool:
		return v
	case float64:
		return v != 0
	}
	return true
}

func firstTruthy(values ...any) any {
	for _, value := range values {
		if truthy(value) {
			return value
		}
	}
	return nil
}

func MailData(message map[string]any, attachments []map[string]any) Object {
	body := object(message["body"])
	var text, preview any
	bodyType := body["contentType"]
	if content, ok := body["content"].(string); ok {
		plain := PlainText(content, body["contentType"])
		text, preview, bodyType = plain, Preview(plain), "text"
	}
	listed := make([]any, len(attachments))
	for i, attachment := range attachments {
		listed[i] = Object{
			{"name", attachment["name"]},
			{"content_type", attachment["contentType"]},
			{"size", attachment["size"]},
			{"inline", attachment["isInline"]},
		}
	}
	return Object{
		{"preview", preview},
		{"id", message["id"]},
		{"conversation_id", message["conversationId"]},
		{"subject", message["subject"]},
		{"from", mail.Mailbox(message["from"])},
		{"to", mail.Mailboxes(message["toRecipients"])},
		{"cc", mail.Mailboxes(message["ccRecipients"])},
		{"bcc", mail.Mailboxes(message["bccRecipients"])},
		{"reply_to", mail.Mailboxes(message["replyTo"])},
		{"sent", message["sentDateTime"]},
		{"received", message["receivedDateTime"]},
		{"is_read", message["isRead"]},
		{"is_draft", message["isDraft"]},
		{"importance", message["importance"]},
		{"web_link", message["webLink"]},
		{"attachments", listed},
		{"body_type", bodyType},
		{"body", text},
	}
}

func threadType(conversation map[string]any) any {
	thread := object(conversation["threadProperties"])
	return firstTruthy(thread["productThreadType"], thread["threadType"], conversation["type"])
}

func TeamsData(conversation, message map[string]any) Object {
	properties := object(message["properties"])
	thread := object(conversation["threadProperties"])
	sender := firstTruthy(message["imdisplayname"], message["fromDisplayNameInToken"])
	return Object{
		{"chat", Object{
			{"name", firstTruthy(thread["topic"], thread["spaceThreadTopic"], sender, conversation["id"])},
			{"id", conversation["id"]},
			{"type", threadType(conversation)},
		}},
		{"id", message["id"]},
		{"sender", sender},
		{"sender_id", message["from"]},
		{"timestamp", firstTruthy(message["originalarrivaltime"], message["composetime"])},
		{"type", message["messagetype"]},
		{"reply_to", message["rootMessageId"]},
		{"importance", properties["importance"]},
		{"subject", properties["subject"]},
		{"content", message["content"]},
	}
}

func conversationID(conversation map[string]any) string {
	id, _ := conversation["id"].(string)
	return id
}

func IsWatchedConversation(conversation map[string]any) bool {
	id := conversationID(conversation)
	return id == selfChatID || strings.HasPrefix(id, "19:")
}

func senderOf(message map[string]any) string {
	from, _ := message["from"].(string)
	return from[strings.LastIndex(from, "/")+1:]
}

func IsFromAccount(message map[string]any, senderID string) bool {
	return senderOf(message) == senderID
}

func IsNewMessageForAccount(conversation, message map[string]any, senderID string) bool {
	kind, _ := message["messagetype"].(string)
	if kind != "Text" && !strings.HasPrefix(kind, "RichText") {
		return false
	}
	if truthy(object(message["properties"])["deletetime"]) {
		return false
	}
	return !IsFromAccount(message, senderID) || conversationID(conversation) == selfChatID
}

func IsDirectChat(conversation map[string]any) bool {
	id := conversationID(conversation)
	return id == selfChatID || strings.HasSuffix(id, "@unq.gbl.spaces") || threadType(conversation) == "OneToOneChat"
}

func mentionsIn(message map[string]any) []map[string]any {
	listed := object(message["properties"])["mentions"]
	if text, ok := listed.(string); ok {
		if json.Unmarshal([]byte(text), &listed) != nil {
			return nil
		}
	}
	values, _ := listed.([]any)
	mentions := make([]map[string]any, len(values))
	for i, value := range values {
		mentions[i] = object(value)
	}
	return mentions
}

func MentionsAccount(message map[string]any, senderID string) bool {
	own := strings.ToLower(senderID)
	for _, mention := range mentionsIn(message) {
		if strings.ToLower(fmt.Sprint(mention["mri"])) == own {
			return true
		}
	}
	return false
}

func MentionsGroup(message map[string]any) bool {
	for _, mention := range mentionsIn(message) {
		if kind, ok := mention["mentionType"].(string); ok && strings.ToLower(kind) != "person" {
			return true
		}
	}
	return false
}

var conversationLinkMessage = regexp.MustCompile(`;messageid=(\d+)`)

func ThreadOf(message map[string]any) string {
	var linked any
	link, _ := message["conversationLink"].(string)
	if match := conversationLinkMessage.FindStringSubmatch(link); match != nil {
		linked = match[1]
	}
	root := firstTruthy(message["rootMessageId"], linked, message["id"])
	if number, ok := root.(float64); ok {
		return fmt.Sprintf("%.0f", number)
	}
	return fmt.Sprint(root)
}

func TeamsSkipReason(conversation, message map[string]any, senderID string, inAccountsThread bool) string {
	if !strings.HasPrefix(senderOf(message), "8:") {
		return "sent by an app or bot"
	}
	if IsDirectChat(conversation) || inAccountsThread {
		return ""
	}
	if MentionsAccount(message, senderID) || MentionsGroup(message) {
		return ""
	}
	return "does not mention the account or a group and is not in a thread it wrote in"
}

func SignInAlert(account, alert string, since time.Time, affected []string, failure string) Object {
	since = since.UTC()
	if affected == nil {
		affected = []string{}
	}
	if alert == AlertSignInRestored {
		return Object{
			{"preview", fmt.Sprintf("m365 watch can sign in to %s again. What arrived meanwhile is being forwarded now.", account)},
			{"alert", alert},
			{"failed_since", Timestamp(since)},
			{"affected", affected},
		}
	}
	var reported any
	if failure != "" {
		reported = failure
	}
	return Object{
		{"preview", fmt.Sprintf("m365 watch can no longer sign in to %s, so nothing new from it is being forwarded. "+
			"Its owner has to run `m365 login` for that account; m365 watch picks the new sign-in up on its own.", account)},
		{"alert", alert},
		{"failed_since", Timestamp(since)},
		{"affected", affected},
		{"error", reported},
		{"fix", []string{"m365 login"}},
	}
}

var controlCharacters = regexp.MustCompile(`[\x00-\x1f\x7f]`)

func NormalizeSkipRule(value string) (string, bool) {
	rule := strings.ToLower(strings.TrimSpace(value))
	if rule == "" || len([]rune(rule)) > 320 || controlCharacters.MatchString(rule) {
		return "", false
	}
	return rule, true
}

func SkipRuleMatches(rule, sender string) bool {
	value := strings.ToLower(strings.TrimSpace(sender))
	if value == "" {
		return false
	}
	if strings.Contains(rule, "*") {
		parts := strings.Split(rule, "*")
		for i, part := range parts {
			parts[i] = regexp.QuoteMeta(part)
		}
		return regexp.MustCompile(`(?s)^` + strings.Join(parts, ".*") + `$`).MatchString(value)
	}
	if value == rule {
		return true
	}
	if len(rule) > 1 && strings.Contains(rule[1:], "@") {
		return false
	}
	domain := strings.TrimPrefix(rule, "@")
	host := ""
	if at := strings.LastIndex(value, "@"); at >= 0 {
		host = value[at+1:]
	}
	return host == domain || strings.HasSuffix(host, "."+domain)
}

var mailboxAddress = regexp.MustCompile(`<([^<>]+)>$`)

func AddressOf(mailbox any) string {
	text, _ := mailbox.(string)
	text = strings.TrimSpace(text)
	if match := mailboxAddress.FindStringSubmatch(text); match != nil {
		return match[1]
	}
	return text
}

func SendersOf(kind string, data Object) []string {
	if kind == KindMail {
		return []string{AddressOf(data.Get("from"))}
	}
	sender, _ := data.Get("sender").(string)
	id, _ := data.Get("sender_id").(string)
	return []string{sender, id[strings.LastIndex(id, "/")+1:]}
}

func MatchingSkipRule(rules []SkipRule, account, kind string, senders []string) string {
	for _, rule := range rules {
		if rule.Account != account || rule.Kind != kind {
			continue
		}
		for _, sender := range senders {
			if SkipRuleMatches(rule.Rule, sender) {
				return rule.Rule
			}
		}
	}
	return ""
}

func skippedDetail(kind string, data Object) string {
	if kind == KindMail {
		from := data.Get("from")
		if !truthy(from) {
			from = "unknown sender"
		}
		subject := data.Get("subject")
		if subject == nil {
			subject = ""
		}
		return fmt.Sprintf("%v: %v", from, subject)
	}
	sender := data.Get("sender")
	if sender == nil {
		sender = "someone"
	}
	chat, _ := data.Get("chat").(Object)
	name := chat.Get("name")
	if name == nil {
		name = "a chat"
	}
	return fmt.Sprintf("%v in %v", sender, name)
}
