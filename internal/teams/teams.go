// Package teams reads and sends Microsoft Teams chat messages.
package teams

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/riccardopll/m365/internal/config"
)

// SelfChatID is the chat where an account keeps notes to itself.
const SelfChatID = "48:notes"

var regionPattern = regexp.MustCompile(`^[a-zA-Z0-9-]+$`)

// APIError is a failed Teams messaging call.
type APIError struct{ Message string }

func (e *APIError) Error() string { return e.Message }

// Chat names a conversation.
type Chat struct {
	Name string
	ID   string
	Type string
}

// Sent describes a message that Teams accepted and showed back.
type Sent struct {
	MessageID       string
	ClientMessageID string
	ArrivalTime     any
}

// Client calls the Teams messaging service for one account.
type Client struct {
	MessageHost string
	SkypeToken  string
	DisplayName string
	HTTP        *http.Client
	Sleep       func(time.Duration)
}

func NewClient(skypeToken, displayName, region string) (*Client, error) {
	host, err := MessageHost(region)
	if err != nil {
		return nil, err
	}
	return &Client{
		MessageHost: host,
		SkypeToken:  skypeToken,
		DisplayName: displayName,
		HTTP:        &http.Client{Timeout: 20 * time.Second},
		Sleep:       time.Sleep,
	}, nil
}

// MessageHost is the messaging service for a Teams region.
func MessageHost(region string) (string, error) {
	if !regionPattern.MatchString(region) {
		return "", config.Errorf("The Teams token has no valid messaging region. Run `m365 login`.")
	}
	return "https://" + strings.ToLower(region) + ".ng.msg.teams.microsoft.com", nil
}

func (c *Client) ListConversations() ([]map[string]any, error) {
	payload, err := c.request(http.MethodGet,
		"/v1/users/ME/conversations?view=msnp24Equivalent&pageSize=200", nil)
	if err != nil {
		return nil, err
	}
	return objects(payload, "conversations")
}

// ListChats returns the self chat and every chat that has a name.
func (c *Client) ListChats() ([]Chat, error) {
	conversations, err := c.ListConversations()
	if err != nil {
		return nil, err
	}
	chats := []Chat{c.selfChat()}
	for _, conversation := range conversations {
		thread, _ := conversation["threadProperties"].(map[string]any)
		topic, _ := thread["topic"].(string)
		if topic == "" {
			continue
		}
		id, _ := conversation["id"].(string)
		chats = append(chats, Chat{Name: topic, ID: id, Type: ThreadType(conversation)})
	}
	return chats, nil
}

// ThreadType is the kind of conversation, e.g. a group chat or a channel.
func ThreadType(conversation map[string]any) string {
	thread, _ := conversation["threadProperties"].(map[string]any)
	for _, key := range []string{"productThreadType", "threadType"} {
		if value, _ := thread[key].(string); value != "" {
			return value
		}
	}
	return ""
}

// FindChat resolves an exact chat name, a conversation ID, or `me`.
func (c *Client) FindChat(target string) (Chat, error) {
	if strings.HasPrefix(target, "19:") || strings.HasPrefix(target, "48:") {
		return Chat{ID: target, Name: target, Type: "id"}, nil
	}
	self := c.selfChat()
	if target == "me" || target == self.Name {
		return self, nil
	}
	chats, err := c.ListChats()
	if err != nil {
		return Chat{}, err
	}
	var matches []Chat
	for _, chat := range chats {
		if chat.Name == target {
			matches = append(matches, chat)
		}
	}
	switch len(matches) {
	case 1:
		return matches[0], nil
	case 0:
		return Chat{}, config.Errorf(
			"No Teams group chat was named exactly %q. Use `m365 teams chats` or pass a "+
				"Teams conversation ID.", target,
		)
	}
	ids := make([]string, len(matches))
	for i, chat := range matches {
		ids[i] = chat.ID
	}
	return Chat{}, config.Errorf(
		"More than one Teams chat is named %q. Use its ID instead: %s",
		target, strings.Join(ids, ", "),
	)
}

func (c *Client) ListMessages(chatID string, pageSize int) ([]map[string]any, error) {
	payload, err := c.request(http.MethodGet, fmt.Sprintf(
		"/v1/users/ME/conversations/%s/messages?pageSize=%d&view=msnp24Equivalent",
		url.PathEscape(chatID), pageSize,
	), nil)
	if err != nil {
		return nil, err
	}
	return objects(payload, "messages")
}

// SendMessage posts a message once and waits until Teams shows it in the chat.
func (c *Client) SendMessage(chatID, message string) (Sent, error) {
	clientMessageID := strconv.FormatInt(time.Now().UnixMilli(), 10)
	content := "<p>" + escapeText(message) + "</p>"
	_, err := c.request(http.MethodPost,
		"/v1/users/ME/conversations/"+url.PathEscape(chatID)+"/messages",
		map[string]any{
			"content":         content,
			"messagetype":     "RichText/Html",
			"contenttype":     "text",
			"amsreferences":   []string{},
			"clientmessageid": clientMessageID,
			"imdisplayname":   c.DisplayName,
			"properties":      map[string]string{"importance": "", "subject": ""},
		})
	if err != nil {
		return Sent{}, err
	}
	deadline := time.Now().Add(10 * time.Second)
	for time.Now().Before(deadline) {
		messages, err := c.ListMessages(chatID, 50)
		if err != nil {
			return Sent{}, err
		}
		for _, sent := range messages {
			id, _ := sent["id"].(string)
			echoedClientID, _ := sent["clientmessageid"].(string)
			if (id == clientMessageID || echoedClientID == clientMessageID) && sent["content"] == content {
				if id == "" {
					id = clientMessageID
				}
				return Sent{
					MessageID:       id,
					ClientMessageID: clientMessageID,
					ArrivalTime:     sent["originalarrivaltime"],
				}, nil
			}
		}
		c.Sleep(500 * time.Millisecond)
	}
	return Sent{}, &APIError{Message: "Teams accepted the send request, but the new message " +
		"could not be verified. The CLI did not retry, to avoid a duplicate."}
}

func escapeText(text string) string {
	return strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;").Replace(text)
}

func (c *Client) selfChat() Chat {
	return Chat{Name: strings.TrimSpace(c.DisplayName + " (You)"), ID: SelfChatID, Type: "self"}
}

func (c *Client) request(method, path string, body map[string]any) (map[string]any, error) {
	var data io.Reader
	if body != nil {
		encoded, err := json.Marshal(body)
		if err != nil {
			return nil, &APIError{Message: "Could not encode the request for Teams."}
		}
		data = bytes.NewReader(encoded)
	}
	request, err := http.NewRequest(method, c.MessageHost+path, data)
	if err != nil {
		return nil, &APIError{Message: "Could not build the request for Teams."}
	}
	request.Header.Set("Authentication", "skypetoken="+c.SkypeToken)
	request.Header.Set("Accept", "application/json")
	request.Header.Set("User-Agent", "Mozilla/5.0 Teams/26183")
	if body != nil {
		request.Header.Set("Content-Type", "application/json; charset=utf-8")
	}
	response, err := c.HTTP.Do(request)
	if err != nil {
		return nil, &APIError{
			Message: fmt.Sprintf("Could not reach the Teams messaging service: %v", err),
		}
	}
	defer response.Body.Close()
	raw, err := io.ReadAll(response.Body)
	if err != nil {
		return nil, &APIError{
			Message: fmt.Sprintf("Could not reach the Teams messaging service: %v", err),
		}
	}
	if response.StatusCode < 200 || response.StatusCode > 299 {
		detail := raw
		if len(detail) > 500 {
			detail = detail[:500]
		}
		return nil, &APIError{Message: fmt.Sprintf(
			"Teams API returned HTTP %d: %s", response.StatusCode, strings.ToValidUTF8(string(detail), "�"),
		)}
	}
	if len(raw) == 0 {
		return map[string]any{}, nil
	}
	var payload map[string]any
	if err := json.Unmarshal(raw, &payload); err != nil || payload == nil {
		return nil, &APIError{Message: "Teams returned an unexpected response."}
	}
	return payload, nil
}

func objects(payload map[string]any, key string) ([]map[string]any, error) {
	list, ok := payload[key].([]any)
	if !ok {
		return nil, &APIError{Message: fmt.Sprintf("Teams returned no %s array.", key)}
	}
	var found []map[string]any
	for _, item := range list {
		if object, ok := item.(map[string]any); ok {
			found = append(found, object)
		}
	}
	return found, nil
}

// ReadHorizon is the ID of the last message the account has read in a conversation, taken
// from Teams' three-part consumption horizon.
func ReadHorizon(conversation map[string]any) (int64, bool) {
	properties, _ := conversation["properties"].(map[string]any)
	horizon, ok := properties["consumptionhorizon"].(string)
	if !ok {
		return 0, false
	}
	first, _, _ := strings.Cut(horizon, ";")
	id, err := strconv.ParseInt(first, 10, 64)
	return id, err == nil
}

// NumericMessageID is a message's ID, which orders messages within a conversation.
func NumericMessageID(message map[string]any) (int64, bool) {
	switch id := message["id"].(type) {
	case string:
		parsed, err := strconv.ParseInt(id, 10, 64)
		return parsed, err == nil
	case float64:
		return int64(id), true
	}
	return 0, false
}
