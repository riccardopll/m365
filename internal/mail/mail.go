// Package mail reads and sends Outlook mail through Microsoft Graph.
package mail

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"math"
	"net/http"
	"net/url"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"

	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/parallel"
	"github.com/riccardopll/m365/internal/web"
)

const (
	summaryFields = "id,receivedDateTime,from,toRecipients,subject,isRead,hasAttachments,bodyPreview"
	messageFields = "id,conversationId,subject,from,toRecipients,ccRecipients,bccRecipients,replyTo," +
		"sentDateTime,receivedDateTime,isRead,isDraft,importance,hasAttachments,webLink,body"
	folderFields = "id,displayName,childFolderCount,totalItemCount,unreadItemCount"
	maxPages     = 50

	maxConcurrentRequests = 4
)

var wellKnownFolders = map[string]string{
	"inbox":        "inbox",
	"drafts":       "drafts",
	"sent":         "sentitems",
	"sentitems":    "sentitems",
	"deleted":      "deleteditems",
	"deleteditems": "deleteditems",
	"trash":        "deleteditems",
	"junk":         "junkemail",
	"junkemail":    "junkemail",
	"spam":         "junkemail",
	"archive":      "archive",
	"outbox":       "outbox",
}

type APIError struct {
	Message string
	Status  int
}

func (e *APIError) Error() string { return e.Message }

// Folder is a mail folder with its slash-separated path from the mailbox root.
type Folder struct {
	Path   string
	Name   string
	ID     string
	Total  any
	Unread any
}

type Client struct {
	GraphURL string
	// Renew returns a fresh access token after Graph rejects the current one.
	Renew func() (string, error)
	HTTP  *http.Client
	Sleep func(time.Duration)

	tokenLock   sync.Mutex
	accessToken string
}

func NewClient(accessToken string, ipv4Only bool, renew func() (string, error)) *Client {
	return &Client{
		GraphURL:    "https://graph.microsoft.com/v1.0",
		accessToken: accessToken,
		Renew:       renew,
		HTTP:        web.Client(30*time.Second, ipv4Only),
		Sleep:       time.Sleep,
	}
}

func (c *Client) GetFolder(folderID string) (map[string]any, error) {
	return c.request(http.MethodGet, "/me/mailFolders/"+url.PathEscape(folderID),
		url.Values{"$select": {folderFields}}, nil, false)
}

// ListFolders returns every mail folder, flattened and sorted by path.
func (c *Client) ListFolders() ([]Folder, error) {
	type collection struct{ path, parent string }
	var folders []Folder
	level := []collection{{"/me/mailFolders", ""}}
	for len(level) > 0 {
		listings, err := parallel.Map(maxConcurrentRequests, level, func(current collection) ([]map[string]any, error) {
			return c.collect(current.path, url.Values{"$select": {folderFields}, "$top": {"100"}})
		})
		if err != nil {
			return nil, err
		}
		var next []collection
		for i, items := range listings {
			for _, item := range items {
				id, _ := item["id"].(string)
				name, _ := item["displayName"].(string)
				if id == "" || name == "" {
					continue
				}
				path := name
				if parent := level[i].parent; parent != "" {
					path = parent + "/" + name
				}
				folders = append(folders, Folder{
					Path: path, Name: name, ID: id,
					Total: item["totalItemCount"], Unread: item["unreadItemCount"],
				})
				if children, _ := item["childFolderCount"].(float64); children > 0 {
					next = append(next, collection{
						"/me/mailFolders/" + url.PathEscape(id) + "/childFolders", path,
					})
				}
			}
		}
		level = next
	}
	sort.Slice(folders, func(i, j int) bool {
		return strings.ToLower(folders[i].Path) < strings.ToLower(folders[j].Path)
	})
	return folders, nil
}

// FindFolder resolves a well-known name, a path, an exact folder name, or a folder ID.
func (c *Client) FindFolder(target string) (Folder, error) {
	if wellKnown, ok := wellKnownFolders[strings.ToLower(target)]; ok {
		return Folder{ID: wellKnown, Path: wellKnown}, nil
	}
	folders, err := c.ListFolders()
	if err != nil {
		return Folder{}, err
	}
	var matches []Folder
	for _, folder := range folders {
		if target == folder.Path || target == folder.Name || target == folder.ID {
			matches = append(matches, folder)
		}
	}
	switch len(matches) {
	case 1:
		return matches[0], nil
	case 0:
		return Folder{}, config.Errorf(
			"No mail folder was named exactly %q. Use `m365 mail folders` or pass a folder "+
				"path or ID.", target,
		)
	}
	paths := make([]string, len(matches))
	for i, folder := range matches {
		paths[i] = strconv.Quote(folder.Path)
	}
	return Folder{}, config.Errorf(
		"More than one mail folder is named %q. Use its path instead: %s",
		target, strings.Join(paths, ", "),
	)
}

func (c *Client) ListMessages(folderID string, limit int, unreadOnly bool) ([]map[string]any, bool, error) {
	params := url.Values{
		"$select":  {summaryFields},
		"$top":     {strconv.Itoa(limit)},
		"$orderby": {"receivedDateTime desc"},
	}
	if unreadOnly {
		// Graph rejects a filter unless the sort property leads it.
		params.Set("$filter", "receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false")
	}
	return c.messagePage("/me/mailFolders/"+url.PathEscape(folderID)+"/messages", params)
}

func (c *Client) ListReceivedSince(folderID, since string, limit int) ([]map[string]any, error) {
	messages, _, err := c.messagePage("/me/mailFolders/"+url.PathEscape(folderID)+"/messages", url.Values{
		"$select":  {"id,receivedDateTime"},
		"$filter":  {"receivedDateTime ge " + since},
		"$orderby": {"receivedDateTime asc"},
		"$top":     {strconv.Itoa(limit)},
	})
	return messages, err
}

func (c *Client) SearchMessages(query string, limit int, folderID string) ([]map[string]any, bool, error) {
	escaped := strings.ReplaceAll(strings.ReplaceAll(query, `\`, `\\`), `"`, `\"`)
	params := url.Values{
		"$search": {`"` + escaped + `"`},
		"$select": {summaryFields},
		"$top":    {strconv.Itoa(limit)},
	}
	path := "/me/messages"
	if folderID != "" {
		path = "/me/mailFolders/" + url.PathEscape(folderID) + "/messages"
	}
	return c.messagePage(path, params)
}

func (c *Client) GetMessage(messageID string, asHTML bool) (map[string]any, error) {
	return c.request(http.MethodGet, "/me/messages/"+url.PathEscape(messageID),
		url.Values{"$select": {messageFields}}, nil, !asHTML)
}

func (c *Client) ListAttachments(messageID string) ([]map[string]any, error) {
	return c.collect("/me/messages/"+url.PathEscape(messageID)+"/attachments",
		url.Values{"$select": {"id,name,contentType,size,isInline"}})
}

func (c *Client) MarkRead(messageID string) error {
	_, err := c.request(http.MethodPatch, "/me/messages/"+url.PathEscape(messageID), nil,
		map[string]any{"isRead": true}, false)
	return err
}

// GetMessageLocation returns a message's subject and the folder that holds it.
func (c *Client) GetMessageLocation(messageID string) (map[string]any, error) {
	return c.request(http.MethodGet, "/me/messages/"+url.PathEscape(messageID),
		url.Values{"$select": {"id,subject,parentFolderId"}}, nil, false)
}

// MoveToDeletedItems does what Delete does in Outlook.
func (c *Client) MoveToDeletedItems(messageID string) error {
	_, err := c.request(http.MethodPost, "/me/messages/"+url.PathEscape(messageID)+"/move", nil,
		map[string]any{"destinationId": "deleteditems"}, false)
	return err
}

type Draft struct {
	Subject string
	Body    string
	AsHTML  bool
	To      []string
	Cc      []string
	Bcc     []string
}

func (c *Client) CreateDraft(draft Draft) (string, error) {
	contentType := "Text"
	if draft.AsHTML {
		contentType = "HTML"
	}
	created, err := c.request(http.MethodPost, "/me/messages", nil, map[string]any{
		"subject":       draft.Subject,
		"body":          map[string]any{"contentType": contentType, "content": draft.Body},
		"toRecipients":  recipients(draft.To),
		"ccRecipients":  recipients(draft.Cc),
		"bccRecipients": recipients(draft.Bcc),
	}, false)
	if err != nil {
		return "", err
	}
	return draftID(created)
}

// CreateReplyDraft drafts a reply that puts text above the quoted original.
func (c *Client) CreateReplyDraft(messageID, text string, replyAll bool) (string, error) {
	action := "createReply"
	if replyAll {
		action = "createReplyAll"
	}
	draft, err := c.request(http.MethodPost,
		"/me/messages/"+url.PathEscape(messageID)+"/"+action, nil, map[string]any{}, false)
	if err != nil {
		return "", err
	}
	id, err := draftID(draft)
	if err != nil {
		return "", err
	}
	quoted, _ := draft["body"].(map[string]any)
	_, err = c.request(http.MethodPatch, "/me/messages/"+url.PathEscape(id), nil,
		map[string]any{"body": ReplyBody(text, quoted)}, false)
	return id, err
}

func (c *Client) SendDraft(draftID string) error {
	_, err := c.request(http.MethodPost, "/me/messages/"+url.PathEscape(draftID)+"/send",
		nil, nil, false)
	return err
}

// ConfirmSent waits for a sent draft to leave Drafts; its immutable ID then names the sent
// copy. It returns nil when the message did not show as sent in time.
func (c *Client) ConfirmSent(messageID string, wait time.Duration) (map[string]any, error) {
	deadline := time.Now().Add(wait)
	for {
		message, err := c.request(http.MethodGet, "/me/messages/"+url.PathEscape(messageID),
			url.Values{"$select": {"id,isDraft,sentDateTime"}}, nil, false)
		if err != nil {
			if apiErr, ok := err.(*APIError); !ok || apiErr.Status != http.StatusNotFound {
				return nil, err
			}
		} else if isDraft, ok := message["isDraft"].(bool); ok && !isDraft {
			return message, nil
		}
		if !time.Now().Before(deadline) {
			return nil, nil
		}
		c.Sleep(500 * time.Millisecond)
	}
}

func (c *Client) messagePage(path string, params url.Values) ([]map[string]any, bool, error) {
	payload, err := c.request(http.MethodGet, path, params, nil, false)
	if err != nil {
		return nil, false, err
	}
	messages, err := items(payload)
	_, hasMore := payload["@odata.nextLink"]
	return messages, hasMore, err
}

func (c *Client) collect(path string, params url.Values) ([]map[string]any, error) {
	var collected []map[string]any
	target := c.url(path, params)
	for page := 0; page < maxPages; page++ {
		payload, err := c.send(http.MethodGet, target, nil, false)
		if err != nil {
			return nil, err
		}
		pageItems, err := items(payload)
		if err != nil {
			return nil, err
		}
		collected = append(collected, pageItems...)
		next, ok := payload["@odata.nextLink"].(string)
		if !ok {
			return collected, nil
		}
		if !strings.HasPrefix(next, c.GraphURL+"/") {
			return nil, &APIError{Message: "Microsoft Graph returned an unexpected paging link."}
		}
		target = next
	}
	return nil, &APIError{Message: "Microsoft Graph returned more pages than m365 will follow."}
}

func (c *Client) request(
	method, path string, params url.Values, body map[string]any, textBody bool,
) (map[string]any, error) {
	return c.send(method, c.url(path, params), body, textBody)
}

func (c *Client) url(path string, params url.Values) string {
	if len(params) == 0 {
		return c.GraphURL + path
	}
	// Graph expects literal `$` in system query option names and %20 for spaces.
	query := strings.ReplaceAll(params.Encode(), "+", "%20")
	return c.GraphURL + path + "?" + strings.ReplaceAll(query, "%24", "$")
}

func (c *Client) send(method, target string, body map[string]any, textBody bool) (map[string]any, error) {
	var data []byte
	if body != nil {
		var err error
		if data, err = json.Marshal(body); err != nil {
			return nil, &APIError{Message: "Could not encode the request for Microsoft Graph."}
		}
	}
	// Immutable IDs survive moves between folders, including Drafts to Sent Items.
	preferences := `IdType="ImmutableId"`
	if textBody {
		preferences += `, outlook.body-content-type="text"`
	}
	token := c.currentToken()
	renewed := false
	transientRetries := 0
	for {
		request, err := http.NewRequest(method, target, bytes.NewReader(data))
		if err != nil {
			return nil, &APIError{Message: "Could not build the request for Microsoft Graph."}
		}
		request.Header.Set("Authorization", "Bearer "+token)
		request.Header.Set("Accept", "application/json")
		request.Header.Set("Prefer", preferences)
		if body != nil {
			request.Header.Set("Content-Type", "application/json; charset=utf-8")
		}
		response, err := c.HTTP.Do(request)
		if err != nil {
			return nil, &APIError{Message: fmt.Sprintf("Could not reach Microsoft Graph: %v", err)}
		}
		raw, readErr := io.ReadAll(response.Body)
		response.Body.Close()
		if readErr != nil {
			return nil, &APIError{Message: fmt.Sprintf("Could not reach Microsoft Graph: %v", readErr)}
		}
		if response.StatusCode >= 200 && response.StatusCode <= 299 {
			if len(raw) == 0 {
				return map[string]any{}, nil
			}
			var payload map[string]any
			if err := json.Unmarshal(raw, &payload); err != nil || payload == nil {
				return nil, &APIError{Message: "Microsoft Graph returned an unexpected response."}
			}
			return payload, nil
		}
		if response.StatusCode == http.StatusUnauthorized && c.Renew != nil && !renewed {
			if token, err = c.renewToken(token); err != nil {
				return nil, err
			}
			renewed = true
			continue
		}
		// Only reads are repeated: a repeated write could send a message twice.
		if method == http.MethodGet && isTransient(response.StatusCode) && transientRetries < 2 {
			transientRetries++
			c.Sleep(retryDelay(response.Header.Get("Retry-After")))
			continue
		}
		return nil, apiError(response.StatusCode, raw)
	}
}

func (c *Client) currentToken() string {
	c.tokenLock.Lock()
	defer c.tokenLock.Unlock()
	return c.accessToken
}

func (c *Client) renewToken(rejected string) (string, error) {
	c.tokenLock.Lock()
	defer c.tokenLock.Unlock()
	if c.accessToken != rejected {
		return c.accessToken, nil
	}
	token, err := c.Renew()
	if err != nil {
		return "", err
	}
	c.accessToken = token
	return token, nil
}

func isTransient(status int) bool {
	return status == http.StatusTooManyRequests ||
		status == http.StatusServiceUnavailable ||
		status == http.StatusGatewayTimeout
}

func retryDelay(retryAfter string) time.Duration {
	delay, err := strconv.ParseFloat(retryAfter, 64)
	if err != nil || math.IsNaN(delay) || math.IsInf(delay, 0) {
		return 2 * time.Second
	}
	return time.Duration(min(max(delay, 1), 10) * float64(time.Second))
}

func apiError(status int, raw []byte) *APIError {
	var payload struct {
		Error struct {
			Code    string `json:"code"`
			Message string `json:"message"`
		} `json:"error"`
	}
	_ = json.Unmarshal(raw, &payload)
	message := fmt.Sprintf("Microsoft Graph returned HTTP %d", status)
	if payload.Error.Code != "" {
		message += fmt.Sprintf(" (%s)", truncate(payload.Error.Code, 80))
	}
	if payload.Error.Message != "" {
		message += ": " + truncate(payload.Error.Message, 300)
	}
	if status == http.StatusForbidden {
		message += " Your organization may not allow this app to access mail."
	}
	return &APIError{Message: message, Status: status}
}

func truncate(text string, limit int) string {
	runes := []rune(text)
	if len(runes) <= limit {
		return text
	}
	return string(runes[:limit])
}

var bodyTagPattern = regexp.MustCompile(`(?i)<body\b[^>]*>`)

// ReplyBody puts plain text above the quoted original that Graph generated for a reply draft.
func ReplyBody(text string, quoted map[string]any) map[string]any {
	content, _ := quoted["content"].(string)
	if contentType, _ := quoted["contentType"].(string); !strings.EqualFold(contentType, "html") {
		if content != "" {
			text += "\n\n" + content
		}
		return map[string]any{"contentType": "Text", "content": text}
	}
	escaped := strings.NewReplacer("&", "&amp;", "<", "&lt;", ">", "&gt;").Replace(text)
	lines := strings.Split(strings.ReplaceAll(escaped, "\r\n", "\n"), "\n")
	fragment := "<div>" + strings.Join(lines, "<br>") + "</div><br>"
	position := 0
	if location := bodyTagPattern.FindStringIndex(content); location != nil {
		position = location[1]
	}
	return map[string]any{
		"contentType": "HTML",
		"content":     content[:position] + fragment + content[position:],
	}
}

func items(payload map[string]any) ([]map[string]any, error) {
	value, ok := payload["value"].([]any)
	if !ok {
		return nil, &APIError{Message: "Microsoft Graph returned no result list."}
	}
	var objects []map[string]any
	for _, item := range value {
		if object, ok := item.(map[string]any); ok {
			objects = append(objects, object)
		}
	}
	return objects, nil
}

func recipients(addresses []string) []map[string]any {
	list := make([]map[string]any, len(addresses))
	for i, address := range addresses {
		list[i] = map[string]any{"emailAddress": map[string]any{"address": address}}
	}
	return list
}

func draftID(draft map[string]any) (string, error) {
	id, _ := draft["id"].(string)
	if id == "" {
		return "", &APIError{Message: "Microsoft Graph created a draft but returned no ID for it."}
	}
	return id, nil
}

func Mailbox(recipient any) string {
	object, _ := recipient.(map[string]any)
	address, _ := object["emailAddress"].(map[string]any)
	name, _ := address["name"].(string)
	email, _ := address["address"].(string)
	switch {
	case name != "" && email != "" && name != email:
		return name + " <" + email + ">"
	case email != "":
		return email
	}
	return name
}

func Mailboxes(recipients any) string {
	list, _ := recipients.([]any)
	formatted := make([]string, len(list))
	for i, recipient := range list {
		formatted[i] = Mailbox(recipient)
	}
	return strings.Join(formatted, "; ")
}
