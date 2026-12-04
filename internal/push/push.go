// Package push talks to the m365 push Worker's admin API.
package push

import (
	"bytes"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"strings"
	"time"

	"github.com/riccardopll/m365/internal/config"
)

const connectionFile = "push.json"

// Connection is where the push Worker runs and the token that administers it.
type Connection struct {
	URL        string `json:"url"`
	AdminToken string `json:"admin_token"`
}

// NormalizeURL validates a Worker address. Plain HTTP is accepted only for a local Worker.
func NormalizeURL(raw string) (string, error) {
	parsed, err := url.Parse(strings.TrimRight(strings.TrimSpace(raw), "/"))
	if err != nil || parsed.Host == "" || parsed.RawQuery != "" || parsed.Fragment != "" {
		return "", config.Errorf("%q is not a Worker URL.", raw)
	}
	local := parsed.Hostname() == "localhost" || parsed.Hostname() == "127.0.0.1"
	if parsed.Scheme != "https" && !(parsed.Scheme == "http" && local) {
		return "", config.Errorf("The Worker URL must start with https://.")
	}
	return parsed.String(), nil
}

func Load(dir string) (Connection, error) {
	raw, err := config.Read(dir, connectionFile)
	if err != nil {
		return Connection{}, err
	}
	var connection Connection
	if raw == nil || json.Unmarshal(raw, &connection) != nil || connection.URL == "" {
		return Connection{}, config.Errorf(
			"No push Worker is connected. Run `m365 push connect <worker-url> --token-file <file>`.",
		)
	}
	return connection, nil
}

func Save(dir string, connection Connection) error {
	raw, err := json.Marshal(connection)
	if err != nil {
		return config.Errorf("Could not save the push Worker connection.")
	}
	return config.Write(dir, connectionFile, raw)
}

// Client calls a connected Worker.
type Client struct {
	Connection Connection
	HTTP       *http.Client
}

func NewClient(connection Connection) *Client {
	return &Client{
		Connection: connection,
		HTTP: &http.Client{
			// Creating a subscription waits for Microsoft Graph to validate the Worker.
			Timeout: 90 * time.Second,
			CheckRedirect: func(*http.Request, []*http.Request) error {
				return http.ErrUseLastResponse
			},
		},
	}
}

// Path joins escaped segments under the Worker's admin API.
func Path(segments ...string) string {
	escaped := make([]string, len(segments))
	for i, segment := range segments {
		escaped[i] = url.PathEscape(segment)
	}
	return "/admin/" + strings.Join(escaped, "/")
}

// Call sends an admin request and decodes the JSON response into `result`.
func (c *Client) Call(method, path string, body, result any) error {
	var data io.Reader
	if body != nil {
		encoded, err := json.Marshal(body)
		if err != nil {
			return config.Errorf("Could not encode the request for the push Worker.")
		}
		data = bytes.NewReader(encoded)
	}
	request, err := http.NewRequest(method, c.Connection.URL+path, data)
	if err != nil {
		return config.Errorf("Could not build the request for the push Worker.")
	}
	request.Header.Set("Authorization", "Bearer "+c.Connection.AdminToken)
	request.Header.Set("Accept", "application/json")
	if body != nil {
		request.Header.Set("Content-Type", "application/json")
	}
	response, err := c.HTTP.Do(request)
	if err != nil {
		return config.Errorf("Could not reach the push Worker at %s: %v", c.Connection.URL, describe(err))
	}
	defer response.Body.Close()
	raw, err := io.ReadAll(io.LimitReader(response.Body, 5_000_000))
	if err != nil {
		return config.Errorf("Could not read the push Worker's response: %v", describe(err))
	}
	if response.StatusCode < 200 || response.StatusCode > 299 {
		var failure struct {
			Error string `json:"error"`
		}
		_ = json.Unmarshal(raw, &failure)
		message := fmt.Sprintf("The push Worker returned HTTP %d", response.StatusCode)
		if failure.Error != "" {
			message += ": " + failure.Error
		}
		if response.StatusCode == http.StatusUnauthorized {
			message += " Run `m365 push connect` with the Worker's admin token."
		}
		return config.Errorf("%s", message)
	}
	if result == nil {
		return nil
	}
	if err := json.Unmarshal(raw, result); err != nil {
		return config.Errorf("The push Worker returned an unexpected response.")
	}
	return nil
}

// describe drops the request URL from a transport error; the cause is what matters.
func describe(err error) error {
	if urlErr, ok := err.(*url.Error); ok {
		return urlErr.Err
	}
	return err
}
