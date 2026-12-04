package mail

import (
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"
	"time"
)

func clientFor(t *testing.T, handler http.HandlerFunc) *Client {
	server := httptest.NewServer(handler)
	t.Cleanup(server.Close)
	client := NewClient("token", nil)
	client.GraphURL = server.URL
	client.Sleep = func(time.Duration) {}
	return client
}

func TestReadsAreRepeatedAfterThrottling(t *testing.T) {
	attempts := 0
	client := clientFor(t, func(writer http.ResponseWriter, _ *http.Request) {
		attempts++
		if attempts < 3 {
			writer.Header().Set("Retry-After", "1")
			writer.WriteHeader(http.StatusTooManyRequests)
			return
		}
		_, _ = writer.Write([]byte(`{"id":"inbox"}`))
	})
	folder, err := client.GetFolder("inbox")
	if err != nil || folder["id"] != "inbox" || attempts != 3 {
		t.Fatalf("attempts=%d folder=%v err=%v", attempts, folder, err)
	}
}

func TestWritesAreNeverRepeated(t *testing.T) {
	attempts := 0
	client := clientFor(t, func(writer http.ResponseWriter, _ *http.Request) {
		attempts++
		writer.WriteHeader(http.StatusServiceUnavailable)
	})
	err := client.SendDraft("draft-1")
	if err == nil || attempts != 1 {
		t.Fatalf("a failed send must not be repeated: attempts=%d err=%v", attempts, err)
	}
	if apiErr, ok := err.(*APIError); !ok || apiErr.Status != http.StatusServiceUnavailable {
		t.Fatalf("unexpected error: %v", err)
	}
	for name, write := range map[string]func(string) error{
		"move to Deleted Items": client.MoveToDeletedItems,
		"permanent delete":      client.DeletePermanently,
	} {
		attempts = 0
		if err := write("message-1"); err == nil || attempts != 1 {
			t.Fatalf("a failed %s must not be repeated: attempts=%d err=%v", name, attempts, err)
		}
	}
}

func TestPagingStaysOnGraph(t *testing.T) {
	client := clientFor(t, func(writer http.ResponseWriter, _ *http.Request) {
		_, _ = writer.Write([]byte(`{"value":[],"@odata.nextLink":"https://elsewhere.example/steal"}`))
	})
	_, err := client.ListAttachments("message-1")
	if err == nil || !strings.Contains(err.Error(), "unexpected paging link") {
		t.Fatalf("a paging link to another host was followed: %v", err)
	}
}

func TestForbiddenExplainsTheLikelyCause(t *testing.T) {
	client := clientFor(t, func(writer http.ResponseWriter, _ *http.Request) {
		writer.WriteHeader(http.StatusForbidden)
		_, _ = writer.Write([]byte(`{"error":{"code":"ErrorAccessDenied","message":"Access is denied."}}`))
	})
	_, err := client.GetFolder("inbox")
	want := "Microsoft Graph returned HTTP 403 (ErrorAccessDenied): Access is denied. " +
		"Your organization may not allow this app to access mail."
	if err == nil || err.Error() != want {
		t.Fatalf("got %v", err)
	}
}

func TestReplyBody(t *testing.T) {
	plain := ReplyBody("Thanks", map[string]any{"contentType": "text", "content": "> original"})
	if plain["contentType"] != "Text" || plain["content"] != "Thanks\n\n> original" {
		t.Fatalf("unexpected plain reply: %v", plain)
	}
	withoutBodyTag := ReplyBody("a\r\nb", map[string]any{"contentType": "HTML", "content": "<p>original</p>"})
	if withoutBodyTag["content"] != "<div>a<br>b</div><br><p>original</p>" {
		t.Fatalf("unexpected HTML reply: %v", withoutBodyTag)
	}
}
