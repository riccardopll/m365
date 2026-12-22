package mail

import (
	"fmt"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync/atomic"
	"testing"
	"time"
)

func clientFor(t *testing.T, handler http.HandlerFunc) *Client {
	server := httptest.NewServer(handler)
	t.Cleanup(server.Close)
	client := NewClient("token", false, nil)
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
	attempts = 0
	if err := client.MoveToDeletedItems("message-1"); err == nil || attempts != 1 {
		t.Fatalf("a failed delete must not be repeated: attempts=%d err=%v", attempts, err)
	}
}

func TestConcurrentRequestsRenewTheTokenOnce(t *testing.T) {
	const parents = maxConcurrentRequests * 2
	var rejected atomic.Int32
	allRejected := make(chan struct{})
	client := clientFor(t, func(writer http.ResponseWriter, incoming *http.Request) {
		if incoming.URL.Path == "/me/mailFolders" {
			folders := make([]string, parents)
			for i := range folders {
				folders[i] = fmt.Sprintf(`{"id":"f%d","displayName":"F%d","childFolderCount":1}`, i, i)
			}
			_, _ = fmt.Fprintf(writer, `{"value":[%s]}`, strings.Join(folders, ","))
			return
		}
		if incoming.Header.Get("Authorization") == "Bearer token" {
			if rejected.Add(1) == maxConcurrentRequests {
				close(allRejected)
			}
			<-allRejected
			writer.WriteHeader(http.StatusUnauthorized)
			return
		}
		_, _ = writer.Write([]byte(`{"value":[{"id":"child","displayName":"Child","childFolderCount":0}]}`))
	})
	renewals := 0
	client.Renew = func() (string, error) {
		renewals++
		return "renewed", nil
	}
	folders, err := client.ListFolders()
	if err != nil || len(folders) != parents*2 || folders[0].Path != "F0" || folders[1].Path != "F0/Child" {
		t.Fatalf("got %+v %v", folders, err)
	}
	if renewals != 1 {
		t.Fatalf("expected one renewal, got %d", renewals)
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
