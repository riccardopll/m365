package teams

import (
	"errors"
	"net/http"
	"net/http/httptest"
	"testing"
)

func TestRedirectsAreNotFollowed(t *testing.T) {
	elsewhere := httptest.NewServer(http.HandlerFunc(func(_ http.ResponseWriter, incoming *http.Request) {
		t.Errorf("the redirect was followed with %q", incoming.Header.Get("Authentication"))
	}))
	t.Cleanup(elsewhere.Close)
	service := httptest.NewServer(http.RedirectHandler(elsewhere.URL, http.StatusTemporaryRedirect))
	t.Cleanup(service.Close)
	client, err := NewClient("secret-token", "Ada", "emea", false)
	if err != nil {
		t.Fatal(err)
	}
	client.MessageHost = service.URL
	_, err = client.ListConversations()
	var apiErr *APIError
	if !errors.As(err, &apiErr) || apiErr.Status != http.StatusTemporaryRedirect {
		t.Fatalf("expected the redirect to be reported, got %v", err)
	}
}
