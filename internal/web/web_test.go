package web

import (
	"context"
	"net"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"
	"time"
)

func TestIPv4OnlyClientDialsTCP4(t *testing.T) {
	client := Client(time.Second, true)
	transport, ok := client.Transport.(*http.Transport)
	if !ok {
		t.Fatalf("unexpected transport %T", client.Transport)
	}
	for _, network := range []string{"tcp", "tcp6"} {
		connection, err := transport.DialContext(context.Background(), network, "[::1]:9")
		if err == nil {
			connection.Close()
			t.Fatalf("dialing %s reached an IPv6 address", network)
		}
		if !strings.Contains(err.Error(), "dial tcp4") || !strings.Contains(err.Error(), "no suitable address") {
			t.Fatalf("dialing %s failed for another reason: %v", network, err)
		}
	}
	if !transport.ForceAttemptHTTP2 || transport.Proxy == nil {
		t.Fatal("the IPv4 transport lost the default HTTP/2 or proxy support")
	}
}

func TestIPv4OnlyClientReachesIPv4Servers(t *testing.T) {
	server := httptest.NewServer(http.HandlerFunc(func(writer http.ResponseWriter, incoming *http.Request) {
		host, _, _ := net.SplitHostPort(incoming.RemoteAddr)
		if net.ParseIP(host).To4() == nil {
			t.Errorf("connected from %s", incoming.RemoteAddr)
		}
		http.Redirect(writer, incoming, "/elsewhere", http.StatusFound)
	}))
	defer server.Close()
	response, err := Client(5*time.Second, true).Get(server.URL)
	if err != nil {
		t.Fatal(err)
	}
	response.Body.Close()
	if response.StatusCode != http.StatusFound {
		t.Fatalf("the redirect was followed: HTTP %d", response.StatusCode)
	}
}

func TestClientsShareConnectionsOnlyWithinTheSameSetting(t *testing.T) {
	if Client(time.Second, true).Transport != Client(time.Minute, true).Transport {
		t.Fatal("IPv4-only clients should share one connection pool")
	}
	if Client(time.Second, false).Transport != http.DefaultTransport {
		t.Fatal("clients should use the default transport unless they are IPv4-only")
	}
	if Client(time.Second, true).Transport == Client(time.Second, false).Transport {
		t.Fatal("an IPv4-only client could reuse an IPv6 connection")
	}
}
