package web

import (
	"context"
	"net"
	"net/http"
	"net/url"
	"time"
)

var ipv4Transport = newIPv4Transport()

func newIPv4Transport() *http.Transport {
	dialer := &net.Dialer{Timeout: 30 * time.Second, KeepAlive: 30 * time.Second}
	transport := http.DefaultTransport.(*http.Transport).Clone()
	transport.DialContext = func(ctx context.Context, _, address string) (net.Conn, error) {
		return dialer.DialContext(ctx, "tcp4", address)
	}
	return transport
}

func Client(timeout time.Duration, ipv4Only bool) *http.Client {
	transport := http.DefaultTransport
	if ipv4Only {
		transport = ipv4Transport
	}
	return &http.Client{
		Timeout:   timeout,
		Transport: transport,
		CheckRedirect: func(*http.Request, []*http.Request) error {
			return http.ErrUseLastResponse
		},
	}
}

func IsSecureOrLocal(target *url.URL) bool {
	local := target.Hostname() == "localhost" || target.Hostname() == "127.0.0.1"
	return target.Scheme == "https" || (target.Scheme == "http" && local)
}
