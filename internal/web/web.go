package web

import (
	"net/http"
	"net/url"
	"time"
)

func Client(timeout time.Duration) *http.Client {
	return &http.Client{
		Timeout: timeout,
		CheckRedirect: func(*http.Request, []*http.Request) error {
			return http.ErrUseLastResponse
		},
	}
}

func IsSecureOrLocal(target *url.URL) bool {
	local := target.Hostname() == "localhost" || target.Hostname() == "127.0.0.1"
	return target.Scheme == "https" || (target.Scheme == "http" && local)
}
