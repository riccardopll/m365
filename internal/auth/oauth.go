package auth

import (
	"encoding/base64"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"math"
	"net/http"
	"net/url"
	"regexp"
	"strings"

	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/web"
)

type OAuthError struct {
	Code     string
	Status   int
	AADCodes []int
}

func (e *OAuthError) Error() string {
	details := make([]string, len(e.AADCodes))
	for i, code := range e.AADCodes {
		details[i] = fmt.Sprintf("AADSTS%d", code)
	}
	message := fmt.Sprintf("Microsoft authentication failed (HTTP %d, %s", e.Status, e.Code)
	if len(details) > 0 {
		message += ", " + strings.Join(details, ", ")
	}
	message += ")."
	switch {
	case e.NeedsNewSignIn():
		message += " Run `m365 login` to sign in again."
	case e.Code == "authorization_declined" || e.Code == "access_denied":
		message += " Sign-in was declined or blocked by your organization's policy."
	case e.Code == "expired_token":
		message += " The sign-in code expired. Run `m365 login` again."
	default:
		if e.Status >= 500 || e.Status == http.StatusTooManyRequests {
			message += " Retry later; your saved credential has been kept."
		}
	}
	return message
}

func (e *OAuthError) NeedsNewSignIn() bool {
	switch e.Code {
	case "invalid_grant", "interaction_required", "login_required", "consent_required":
		return true
	}
	return false
}

func NeedsNewSignIn(err error) bool {
	var oauthErr *OAuthError
	return errors.As(err, &oauthErr) && oauthErr.NeedsNewSignIn()
}

var (
	oauthCodePattern = regexp.MustCompile(`^[a-z_]{1,60}$`)
	tenantPattern    = regexp.MustCompile(`^[a-zA-Z0-9][a-zA-Z0-9.-]{0,252}$`)
	clientIDPattern  = regexp.MustCompile(`^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$`)
	jwtPattern       = regexp.MustCompile(`^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$`)
	regionPattern    = regexp.MustCompile(`^[a-zA-Z0-9-]+$`)
)

// post sends a form (or, with a bearer token, an empty Teams authorization request) and
// returns the JSON object in the response. Server responses are never echoed in errors,
// because they can contain credentials.
func (m *Manager) post(
	endpoint string, form url.Values, bearer string, ipv4Only bool,
) (map[string]any, error) {
	body := ""
	if form != nil {
		body = form.Encode()
	}
	request, err := http.NewRequest(http.MethodPost, endpoint, strings.NewReader(body))
	if err != nil {
		return nil, config.Errorf("Could not reach Microsoft authentication.")
	}
	request.Header.Set("Accept", "application/json")
	if form != nil {
		request.Header.Set("Content-Type", "application/x-www-form-urlencoded")
	}
	if bearer != "" {
		request.Header.Set("Authorization", "Bearer "+bearer)
		request.Header.Set("ms-teams-authz-type", "TokenRefresh")
	}
	response, err := web.Client(requestTimeout, ipv4Only).Do(request)
	if err != nil {
		return nil, config.Errorf(
			"Could not reach Microsoft authentication. Retry; your saved credential has been kept.",
		)
	}
	defer response.Body.Close()
	raw, err := io.ReadAll(io.LimitReader(response.Body, 1_000_000))
	if err != nil {
		return nil, config.Errorf(
			"Could not reach Microsoft authentication. Retry; your saved credential has been kept.",
		)
	}
	if response.StatusCode < 200 || response.StatusCode > 299 {
		return nil, oauthError(response.StatusCode, raw)
	}
	var result map[string]any
	if err := json.Unmarshal(raw, &result); err != nil || result == nil {
		return nil, config.Errorf("Microsoft authentication returned an invalid response.")
	}
	return result, nil
}

func oauthError(status int, raw []byte) *OAuthError {
	var payload map[string]any
	_ = json.Unmarshal(raw, &payload)
	code, _ := payload["error"].(string)
	if !oauthCodePattern.MatchString(code) {
		code = "request_failed"
	}
	var aadCodes []int
	if listed, ok := payload["error_codes"].([]any); ok {
		for _, each := range listed {
			number, ok := each.(float64)
			if ok && number == math.Trunc(number) && len(aadCodes) < 5 {
				aadCodes = append(aadCodes, int(number))
			}
		}
	}
	return &OAuthError{Code: code, Status: status, AADCodes: aadCodes}
}

func validateTenant(tenant string) (string, error) {
	if !tenantPattern.MatchString(tenant) {
		return "", config.Errorf("The tenant must be a tenant ID, domain, or 'organizations'.")
	}
	return tenant, nil
}

func validateClientID(clientID string) (string, error) {
	if !clientIDPattern.MatchString(clientID) {
		return "", config.Errorf("The client ID must be an application (client) ID in GUID form.")
	}
	return clientID, nil
}

func requiredText(data map[string]any, key string) (string, error) {
	value, _ := data[key].(string)
	if value == "" {
		return "", config.Errorf("Microsoft authentication returned no usable %s.", key)
	}
	return value, nil
}

func positiveNumber(data map[string]any, key string) (float64, error) {
	value, ok := data[key].(float64)
	if !ok || math.IsNaN(value) || math.IsInf(value, 0) || value <= 0 {
		return 0, config.Errorf("Microsoft authentication returned an invalid %s.", key)
	}
	return value, nil
}

// jwtClaims decodes a token's payload. The claims are routing and display metadata, not a
// local proof of authentication, so the signature is not checked.
func jwtClaims(token string) (map[string]any, error) {
	if !jwtPattern.MatchString(token) {
		return nil, config.Errorf("Microsoft returned a token in an unsupported format.")
	}
	payload, err := base64.RawURLEncoding.DecodeString(strings.Split(token, ".")[1])
	if err != nil {
		return nil, config.Errorf("Could not decode Microsoft account metadata.")
	}
	var claims map[string]any
	if err := json.Unmarshal(payload, &claims); err != nil || claims == nil {
		return nil, config.Errorf("Microsoft account metadata is not an object.")
	}
	return claims, nil
}
