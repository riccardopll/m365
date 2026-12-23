package watch

import (
	"bytes"
	"cmp"
	"context"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"slices"
	"strings"
	"time"

	"github.com/riccardopll/m365/internal/auth"
	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/mail"
	"github.com/riccardopll/m365/internal/teams"
	"github.com/riccardopll/m365/internal/web"
)

const (
	resourceGraph = "graph"
	resourceTeams = "teams"

	mailPageSize     = 50
	teamsPageSize    = 50
	webhookTimeout   = 15 * time.Second
	refusalExcerpt   = 300
	threadsKept      = 90 * 24 * time.Hour
	logKept          = 200
	alertsPerDay     = 6
	cursorTimeFormat = "2006-01-02T15:04:05Z"
)

var deliveryRetries = []time.Duration{
	time.Minute, 5 * time.Minute, 15 * time.Minute, time.Hour, 3 * time.Hour, 6 * time.Hour, 12 * time.Hour,
}

type Watcher struct {
	Dir     string
	Account string
	Mail    func(account string) (*mail.Client, error)
	Teams   func(account string, forceRefresh bool) (*teams.Client, string, error)
	HTTP    *http.Client
	Log     io.Writer
	Now     func() time.Time
}

type Summary struct {
	Delivered int
	Skipped   int
	Retrying  int
	Dropped   int
	Pending   int
	Errors    []string
}

func New(dir string) *Watcher {
	return &Watcher{
		Dir:  dir,
		HTTP: web.Client(webhookTimeout, false),
		Log:  io.Discard,
		Now:  time.Now,
	}
}

func (w *Watcher) Lock() (func(), error) {
	return config.TryLock(w.Dir, lockFile, "Another `m365 watch` is already running with this config directory.")
}

func (w *Watcher) Routes(settings Settings) []Route {
	var selected []Route
	for _, route := range settings.Routes {
		if w.Account == "" || route.Account == w.Account {
			selected = append(selected, route)
		}
	}
	return selected
}

func (w *Watcher) Run(ctx context.Context, interval time.Duration) error {
	for {
		if _, err := w.Cycle(ctx); err != nil {
			return err
		}
		timer := time.NewTimer(interval)
		select {
		case <-ctx.Done():
			timer.Stop()
			return nil
		case <-timer.C:
		}
	}
}

type cycle struct {
	w           *Watcher
	settings    Settings
	state       *State
	summary     Summary
	unreachable map[string]bool
}

func (w *Watcher) Cycle(ctx context.Context) (Summary, error) {
	settings, err := LoadSettings(w.Dir)
	if err != nil {
		return Summary{}, err
	}
	state, err := LoadState(w.Dir)
	if err != nil {
		return Summary{}, err
	}
	run := &cycle{w: w, settings: settings, state: state, unreachable: map[string]bool{}}
	run.forgetUnrouted()
	for _, route := range w.Routes(settings) {
		if ctx.Err() != nil {
			break
		}
		run.poll(route)
	}
	if err := run.deliverDue(ctx); err != nil {
		return run.summary, err
	}
	run.prune()
	if err := run.save(); err != nil {
		return run.summary, err
	}
	run.summary.Pending = len(state.Outbox)
	return run.summary, nil
}

func (c *cycle) forgetUnrouted() {
	for name, account := range c.state.Accounts {
		routed := false
		for _, kind := range []string{KindMail, KindTeams} {
			if _, ok := c.settings.Route(name, kind); ok {
				routed = true
				continue
			}
			delete(account.Sources, kind)
			if kind == KindMail {
				account.Mail = nil
			} else {
				account.Teams = nil
			}
		}
		if !routed {
			delete(c.state.Accounts, name)
		}
	}
}

func (c *cycle) now() time.Time { return c.w.Now() }

func (c *cycle) save() error { return SaveState(c.w.Dir, c.state) }

func (c *cycle) printf(format string, args ...any) {
	fmt.Fprintf(c.w.Log, "%s "+format+"\n", append([]any{Timestamp(c.now())}, args...)...)
}

func (c *cycle) poll(route Route) {
	account := c.state.account(route.Account)
	source := account.source(route.Kind)
	resource, err := resourceTeams, error(nil)
	if route.Kind == KindMail {
		resource = resourceGraph
		err = c.pollMail(route, account)
	} else {
		err = c.pollTeams(route, account)
	}
	if err == nil {
		if source.LastError != "" {
			c.printf("working again %s %s", route.Account, route.Kind)
		}
		source.LastOK = c.now().UnixMilli()
		source.LastError = ""
		return
	}
	if auth.NeedsNewSignIn(err) {
		c.signInFailed(route.Account, resource, err.Error())
	}
	message := err.Error()
	if message != source.LastError {
		c.printf("error %s %s: %s", route.Account, route.Kind, message)
	}
	source.LastError = message
	c.summary.Errors = append(c.summary.Errors, fmt.Sprintf("%s %s: %s", route.Account, route.Kind, message))
}

func parseReceived(value any) (time.Time, bool) {
	text, _ := value.(string)
	parsed, err := time.Parse(time.RFC3339Nano, text)
	return parsed.UTC(), err == nil
}

func (c *cycle) pollMail(route Route, account *AccountState) error {
	client, err := c.w.Mail(route.Account)
	if err != nil {
		return err
	}
	state := account.Mail
	if state == nil || state.FolderID != route.FolderID {
		state = &MailState{FolderID: route.FolderID, Cursor: c.now().UTC().Format(cursorTimeFormat)}
		account.Mail = state
	}
	if state.Seen == nil {
		state.Seen = map[string]int64{}
	}
	cursor, err := time.Parse(cursorTimeFormat, state.Cursor)
	if err != nil {
		cursor = c.now().UTC().Truncate(time.Second)
		state.Cursor = cursor.Format(cursorTimeFormat)
	}
	listed, err := client.ListReceivedSince(route.FolderID, state.Cursor, mailPageSize)
	if err != nil {
		return err
	}
	c.signInWorks(route.Account, resourceGraph)
	for _, summary := range listed {
		id, _ := summary["id"].(string)
		received, valid := parseReceived(summary["receivedDateTime"])
		received = received.Truncate(time.Second)
		if id == "" || !valid || received.Before(cursor) {
			continue
		}
		if state.Seen[id] == 0 {
			if err := c.forwardMail(client, route.Account, id); err != nil {
				return err
			}
		}
		if received.After(cursor) {
			cursor = received
			state.Cursor = cursor.Format(cursorTimeFormat)
			clear(state.Seen)
		}
		state.Seen[id] = c.now().UnixMilli()
	}
	return nil
}

func (c *cycle) forwardMail(client *mail.Client, account, id string) error {
	message, err := client.GetMessage(id, false)
	var apiErr *mail.APIError
	if errors.As(err, &apiErr) && apiErr.Status == http.StatusNotFound {
		return nil
	}
	if err != nil {
		return err
	}
	var attachments []map[string]any
	if hasAttachments, _ := message["hasAttachments"].(bool); hasAttachments {
		if attachments, err = client.ListAttachments(id); err != nil {
			return err
		}
	}
	data := MailData(message, attachments)
	return c.enqueue(account, KindMail, KindMail, id, data, SendersOf(KindMail, data), skippedDetail(KindMail, data))
}

func messageID(message map[string]any) string {
	switch id := message["id"].(type) {
	case string:
		return id
	case float64:
		return fmt.Sprintf("%.0f", id)
	}
	return fmt.Sprint(message["id"])
}

func latestMessage(conversation map[string]any) int64 {
	id, _ := teams.NumericMessageID(object(conversation["lastMessage"]))
	return id
}

type teamsSession struct {
	connect  func(forceRefresh bool) (*teams.Client, string, error)
	client   *teams.Client
	senderID string
}

func (s *teamsSession) open(forceRefresh bool) (err error) {
	s.client, s.senderID, err = s.connect(forceRefresh)
	return err
}

func (s *teamsSession) list(request func() ([]map[string]any, error)) ([]map[string]any, error) {
	found, err := request()
	var apiErr *teams.APIError
	if !errors.As(err, &apiErr) || apiErr.Status != http.StatusUnauthorized {
		return found, err
	}
	if err := s.open(true); err != nil {
		return nil, err
	}
	return request()
}

func (c *cycle) pollTeams(route Route, account *AccountState) error {
	session := &teamsSession{connect: func(forceRefresh bool) (*teams.Client, string, error) {
		return c.w.Teams(route.Account, forceRefresh)
	}}
	if err := session.open(false); err != nil {
		return err
	}
	conversations, err := session.list(func() ([]map[string]any, error) { return session.client.ListConversations() })
	if err != nil {
		return err
	}
	c.signInWorks(route.Account, resourceTeams)
	watched := slices.DeleteFunc(conversations, func(conversation map[string]any) bool {
		return !IsWatchedConversation(conversation)
	})
	state := account.Teams
	if state == nil {
		state = &TeamsState{}
		for _, conversation := range watched {
			state.Since = max(state.Since, latestMessage(conversation))
		}
		account.Teams = state
		return nil
	}
	if state.Seen == nil {
		state.Seen = map[string]int64{}
	}
	if state.Threads == nil {
		state.Threads = map[string]int64{}
	}
	for _, conversation := range watched {
		known, ok := state.Seen[conversationID(conversation)]
		if !ok {
			known = state.Since
		}
		if latestMessage(conversation) <= known {
			continue
		}
		if err := c.pollConversation(route, session, state, conversation, known); err != nil {
			return err
		}
	}
	return nil
}

func (c *cycle) pollConversation(
	route Route, session *teamsSession, state *TeamsState, conversation map[string]any, known int64,
) error {
	id := conversationID(conversation)
	messages, err := session.list(func() ([]map[string]any, error) { return session.client.ListMessages(id, teamsPageSize) })
	if err != nil {
		return err
	}
	filtered := !route.Unfiltered
	if filtered && !IsDirectChat(conversation) {
		for _, message := range messages {
			if IsFromAccount(message, session.senderID) {
				state.Threads[id+"\n"+ThreadOf(message)] = c.now().UnixMilli()
			}
		}
	}
	slices.SortStableFunc(messages, func(left, right map[string]any) int {
		leftID, _ := teams.NumericMessageID(left)
		rightID, _ := teams.NumericMessageID(right)
		return cmp.Compare(leftID, rightID)
	})
	seen := latestMessage(conversation)
	for _, message := range messages {
		number, _ := teams.NumericMessageID(message)
		if number <= known {
			continue
		}
		seen = max(seen, number)
		if !IsNewMessageForAccount(conversation, message, session.senderID) {
			continue
		}
		itemID := id + "/" + messageID(message)
		data := TeamsData(conversation, message)
		detail := skippedDetail(KindTeams, data)
		if filtered {
			inThread := state.Threads[id+"\n"+ThreadOf(message)] != 0
			if reason := TeamsSkipReason(conversation, message, session.senderID, inThread); reason != "" {
				c.summary.Skipped++
				c.log(route.Account, KindTeams, EventID(route.Account, KindTeams, itemID), "skipped", detail+": "+reason, nil)
				continue
			}
		}
		if err := c.enqueue(route.Account, KindTeams, KindTeams, itemID, data, SendersOf(KindTeams, data), detail); err != nil {
			return err
		}
	}
	state.Seen[id] = seen
	return nil
}

func (c *cycle) enqueue(account, kind, routeKind, itemID string, data Object, senders []string, detail string) error {
	raw, err := encodeJSON(data)
	if err != nil {
		return config.Errorf("Could not encode an event for %s.", account)
	}
	eventID := EventID(account, kind, itemID)
	for _, queued := range c.state.Outbox {
		if queued.EventID == eventID {
			return nil
		}
	}
	c.state.Outbox = append(c.state.Outbox, OutboxItem{
		EventID:   eventID,
		Account:   account,
		Kind:      kind,
		RouteKind: routeKind,
		Created:   Timestamp(c.now()),
		Data:      raw,
		Senders:   senders,
		Detail:    detail,
	})
	return nil
}

func (c *cycle) signInFailed(account, resource, message string) {
	state := c.state.account(account)
	if _, known := state.SignInFailures[resource]; known {
		return
	}
	alreadyFailing := len(state.SignInFailures) > 0
	if state.SignInFailures == nil {
		state.SignInFailures = map[string]SignInFailure{}
	}
	since := c.now()
	state.SignInFailures[resource] = SignInFailure{Since: since.UnixMilli(), Error: message}
	if !alreadyFailing {
		c.alert(account, AlertSignInFailed, since, message)
	}
}

func (c *cycle) signInWorks(account, resource string) {
	state := c.state.account(account)
	if _, failed := state.SignInFailures[resource]; !failed {
		return
	}
	since := int64(0)
	for _, failure := range state.SignInFailures {
		if since == 0 || failure.Since < since {
			since = failure.Since
		}
	}
	delete(state.SignInFailures, resource)
	if len(state.SignInFailures) == 0 {
		c.alert(account, AlertSignInRestored, time.UnixMilli(since), "")
	}
}

func (c *cycle) alert(account, alert string, since time.Time, message string) {
	state := c.state.account(account)
	var routes []Route
	var affected []string
	for _, route := range c.settings.Routes {
		if route.Account == account {
			routes = append(routes, route)
			affected = append(affected, route.Kind)
		}
	}
	alertID := EventID(account, KindAlert, alert+"/"+fmt.Sprint(since.UnixMilli()))
	recent := 0
	for _, at := range state.Alerts {
		if c.now().Sub(time.UnixMilli(at)) <= 24*time.Hour {
			recent++
		}
	}
	if recent >= alertsPerDay {
		c.summary.Dropped++
		c.log(account, KindAlert, alertID, "dropped",
			fmt.Sprintf("%s not sent: %d alerts already went out in the last day", alert, alertsPerDay), nil)
		return
	}
	state.Alerts = append(state.Alerts, c.now().UnixMilli())
	data := SignInAlert(account, alert, since, affected, message)
	told := map[string]bool{}
	for _, route := range routes {
		if told[route.URL] {
			continue
		}
		told[route.URL] = true
		itemID := fmt.Sprintf("%s/%s/%d", route.Kind, alert, since.UnixMilli())
		if err := c.enqueue(account, KindAlert, route.Kind, itemID, data, nil, alert); err != nil {
			c.summary.Errors = append(c.summary.Errors, err.Error())
		}
	}
	c.printf("%s %s", alert, account)
}

func (c *cycle) log(account, kind, eventID, outcome, detail string, rule *string) {
	c.state.Log = append(c.state.Log, LogEntry{
		At: Timestamp(c.now()), Account: account, Kind: kind, EventID: eventID, Outcome: outcome, Detail: detail, Rule: rule,
	})
	if rule != nil {
		c.printf("%s %s %s %s (rule %s): %s", outcome, account, kind, eventID, *rule, detail)
		return
	}
	c.printf("%s %s %s %s: %s", outcome, account, kind, eventID, detail)
}

func (c *cycle) deliverDue(ctx context.Context) error {
	for i := 0; i < len(c.state.Outbox); {
		if ctx.Err() != nil {
			return nil
		}
		item := &c.state.Outbox[i]
		route, _ := c.settings.Route(item.Account, item.RouteKind)
		if item.NextAttempt > c.now().UnixMilli() || c.unreachable[route.URL] {
			i++
			continue
		}
		if c.deliver(item) {
			c.state.Outbox = slices.Delete(c.state.Outbox, i, i+1)
		} else {
			i++
		}
		if err := c.save(); err != nil {
			return err
		}
	}
	return nil
}

func (c *cycle) deliver(item *OutboxItem) bool {
	finish := func(outcome, detail string, rule *string) bool {
		c.log(item.Account, item.Kind, item.EventID, outcome, detail, rule)
		return true
	}
	route, routed := c.settings.Route(item.Account, item.RouteKind)
	if !routed {
		c.summary.Dropped++
		return finish("dropped", "no route is set for this account and kind", nil)
	}
	if item.Kind != KindAlert {
		if rule := MatchingSkipRule(c.settings.SkipRules, item.Account, item.Kind, item.Senders); rule != "" {
			c.summary.Skipped++
			return finish("skipped", item.Detail, &rule)
		}
	}
	event := Event{ID: item.EventID, Kind: item.Kind, Account: item.Account, Created: item.Created, Data: item.Data}
	accepted, answer, err := c.w.Post(route, event)
	if err == nil && accepted {
		c.summary.Delivered++
		return finish("delivered", answer, nil)
	}
	failure := "the webhook returned " + answer
	if err != nil {
		failure = err.Error()
		c.unreachable[route.URL] = true
	}
	if item.Attempts >= len(deliveryRetries) {
		c.summary.Dropped++
		return finish("dropped", fmt.Sprintf("%s; gave up after %d attempts", failure, item.Attempts+1), nil)
	}
	item.NextAttempt = c.now().Add(deliveryRetries[item.Attempts]).UnixMilli()
	item.Attempts++
	c.summary.Retrying++
	c.log(item.Account, item.Kind, item.EventID, "retrying", failure, nil)
	return false
}

func (w *Watcher) Post(route Route, event Event) (bool, string, error) {
	body, err := event.Body()
	if err != nil {
		return false, "", config.Errorf("Could not encode the event.")
	}
	request, err := http.NewRequest(http.MethodPost, route.URL, bytes.NewReader(body))
	if err != nil {
		return false, "", config.Errorf("Could not build the request for the webhook.")
	}
	request.Header.Set("Content-Type", "application/json")
	request.Header.Set("User-Agent", "m365-watch")
	if route.Auth == AuthBearer {
		request.Header.Set("Authorization", "Bearer "+route.Secret)
	} else {
		request.Header.Set("X-M365-Signature", Signature(route.Secret, body, w.Now().Unix()))
	}
	response, err := w.HTTP.Do(request)
	if err != nil {
		var urlErr *url.Error
		if errors.As(err, &urlErr) {
			err = urlErr.Err
		}
		return false, "", config.Errorf("Could not reach the webhook: %v", err)
	}
	defer response.Body.Close()
	summary := fmt.Sprintf("HTTP %d", response.StatusCode)
	if response.StatusCode >= 200 && response.StatusCode <= 299 {
		_, _ = io.Copy(io.Discard, io.LimitReader(response.Body, 1_000_000))
		return true, summary, nil
	}
	raw, _ := io.ReadAll(io.LimitReader(response.Body, 64_000))
	said := []rune(strings.Join(strings.Fields(strings.ToValidUTF8(string(raw), "�")), " "))
	if len(said) > refusalExcerpt {
		said = said[:refusalExcerpt]
	}
	if len(said) > 0 {
		summary += ": " + string(said)
	}
	return false, summary, nil
}

func (c *cycle) prune() {
	now := c.now()
	for _, account := range c.state.Accounts {
		if account.Teams != nil {
			for thread, at := range account.Teams.Threads {
				if now.Sub(time.UnixMilli(at)) > threadsKept {
					delete(account.Teams.Threads, thread)
				}
			}
		}
		account.Alerts = slices.DeleteFunc(account.Alerts, func(at int64) bool {
			return now.Sub(time.UnixMilli(at)) > 24*time.Hour
		})
	}
	if extra := len(c.state.Log) - logKept; extra > 0 {
		c.state.Log = slices.Delete(c.state.Log, 0, extra)
	}
}
