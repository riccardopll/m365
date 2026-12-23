package cli

import (
	"context"
	"fmt"
	"os/signal"
	"slices"
	"strings"
	"syscall"
	"time"

	"github.com/spf13/cobra"

	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/mail"
	"github.com/riccardopll/m365/internal/teams"
	"github.com/riccardopll/m365/internal/watch"
)

const (
	minWatchInterval = 10 * time.Second
	statusEntries    = 20
)

func (a *App) watcher() (*watch.Watcher, error) {
	watcher := watch.New(a.Auth.Dir)
	if a.account != "" {
		account, err := a.accountKey()
		if err != nil {
			return nil, err
		}
		watcher.Account = account
	}
	watcher.Mail = func(account string) (*mail.Client, error) {
		client, _, err := a.mailClientFor(account, false)
		return client, err
	}
	watcher.Teams = func(account string, forceRefresh bool) (*teams.Client, string, error) {
		client, credentials, err := a.teamsClientFor(account, forceRefresh)
		return client, "8:" + credentials.SkypeID, err
	}
	return watcher, nil
}

func routeRecords(routes []watch.Route) []any {
	records := make([]any, len(routes))
	for i, route := range routes {
		records[i] = record(field("account", route.Account), field("kind", route.Kind), field("url", route.URL),
			field("watching", route.Watching()))
	}
	return records
}

func millisecondsTime(milliseconds int64) any {
	if milliseconds == 0 {
		return nil
	}
	return watch.Timestamp(time.UnixMilli(milliseconds))
}

func (a *App) watchCommand() *cobra.Command {
	var interval time.Duration
	var once bool
	root := &cobra.Command{
		Use:   "watch",
		Short: "Forward new mail and Teams messages to webhooks from this machine, without the push Worker",
		Long:  watchHelp,
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			if interval < minWatchInterval {
				return nil, usagef("--interval must be at least %s", minWatchInterval)
			}
			watcher, err := a.watcher()
			if err != nil {
				return nil, err
			}
			settings, err := watch.LoadSettings(a.Auth.Dir)
			if err != nil {
				return nil, err
			}
			routes := watcher.Routes(settings)
			if len(routes) == 0 {
				return nil, config.Errorf("No webhook route is set for m365 watch. Run " +
					"`m365 watch route set --kind mail,teams --url <url> --secret-file <file>`.")
			}
			unlock, err := watcher.Lock()
			if err != nil {
				return nil, err
			}
			defer unlock()
			watcher.Log = a.Stderr
			if once {
				summary, err := watcher.Cycle(context.Background())
				if err != nil {
					return nil, err
				}
				errors := summary.Errors
				if errors == nil {
					errors = []string{}
				}
				result := record(field("delivered", summary.Delivered), field("skipped", summary.Skipped),
					field("retrying", summary.Retrying), field("dropped", summary.Dropped),
					field("pending_deliveries", summary.Pending), field("errors", errors))
				if len(summary.Errors) > 0 {
					return result, failure{}
				}
				return result, nil
			}
			watched := make([]string, len(routes))
			for i, route := range routes {
				watched[i] = route.Account + " " + route.Kind
			}
			fmt.Fprintf(a.Stderr, "%s m365 watch checks %s every %s\n", watch.Timestamp(time.Now()),
				strings.Join(watched, ", "), interval)
			ctx, stop := signal.NotifyContext(context.Background(), syscall.SIGTERM)
			defer stop()
			return nil, watcher.Run(ctx, interval)
		}),
	}
	root.Flags().DurationVar(&interval, "interval", time.Minute, "How often to check for new items")
	root.Flags().BoolVar(&once, "once", false, "Check and deliver once, print a summary, and exit")

	var routeKinds []string
	var routeURL, secretFile, authMode, folder string
	var unfiltered bool
	routeSet := &cobra.Command{
		Use:   "set",
		Short: "Watch an account's new mail or Teams messages and send them to a webhook URL",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			if authMode != watch.AuthSignature && authMode != watch.AuthBearer {
				return nil, usagef("--auth must be %s or %s", watch.AuthSignature, watch.AuthBearer)
			}
			selected, account, err := a.selection(routeKinds)
			if err != nil {
				return nil, err
			}
			secret, err := a.readSecretFile("the route secret", secretFile)
			if err != nil {
				return nil, err
			}
			target, err := watch.ValidateRoute(routeURL, secret, authMode)
			if err != nil {
				return nil, err
			}
			settings, err := watch.LoadSettings(a.Auth.Dir)
			if err != nil {
				return nil, err
			}
			var changed []watch.Route
			for _, kind := range selected {
				route := watch.Route{Account: account, Kind: kind, URL: target, Secret: secret, Auth: authMode}
				if kind == watch.KindMail {
					client, _, err := a.mailClientFor(account, false)
					if err != nil {
						return nil, err
					}
					watched, err := client.FindFolder(folder)
					if err != nil {
						return nil, err
					}
					route.FolderID, route.Folder = watched.ID, watched.Path
				} else {
					route.Unfiltered = unfiltered
				}
				settings.SetRoute(route)
				changed = append(changed, route)
			}
			if err := watch.SaveSettings(a.Auth.Dir, settings); err != nil {
				return nil, err
			}
			return record(field("ok", true), field("routes", routeRecords(changed))), nil
		}),
	}
	kindFlag(routeSet, &routeKinds)
	routeSet.Flags().StringVar(&routeURL, "url", "", "Webhook URL that receives each new item")
	routeSet.Flags().StringVar(&secretFile, "secret-file", "",
		"File holding the secret that signs this route's requests, or its bearer key, or '-' for standard input")
	routeSet.Flags().StringVar(&authMode, "auth", watch.AuthSignature,
		"How requests prove who sent them: signature (X-M365-Signature) or bearer (Authorization: Bearer <key>)")
	routeSet.Flags().StringVar(&folder, "folder", "inbox",
		"Mail folder to watch: a path, ID, or inbox/drafts/sent/deleted/junk/archive")
	routeSet.Flags().BoolVar(&unfiltered, "unfiltered", false,
		"Send every Teams message, including group chats, channels, and bots")
	_ = routeSet.MarkFlagRequired("url")
	_ = routeSet.MarkFlagRequired("secret-file")

	var removeKinds []string
	routeRemove := &cobra.Command{
		Use:   "remove",
		Short: "Stop watching an account's items of a kind",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			selected, account, err := a.selection(removeKinds)
			if err != nil {
				return nil, err
			}
			settings, err := watch.LoadSettings(a.Auth.Dir)
			if err != nil {
				return nil, err
			}
			results := make([]any, len(selected))
			for i, kind := range selected {
				results[i] = record(field("account", account), field("kind", kind),
					field("removed", settings.RemoveRoute(account, kind)))
			}
			return results, watch.SaveSettings(a.Auth.Dir, settings)
		}),
	}
	kindFlag(routeRemove, &removeKinds)

	status := &cobra.Command{
		Use:   "status",
		Short: "Show routes, skip rules, what is watched, recent deliveries, and what was skipped",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			return a.watchStatus()
		}),
	}

	var testKinds []string
	test := &cobra.Command{
		Use:   "test",
		Short: "Send a test event to an account's webhook",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			selected, account, err := a.selection(testKinds)
			if err != nil {
				return nil, err
			}
			settings, err := watch.LoadSettings(a.Auth.Dir)
			if err != nil {
				return nil, err
			}
			watcher := watch.New(a.Auth.Dir)
			results := make([]any, len(selected))
			failed := false
			for i, kind := range selected {
				route, routed := settings.Route(account, kind)
				if !routed {
					return nil, config.Errorf("No route is set for %s %s. Run `m365 watch route set`.", account, kind)
				}
				now := time.Now()
				data, _ := watch.Object{{Key: "note", Value: "A test event from `m365 watch test`. No mail or message is behind it."}}.MarshalJSON()
				event := watch.Event{
					ID:      watch.EventID(account, kind, fmt.Sprintf("test-%d", now.UnixMilli())),
					Kind:    kind,
					Account: account,
					Created: watch.Timestamp(now),
					Test:    true,
					Data:    data,
				}
				delivered, detail, err := watcher.Post(route, event)
				if err != nil {
					detail = err.Error()
				}
				failed = failed || !delivered
				results[i] = record(field("account", account), field("kind", kind),
					field("delivered", delivered), field("detail", detail), field("event_id", event.ID))
			}
			if failed {
				return results, failure{}
			}
			return results, nil
		}),
	}
	kindFlag(test, &testKinds)

	root.AddCommand(
		group("route", "Choose what m365 watch watches and the webhook it sends each item to", routeSet, routeRemove),
		a.skipCommand("watch", watchSkipRulesHelp, func() (skipRules, error) { return localSkipRules{a.Auth.Dir}, nil }),
		status, test,
	)
	return root
}

func (a *App) watchStatus() (any, error) {
	settings, err := watch.LoadSettings(a.Auth.Dir)
	if err != nil {
		return nil, err
	}
	state, err := watch.LoadState(a.Auth.Dir)
	if err != nil {
		return nil, err
	}
	running := false
	if unlock, err := watch.New(a.Auth.Dir).Lock(); err == nil {
		unlock()
	} else {
		running = true
	}
	sources := make([]any, len(settings.Routes))
	for i, route := range settings.Routes {
		var lastOK, lastError, failingSince any
		if account := state.Accounts[route.Account]; account != nil {
			if source := account.Sources[route.Kind]; source != nil {
				lastOK = millisecondsTime(source.LastOK)
				if source.LastError != "" {
					lastError = source.LastError
				}
			}
			resource := "teams"
			if route.Kind == watch.KindMail {
				resource = "graph"
			}
			if failure, failing := account.SignInFailures[resource]; failing {
				failingSince = millisecondsTime(failure.Since)
			}
		}
		sources[i] = record(field("account", route.Account), field("kind", route.Kind),
			field("last_ok", lastOK), field("error", lastError), field("sign_in_failing_since", failingSince))
	}
	var deliveries, skipped []watch.LogEntry
	for _, entry := range slices.Backward(state.Log) {
		if entry.Outcome == "skipped" {
			skipped = append(skipped, entry)
		} else {
			deliveries = append(deliveries, entry)
		}
	}
	return record(
		field("running", running),
		field("routes", routeRecords(settings.Routes)),
		field("skip_rules", skipRuleRecords(settings.SkipRules)),
		field("sources", sources),
		field("pending_deliveries", len(state.Outbox)),
		field("recent_deliveries", deliveryRecords(deliveries[:min(len(deliveries), statusEntries)])),
		field("recent_skipped", skippedRecords(skipped[:min(len(skipped), statusEntries)])),
	), nil
}

const watchSkipRulesHelp = skipRuleSyntax + `

m365 watch keeps the rules per account and kind and reads them again before each check, so a
change applies without a restart. A skipped item is not sent to the webhook; "m365 watch status"
lists it under recent_skipped with the rule that matched. Alerts (sign_in_failed and
sign_in_restored) are never skipped.`

const watchHelp = `Forward each new mail and Teams message to a webhook from this machine.

Unlike "m365 push", no Worker is involved: m365 watch runs here, under this machine's own
sign-ins from "m365 login", and checks every account that has a route once a minute. It keeps
its place in the m365 config directory, so a restart never sends an item twice, and it picks up
a new "m365 login" on its own. Only one m365 watch runs per config directory.

Set it up per account, then start it:

  m365 watch route set --account work --kind mail,teams --url https://example.com/hook --secret-file work.secret
  m365 watch test --account work --kind mail
  m365 watch

Only items that arrive after a route is first watched are sent. Routes and skip rules can be
changed while m365 watch runs; it reads them again before each check. Pass --account to watch
only that account, and --once to check and deliver once, for example from a timer.

Mail is watched in the folder given to "route set" with --folder (the inbox by default). From
Teams, only what concerns the account is sent: messages people write in direct chats, messages
that @mention the account itself or a group, and messages in threads it wrote in. Pass
--unfiltered to "route set" to send every message.

To keep noisy senders from waking a webhook, give the account skip rules:

  m365 watch skip add --account work --kind mail alerts@example.com example.org 'no-reply@*'
  m365 watch skip check --account work --kind mail alerts@example.com

Each item is sent as a POST with the same JSON body and X-M365-Signature header as "m365 push"
sends (see "m365 push --help"), and a failed delivery is retried for about a day. When Microsoft
refuses an account's sign-in until its owner signs in again, its webhooks receive a
sign_in_failed alert, and a sign_in_restored alert once "m365 login" has fixed it. What arrived
in between is sent then. "m365 watch status" lists what was sent and skipped.

Some webhooks, such as Grok Bot routines, expect an API key instead of a signature. Put the key
alone in the secret file and pass --auth bearer; requests then carry "Authorization: Bearer <key>"
and no X-M365-Signature header:

  m365 watch route set --account work --kind mail --url https://example.com/hook --auth bearer --secret-file work.key

To run it as a systemd user service, save this as ~/.config/systemd/user/m365-watch.service,
with the path to m365 in ExecStart:

  [Unit]
  Description=Forward new mail and Teams messages to webhooks
  Wants=network-online.target
  After=network-online.target

  [Service]
  ExecStart=/usr/local/bin/m365 watch
  Restart=on-failure
  RestartSec=30

  [Install]
  WantedBy=default.target

Then start it, and let it keep running while you are logged out:

  systemctl --user daemon-reload
  systemctl --user enable --now m365-watch
  loginctl enable-linger "$USER"
  journalctl --user -u m365-watch -f`
