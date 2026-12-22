package cli

import (
	"net/http"
	"strings"

	"github.com/spf13/cobra"
	toon "github.com/toon-format/toon-go"

	"github.com/riccardopll/m365/internal/push"
	"github.com/riccardopll/m365/internal/watch"
)

type subscriptionStatus struct {
	Account        string  `json:"account"`
	Kind           string  `json:"kind"`
	Source         string  `json:"source"`
	Watching       string  `json:"watching"`
	SubscriptionID *string `json:"subscription_id"`
	Expires        *string `json:"expires"`
	LastOK         *string `json:"last_ok"`
	Error          *string `json:"error"`
	Routed         bool    `json:"routed"`
}

type workerStatus struct {
	Routes []struct {
		Account string `json:"account"`
		Kind    string `json:"kind"`
		URL     string `json:"url"`
	} `json:"routes"`
	SkipRules     []watch.SkipRule     `json:"skip_rules"`
	Subscriptions []subscriptionStatus `json:"subscriptions"`
	Pending       int                  `json:"pending"`
	Deliveries    []watch.LogEntry     `json:"deliveries"`
	Skipped       []watch.LogEntry     `json:"skipped"`
}

func optional(value *string) any {
	if value == nil {
		return nil
	}
	return *value
}

func subscriptionRecord(subscription subscriptionStatus) toon.Object {
	return record(
		field("account", subscription.Account),
		field("kind", subscription.Kind),
		field("source", subscription.Source),
		field("watching", subscription.Watching),
		field("routed", subscription.Routed),
		field("expires", optional(subscription.Expires)),
		field("last_ok", optional(subscription.LastOK)),
		field("error", optional(subscription.Error)),
		field("subscription_id", optional(subscription.SubscriptionID)),
	)
}

func subscriptionRecords(subscriptions []subscriptionStatus) []any {
	records := make([]any, len(subscriptions))
	for i, subscription := range subscriptions {
		records[i] = subscriptionRecord(subscription)
	}
	return records
}

func kinds(values []string) ([]string, error) {
	var parsed []string
	for _, value := range values {
		kind := strings.ToLower(strings.TrimSpace(value))
		if kind != "mail" && kind != "teams" {
			return nil, usagef("--kind must be mail or teams, not %q", value)
		}
		parsed = append(parsed, kind)
	}
	if len(parsed) == 0 {
		return nil, usagef("--kind needs mail, teams, or both")
	}
	return parsed, nil
}

func kindFlag(command *cobra.Command, values *[]string) {
	command.Flags().StringSliceVar(values, "kind", nil, "mail, teams, or both (comma-separated)")
	_ = command.MarkFlagRequired("kind")
}

func (a *App) pushClient() (*push.Client, error) {
	connection, err := push.Load(a.Auth.Dir)
	if err != nil {
		return nil, err
	}
	return push.NewClient(connection), nil
}

func (a *App) selection(kindValues []string) ([]string, string, error) {
	selected, err := kinds(kindValues)
	if err != nil {
		return nil, "", err
	}
	account, err := a.accountKey()
	return selected, account, err
}

func (a *App) accountKey() (string, error) {
	account, err := a.Auth.Resolve(a.account)
	return strings.ToLower(account.Name), err
}

func (a *App) pushCommand() *cobra.Command {
	var tokenFile string
	connect := &cobra.Command{
		Use:   "connect <worker-url>",
		Short: "Connect this machine to a deployed push Worker",
		Args:  cobra.ExactArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			workerURL, err := push.NormalizeURL(args[0])
			if err != nil {
				return nil, err
			}
			token, err := a.readSecretFile("the admin token", tokenFile)
			if err != nil {
				return nil, err
			}
			connection := push.Connection{URL: workerURL, AdminToken: token}
			if err := push.NewClient(connection).Call(http.MethodGet, "/admin/status", nil, nil); err != nil {
				return nil, err
			}
			if err := push.Save(a.Auth.Dir, connection); err != nil {
				return nil, err
			}
			return record(field("ok", true), field("worker", workerURL)), nil
		}),
	}
	connect.Flags().StringVar(&tokenFile, "token-file", "",
		"File holding the Worker's ADMIN_TOKEN, or '-' for standard input")
	_ = connect.MarkFlagRequired("token-file")

	status := &cobra.Command{
		Use:   "status",
		Short: "Show routes, skip rules, subscriptions, recent deliveries, and what was skipped",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			client, err := a.pushClient()
			if err != nil {
				return nil, err
			}
			var status workerStatus
			if err := client.Call(http.MethodGet, "/admin/status", nil, &status); err != nil {
				return nil, err
			}
			routes := make([]any, len(status.Routes))
			for i, route := range status.Routes {
				routes[i] = record(field("account", route.Account), field("kind", route.Kind),
					field("url", route.URL))
			}
			return record(
				field("worker", client.Connection.URL),
				field("routes", routes),
				field("skip_rules", skipRuleRecords(status.SkipRules)),
				field("subscriptions", subscriptionRecords(status.Subscriptions)),
				field("pending_deliveries", status.Pending),
				field("recent_deliveries", deliveryRecords(status.Deliveries)),
				field("recent_skipped", skippedRecords(status.Skipped)),
			), nil
		}),
	}

	var routeKinds []string
	var routeURL, secretFile string
	routeSet := &cobra.Command{
		Use:   "set",
		Short: "Send an account's new mail or Teams messages to a webhook URL",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			selected, err := kinds(routeKinds)
			if err != nil {
				return nil, err
			}
			secret, err := a.readSecretFile("the route secret", secretFile)
			if err != nil {
				return nil, err
			}
			account, err := a.accountKey()
			if err != nil {
				return nil, err
			}
			client, err := a.pushClient()
			if err != nil {
				return nil, err
			}
			for _, kind := range selected {
				body := map[string]string{"url": routeURL, "secret": secret}
				if err := client.Call(http.MethodPut, push.Path("routes", account, kind), body, nil); err != nil {
					return nil, err
				}
			}
			return record(field("ok", true), field("account", account), field("kinds", selected),
				field("url", routeURL)), nil
		}),
	}
	kindFlag(routeSet, &routeKinds)
	routeSet.Flags().StringVar(&routeURL, "url", "", "Webhook URL that receives each new item")
	routeSet.Flags().StringVar(&secretFile, "secret-file", "",
		"File holding the secret that signs this route's requests, or '-' for standard input")
	_ = routeSet.MarkFlagRequired("url")
	_ = routeSet.MarkFlagRequired("secret-file")

	var removeKinds []string
	routeRemove := &cobra.Command{
		Use:   "remove",
		Short: "Stop sending an account's items of a kind to its webhook",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			return a.removeEach("routes", removeKinds)
		}),
	}
	kindFlag(routeRemove, &removeKinds)

	var subscribeKinds []string
	var folder string
	var unfiltered bool
	subscribe := &cobra.Command{
		Use:   "subscribe",
		Short: "Start pushing an account's new mail or Teams messages",
		Long: "Start pushing an account's new mail or Teams messages.\n\nThis hands the account's " +
			"sign-in to the Worker, which then creates and renews the subscriptions on its own. " +
			"Run it again after `m365 login` to hand over a new sign-in.\n\nFrom Teams, only what " +
			"concerns the account is pushed: messages people write in direct chats, messages that " +
			"@mention the account itself or a group (everyone in a chat, a channel, a team, a tag), " +
			"and messages in threads it wrote in. " +
			"The rest is listed by `m365 push status`. Pass --unfiltered to push every message.",
		Args: cobra.NoArgs,
		RunE: a.run(func(command *cobra.Command, _ []string) (any, error) {
			selected, err := kinds(subscribeKinds)
			if err != nil {
				return nil, err
			}
			client, err := a.pushClient()
			if err != nil {
				return nil, err
			}
			requests := map[string]map[string]string{}
			for _, kind := range selected {
				requests[kind] = map[string]string{}
				if kind != "mail" {
					if unfiltered {
						requests[kind]["unfiltered"] = "true"
					}
					continue
				}
				mailClient, _, err := a.mailClient(false)
				if err != nil {
					return nil, err
				}
				watched, err := mailClient.FindFolder(folder)
				if err != nil {
					return nil, err
				}
				requests[kind] = map[string]string{"folder_id": watched.ID, "folder": watched.Path}
			}
			session, err := a.Auth.RenewedSession(a.account)
			if err != nil {
				return nil, err
			}
			account := strings.ToLower(session.Name())
			credential := map[string]string{
				"tenant":        session.Tenant,
				"client_id":     session.ClientID,
				"refresh_token": session.RefreshToken,
				"display_name":  session.DisplayName,
			}
			if err := client.Call(http.MethodPut, push.Path("accounts", account), credential, nil); err != nil {
				return nil, err
			}
			var created []subscriptionStatus
			for _, kind := range selected {
				var subscription subscriptionStatus
				path := push.Path("subscriptions", account, kind)
				if err := client.Call(http.MethodPut, path, requests[kind], &subscription); err != nil {
					return nil, err
				}
				created = append(created, subscription)
			}
			return record(field("ok", true), field("subscriptions", subscriptionRecords(created))), nil
		}),
	}
	kindFlag(subscribe, &subscribeKinds)
	subscribe.Flags().StringVar(&folder, "folder", "inbox",
		"Mail folder to watch: a path, ID, or inbox/drafts/sent/deleted/junk/archive")
	subscribe.Flags().BoolVar(&unfiltered, "unfiltered", false,
		"Push every Teams message, including group chats, channels, and bots")

	var unsubscribeKinds []string
	unsubscribe := &cobra.Command{
		Use:   "unsubscribe",
		Short: "Stop pushing an account's new mail or Teams messages",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			return a.removeEach("subscriptions", unsubscribeKinds)
		}),
	}
	kindFlag(unsubscribe, &unsubscribeKinds)

	renew := &cobra.Command{
		Use:   "renew",
		Short: "Renew every subscription now instead of waiting for the Worker's schedule",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			client, err := a.pushClient()
			if err != nil {
				return nil, err
			}
			var renewed struct {
				Subscriptions []subscriptionStatus `json:"subscriptions"`
			}
			if err := client.Call(http.MethodPost, "/admin/renew", map[string]string{}, &renewed); err != nil {
				return nil, err
			}
			result := record(field("subscriptions", subscriptionRecords(renewed.Subscriptions)))
			for _, subscription := range renewed.Subscriptions {
				if subscription.Error != nil {
					return result, failure{}
				}
			}
			return result, nil
		}),
	}

	retry := &cobra.Command{
		Use:   "retry",
		Short: "Retry the deliveries that are waiting after a webhook failure",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			client, err := a.pushClient()
			if err != nil {
				return nil, err
			}
			var outcome struct {
				Pending int `json:"pending"`
			}
			if err := client.Call(http.MethodPost, "/admin/retry", map[string]string{}, &outcome); err != nil {
				return nil, err
			}
			return record(field("pending_deliveries", outcome.Pending)), nil
		}),
	}

	var testKinds []string
	test := &cobra.Command{
		Use:   "test",
		Short: "Send a signed test event to an account's webhook",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			selected, account, err := a.selection(testKinds)
			if err != nil {
				return nil, err
			}
			client, err := a.pushClient()
			if err != nil {
				return nil, err
			}
			results := make([]any, len(selected))
			failed := false
			for i, kind := range selected {
				var outcome struct {
					Delivered bool   `json:"delivered"`
					Detail    string `json:"detail"`
					EventID   string `json:"event_id"`
				}
				path := push.Path("test", account, kind)
				if err := client.Call(http.MethodPost, path, map[string]string{}, &outcome); err != nil {
					return nil, err
				}
				failed = failed || !outcome.Delivered
				results[i] = record(field("account", account), field("kind", kind),
					field("delivered", outcome.Delivered), field("detail", outcome.Detail),
					field("event_id", outcome.EventID))
			}
			if failed {
				return results, failure{}
			}
			return results, nil
		}),
	}
	kindFlag(test, &testKinds)

	push := group("push", "Forward new mail and Teams messages to webhooks through the push Worker",
		connect, status,
		group("route", "Choose the webhook for an account's mail or Teams messages", routeSet, routeRemove),
		a.skipCommand("push", skipRulesHelp, func() (skipRules, error) {
			client, err := a.pushClient()
			return workerSkipRules{client}, err
		}),
		subscribe, unsubscribe, renew, retry, test)
	push.Long = pushHelp
	return push
}

const pushHelp = `Forward each new mail and Teams message to a webhook, as it arrives.

A Cloudflare Worker (the worker/ directory of the m365 repository) does the forwarding, so
it keeps working while this machine is off. The Worker holds the routes and the accounts'
sign-ins, receives Microsoft Graph change notifications for new mail, checks Teams every
minute, and renews its own subscriptions and credentials. To forward from this machine
instead, without a Worker, see "m365 watch --help".

Set it up once:

  cd worker && npm ci && npx wrangler deploy
  openssl rand -hex 32 > admin-token
  npx wrangler secret put ADMIN_TOKEN < admin-token
  m365 push connect https://m365-push.<subdomain>.workers.dev --token-file admin-token

Then, per account:

  m365 push route set --account work --kind mail,teams --url https://example.com/hook --secret-file work.secret
  m365 push subscribe --account work --kind mail,teams

Routes can be changed at any time with "route set"; the Worker is not redeployed.

To keep noisy senders from waking a webhook, give the account skip rules:

  m365 push skip add --account work --kind mail alerts@example.com example.org 'no-reply@*'
  m365 push skip list --account work
  m365 push skip check --account work --kind mail alerts@example.com
  m365 push skip remove --account work --kind mail example.org

The Worker keeps the rules and applies them at once. A skipped item is not sent; "m365 push
status" lists it under recent_skipped with the rule that matched. Alerts are never skipped.
See "m365 push skip --help" for what a rule can be.

Each item is sent as a POST with a JSON body:

  {"id": "evt_...", "kind": "mail" | "teams", "account": "<address>", "created": "<time>", "data": {...}}

"data" holds what "m365 mail read" or "m365 teams messages" prints for the item, and "id"
stays the same when a delivery is repeated. A failed delivery is retried for about a day.

For mail, "data" starts with "preview", the first 500 characters of what the message says,
and "body" is plain text whose links are unwrapped from Outlook safelinks.

When Microsoft refuses an account's sign-in until its owner signs in again, the account's
webhooks receive one event of kind "alert" whose "data" has "alert": "sign_in_failed", and
one with "sign_in_restored" when it works again. Mail that arrives in between is kept and
sent after the new sign-in.

Each request is signed with its route's secret:

  X-M365-Signature: t=<unix seconds>,v1=<hex HMAC-SHA256 of "<t>.<raw body>">`

const skipRulesHelp = skipRuleSyntax + `

The Worker keeps the rules per account and kind and applies them at once, without a redeploy.
A skipped item is not sent to the webhook; "m365 push status" lists it under recent_skipped
with the rule that matched. Alerts (sign_in_failed and sign_in_restored) are never skipped.`

func (a *App) removeEach(collection string, kindValues []string) (any, error) {
	selected, account, err := a.selection(kindValues)
	if err != nil {
		return nil, err
	}
	client, err := a.pushClient()
	if err != nil {
		return nil, err
	}
	results := make([]any, len(selected))
	for i, kind := range selected {
		var outcome struct {
			Removed bool `json:"removed"`
		}
		if err := client.Call(http.MethodDelete, push.Path(collection, account, kind), nil, &outcome); err != nil {
			return nil, err
		}
		results[i] = record(field("account", account), field("kind", kind),
			field("removed", outcome.Removed))
	}
	return results, nil
}
