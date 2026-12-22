package cli

import (
	"net/http"
	"slices"
	"strings"
	"time"

	"github.com/spf13/cobra"

	"github.com/riccardopll/m365/internal/push"
	"github.com/riccardopll/m365/internal/watch"
)

type skipChange struct {
	kind    string
	rule    string
	changed bool
}

type skipRules interface {
	change(add bool, account string, kinds, rules []string) ([]skipChange, error)
	list() ([]watch.SkipRule, error)
	match(account, kind, sender string) (string, error)
}

type workerSkipRules struct{ client *push.Client }

func (w workerSkipRules) change(add bool, account string, kinds, rules []string) ([]skipChange, error) {
	method, body := http.MethodDelete, any(nil)
	if add {
		method, body = http.MethodPut, map[string]string{}
	}
	var changes []skipChange
	for _, kind := range kinds {
		for _, rule := range rules {
			var outcome struct {
				Rule    string `json:"rule"`
				Added   bool   `json:"added"`
				Removed bool   `json:"removed"`
			}
			path := push.Path("skip-rules", account, kind, strings.TrimSpace(rule))
			if err := w.client.Call(method, path, body, &outcome); err != nil {
				return nil, err
			}
			changes = append(changes, skipChange{kind, outcome.Rule, outcome.Added || outcome.Removed})
		}
	}
	return changes, nil
}

func (w workerSkipRules) list() ([]watch.SkipRule, error) {
	var listed struct {
		SkipRules []watch.SkipRule `json:"skip_rules"`
	}
	err := w.client.Call(http.MethodGet, "/admin/skip-rules", nil, &listed)
	return listed.SkipRules, err
}

func (w workerSkipRules) match(account, kind, sender string) (string, error) {
	var outcome struct {
		Rule string `json:"rule"`
	}
	body := map[string]string{"sender": sender}
	err := w.client.Call(http.MethodPost, push.Path("skip-check", account, kind), body, &outcome)
	return outcome.Rule, err
}

type localSkipRules struct{ dir string }

func (l localSkipRules) change(add bool, account string, kinds, rules []string) ([]skipChange, error) {
	settings, err := watch.LoadSettings(l.dir)
	if err != nil {
		return nil, err
	}
	var changes []skipChange
	for _, kind := range kinds {
		for _, value := range rules {
			rule, err := watch.ValidateSkipRule(kind, value)
			if err != nil {
				return nil, err
			}
			change := skipChange{kind: kind, rule: rule}
			if add {
				change.changed = settings.AddSkipRule(watch.SkipRule{
					Account: account, Kind: kind, Rule: rule, Created: watch.Timestamp(time.Now()),
				})
			} else {
				change.changed = settings.RemoveSkipRule(account, kind, rule)
			}
			changes = append(changes, change)
		}
	}
	return changes, watch.SaveSettings(l.dir, settings)
}

func (l localSkipRules) list() ([]watch.SkipRule, error) {
	settings, err := watch.LoadSettings(l.dir)
	return settings.SkipRules, err
}

func (l localSkipRules) match(account, kind, sender string) (string, error) {
	settings, err := watch.LoadSettings(l.dir)
	if kind == watch.KindMail {
		sender = watch.AddressOf(sender)
	}
	return watch.MatchingSkipRule(settings.SkipRules, account, kind, []string{sender}), err
}

func (a *App) skipCommand(parent, help string, open func() (skipRules, error)) *cobra.Command {
	change := func(add bool, kindValues, values []string) (any, error) {
		selected, err := kinds(kindValues)
		if err != nil {
			return nil, err
		}
		for _, value := range values {
			if err := nonEmpty("a skip rule", value); err != nil {
				return nil, err
			}
		}
		account, err := a.accountKey()
		if err != nil {
			return nil, err
		}
		rules, err := open()
		if err != nil {
			return nil, err
		}
		changes, err := rules.change(add, account, selected, values)
		if err != nil {
			return nil, err
		}
		outcome := "removed"
		if add {
			outcome = "added"
		}
		records := make([]any, len(changes))
		for i, each := range changes {
			records[i] = record(field("account", account), field("kind", each.kind),
				field("rule", each.rule), field(outcome, each.changed))
		}
		return records, nil
	}

	var addKinds []string
	add := &cobra.Command{
		Use:   "add <rule>...",
		Short: "Stop sending an account's items from matching senders to its webhook",
		Long:  "Stop sending an account's items from matching senders to its webhook.\n\n" + help,
		Example: "  m365 " + parent + " skip add --account work --kind mail alerts@example.com\n" +
			"  m365 " + parent + " skip add --account work --kind mail example.org 'no-reply@*'",
		Args: cobra.MinimumNArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) { return change(true, addKinds, args) }),
	}
	kindFlag(add, &addKinds)

	var removeKinds []string
	remove := &cobra.Command{
		Use:     "remove <rule>...",
		Short:   "Send an account's items from matching senders to its webhook again",
		Example: "  m365 " + parent + " skip remove --account work --kind mail alerts@example.com",
		Args:    cobra.MinimumNArgs(1),
		RunE:    a.run(func(_ *cobra.Command, args []string) (any, error) { return change(false, removeKinds, args) }),
	}
	kindFlag(remove, &removeKinds)

	var listKinds []string
	list := &cobra.Command{
		Use:   "list",
		Short: "List the skip rules of every account, or of the one given with --account",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			var selected []string
			var account string
			var err error
			if len(listKinds) > 0 {
				if selected, err = kinds(listKinds); err != nil {
					return nil, err
				}
			}
			if a.account != "" {
				if account, err = a.accountKey(); err != nil {
					return nil, err
				}
			}
			rules, err := open()
			if err != nil {
				return nil, err
			}
			listed, err := rules.list()
			if err != nil {
				return nil, err
			}
			records := []any{}
			for _, rule := range listed {
				if (account == "" || rule.Account == account) && (selected == nil || slices.Contains(selected, rule.Kind)) {
					records = append(records, record(field("account", rule.Account), field("kind", rule.Kind),
						field("rule", rule.Rule), field("created", rule.Created)))
				}
			}
			return records, nil
		}),
	}
	list.Flags().StringSliceVar(&listKinds, "kind", nil, "Only mail, teams, or both (comma-separated)")

	var checkKinds []string
	check := &cobra.Command{
		Use:     "check <sender>...",
		Short:   "Tell whether an account's rules would skip an item from a sender, without sending anything",
		Example: "  m365 " + parent + " skip check --account work --kind mail alerts@example.com someone@example.net",
		Args:    cobra.MinimumNArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			selected, account, err := a.selection(checkKinds)
			if err != nil {
				return nil, err
			}
			rules, err := open()
			if err != nil {
				return nil, err
			}
			var records []any
			for _, kind := range selected {
				for _, sender := range args {
					rule, err := rules.match(account, kind, sender)
					if err != nil {
						return nil, err
					}
					var matched any
					if rule != "" {
						matched = rule
					}
					records = append(records, record(field("account", account), field("kind", kind),
						field("sender", sender), field("skipped", rule != ""), field("rule", matched)))
				}
			}
			return records, nil
		}),
	}
	kindFlag(check, &checkKinds)

	skip := group("skip", "Keep items from chosen senders away from an account's webhook", add, list, remove, check)
	skip.Long = "Keep items from chosen senders away from an account's webhook.\n\n" + help
	return skip
}

func skipRuleRecords(rules []watch.SkipRule) []any {
	records := make([]any, len(rules))
	for i, rule := range rules {
		records[i] = record(field("account", rule.Account), field("kind", rule.Kind), field("rule", rule.Rule))
	}
	return records
}

func deliveryRecords(entries []watch.LogEntry) []any {
	records := make([]any, len(entries))
	for i, entry := range entries {
		records[i] = record(field("at", entry.At), field("account", entry.Account), field("kind", entry.Kind),
			field("outcome", entry.Outcome), field("detail", entry.Detail), field("event_id", entry.EventID))
	}
	return records
}

func skippedRecords(entries []watch.LogEntry) []any {
	records := make([]any, len(entries))
	for i, entry := range entries {
		records[i] = record(field("at", entry.At), field("account", entry.Account), field("kind", entry.Kind),
			field("rule", optional(entry.Rule)), field("detail", entry.Detail), field("event_id", entry.EventID))
	}
	return records
}

const skipRuleSyntax = `A rule is matched, ignoring case, against the sender's address for mail, and against the
sender's name or Teams ID for Teams messages:

  alerts@example.com   that address only
  example.com          any address at example.com or one of its subdomains; @example.com works too
  no-reply@*           * stands for any run of characters, so *@*.example.com covers every subdomain

Quote a rule that has a * so the shell leaves it alone.`
