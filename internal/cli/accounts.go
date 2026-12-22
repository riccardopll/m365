package cli

import (
	"math"
	"strings"
	"time"

	"github.com/spf13/cobra"
	toon "github.com/toon-format/toon-go"

	"github.com/riccardopll/m365/internal/auth"
)

func (a *App) accountCommands() []*cobra.Command {
	var options auth.LoginOptions
	var noBrowser, loginIPv4Only bool
	login := &cobra.Command{
		Use:   "login",
		Short: "Sign in a Microsoft work or school account for mail and Teams; repeat to add another",
		Long: "Sign in a Microsoft work or school account for mail and Teams; repeat to add another.\n\n" +
			"Pass --ipv4-only to connect to Microsoft only over IPv4 for this account, from the sign-in " +
			"on. Without the flag, an account that is signed in again keeps its setting, and the " +
			"sign-in uses IPv4 when any saved account is IPv4-only. Pass --ipv4-only=false to turn it " +
			"off. See `m365 accounts set --help`.",
		Args: cobra.NoArgs,
		RunE: a.run(func(command *cobra.Command, _ []string) (any, error) {
			options.OpenBrowser = !noBrowser
			options.IPv4Only = nil
			if command.Flags().Changed("ipv4-only") {
				options.IPv4Only = &loginIPv4Only
			}
			signIn, err := a.Auth.Login(options)
			if err != nil {
				return nil, err
			}
			return signInRecord(signIn), nil
		}),
	}
	login.Flags().StringVar(&options.Tenant, "tenant", "", "Tenant ID or domain (defaults to organizations)")
	login.Flags().StringVar(&options.ClientID, "client-id", "",
		"Sign in through your own app registration instead of the default")
	login.Flags().BoolVar(&noBrowser, "no-browser", false, "Print the sign-in URL and code")
	login.Flags().BoolVar(&loginIPv4Only, "ipv4-only", false,
		"Connect to Microsoft only over IPv4 for this account")

	logout := &cobra.Command{
		Use:   "logout",
		Short: "Remove a saved login",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			removed, err := a.Auth.Logout(a.account)
			if err != nil {
				return nil, err
			}
			var account any
			if removed != "" {
				account = removed
			}
			return record(field("ok", true), field("login_removed", removed != ""),
				field("account", account)), nil
		}),
	}

	accounts := &cobra.Command{
		Use:   "accounts",
		Short: "List the signed-in accounts",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			accounts, err := a.Auth.Accounts()
			if err != nil {
				return nil, err
			}
			records := make([]any, len(accounts))
			for i, account := range accounts {
				records[i] = record(field("account", account.Name),
					field("name", account.DisplayName), field("tenant", account.Tenant),
					field("ipv4_only", account.IPv4Only))
			}
			return records, nil
		}),
	}

	var ipv4Only bool
	set := &cobra.Command{
		Use:   "set",
		Short: "Change a signed-in account's settings",
		Long: "Change a signed-in account's settings.\n\n" +
			"--ipv4-only makes every connection m365 opens to Microsoft for the account (sign-in, " +
			"mail, Teams, and m365 watch) use IPv4, and fail when IPv4 is unavailable. It is off by " +
			"default; turn it off again with --ipv4-only=false. A running m365 watch applies a change " +
			"at its next check.\n\n" +
			"It does not cover webhooks, the browser used to sign in, or the push Worker, which " +
			"connects to Microsoft from Cloudflare. Behind an HTTP proxy it covers the connection to " +
			"the proxy.",
		Example: "  m365 accounts set --account work --ipv4-only\n" +
			"  m365 accounts set --account work --ipv4-only=false",
		Args: cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			account, err := a.Auth.SetIPv4Only(a.account, ipv4Only)
			if err != nil {
				return nil, err
			}
			return record(field("ok", true), field("account", account.Name),
				field("ipv4_only", account.IPv4Only)), nil
		}),
	}
	set.Flags().BoolVar(&ipv4Only, "ipv4-only", false, "Connect to Microsoft only over IPv4 for this account")
	_ = set.MarkFlagRequired("ipv4-only")
	accounts.AddCommand(set)

	var refresh bool
	doctor := &cobra.Command{
		Use:   "doctor",
		Short: "Check an account's credentials, mailbox access, and Teams access",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			account, err := a.Auth.Resolve(a.account)
			if err != nil {
				return nil, err
			}
			mailCheck, mailErr := a.checkMail(refresh)
			teamsCheck, teamsErr := a.checkTeams(refresh)
			result := record(
				field("ok", mailErr == nil && teamsErr == nil),
				field("account", account.DisplayName),
				field("username", account.Name),
				field("mail", mailCheck),
				field("teams", teamsCheck),
			)
			if mailErr != nil || teamsErr != nil {
				return result, failure{}
			}
			return result, nil
		}),
	}
	doctor.Flags().BoolVar(&refresh, "refresh", false, "Force renewal of the credentials")
	return []*cobra.Command{login, logout, accounts, doctor}
}

func signInRecord(signIn auth.SignIn) toon.Object {
	fields := []toon.Field{
		field("ok", true),
		field("account", signIn.DisplayName),
		field("username", signIn.Username),
		field("ipv4_only", signIn.IPv4Only),
		field("mail", signIn.MailError == nil),
		field("teams", signIn.TeamsError == nil),
	}
	if signIn.MailError != nil {
		fields = append(fields, field("mail_error", signIn.MailError.Error()))
	}
	if signIn.TeamsError != nil {
		fields = append(fields, field("teams_error", signIn.TeamsError.Error()))
	}
	return record(fields...)
}

func minutesUntil(moment time.Time) float64 {
	return math.Round(time.Until(moment).Minutes()*10) / 10
}

func failedCheck(err error) toon.Object {
	return record(field("ok", false), field("error", err.Error()))
}

func (a *App) checkMail(refresh bool) (toon.Object, error) {
	client, credentials, err := a.mailClient(refresh)
	if err != nil {
		return failedCheck(err), err
	}
	inbox, err := client.GetFolder("inbox")
	if err != nil {
		return failedCheck(err), err
	}
	var permissions []string
	for _, scope := range credentials.Scopes {
		if strings.HasPrefix(strings.ToLower(scope), "mail") {
			permissions = append(permissions, scope)
		}
	}
	return record(
		field("ok", true),
		field("token_expires_in_minutes", minutesUntil(credentials.ExpiresAt)),
		field("permissions", permissions),
		field("inbox_message_count", inbox["totalItemCount"]),
		field("inbox_unread_count", inbox["unreadItemCount"]),
	), nil
}

func (a *App) checkTeams(refresh bool) (toon.Object, error) {
	client, credentials, err := a.teamsClient(refresh)
	if err != nil {
		return failedCheck(err), err
	}
	conversations, err := client.ListConversations()
	if err != nil {
		return failedCheck(err), err
	}
	return record(
		field("ok", true),
		field("token_expires_in_minutes", minutesUntil(credentials.ExpiresAt)),
		field("message_host", client.MessageHost),
		field("conversation_count", len(conversations)),
	), nil
}
