// Package cli is the m365 command line.
package cli

import (
	"errors"
	"fmt"
	"io"
	"os"
	"os/signal"
	"regexp"
	"strings"

	"github.com/spf13/cobra"
	toon "github.com/toon-format/toon-go"

	"github.com/riccardopll/m365/internal/auth"
	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/mail"
	"github.com/riccardopll/m365/internal/teams"
)

// Version is set by the release build.
var Version = "dev"

// App carries what the commands need; tests point it at local servers.
type App struct {
	Auth     *auth.Manager
	GraphURL string
	// TeamsHost overrides the messaging host derived from the account's region.
	TeamsHost string
	Stdin     io.Reader
	Stdout    io.Writer
	Stderr    io.Writer
	account   string
}

// failure makes a command exit non-zero after its result has been printed.
type failure struct{}

func (failure) Error() string { return "the command reported a failure" }

type usageError struct{ message string }

func (e usageError) Error() string { return e.message }

func usagef(format string, args ...any) error {
	return usageError{fmt.Sprintf(format, args...)}
}

type handler func(command *cobra.Command, args []string) (any, error)

func field(key string, value any) toon.Field { return toon.Field{Key: key, Value: value} }

func record(fields ...toon.Field) toon.Object { return toon.NewObject(fields...) }

func (a *App) print(writer io.Writer, result any) {
	encoded, err := toon.MarshalString(result)
	if err != nil {
		fmt.Fprintf(a.Stderr, "ok: false\nerror: could not encode the result: %v\n", err)
		return
	}
	fmt.Fprintln(writer, encoded)
}

func (a *App) run(handle handler) func(*cobra.Command, []string) error {
	return func(command *cobra.Command, args []string) error {
		result, err := handle(command, args)
		if result != nil {
			a.print(a.Stdout, result)
		}
		return err
	}
}

func Run(args []string, stdin io.Reader, stdout, stderr io.Writer) int {
	app := &App{Auth: auth.NewManager(), Stdin: stdin, Stdout: stdout, Stderr: stderr}
	app.Auth.Stderr = stderr
	interrupted := make(chan os.Signal, 1)
	signal.Notify(interrupted, os.Interrupt)
	go func() {
		<-interrupted
		app.print(stderr, record(field("ok", false), field("error", "Cancelled.")))
		os.Exit(130)
	}()
	return app.Execute(args)
}

func (a *App) Execute(args []string) int {
	root := a.rootCommand()
	root.SetArgs(args)
	root.SetIn(a.Stdin)
	root.SetOut(a.Stdout)
	root.SetErr(a.Stderr)
	command, err := root.ExecuteC()
	if err == nil {
		return 0
	}
	var usage usageError
	var reported failure
	var apiErr *mail.APIError
	var teamsErr *teams.APIError
	var userErr *config.UserError
	var oauthErr *auth.OAuthError
	switch {
	case errors.As(err, &reported):
		return 1
	case errors.As(err, &usage), !(errors.As(err, &apiErr) || errors.As(err, &teamsErr) ||
		errors.As(err, &userErr) || errors.As(err, &oauthErr)):
		// Anything that is not one of our runtime errors came from argument parsing.
		fmt.Fprintf(a.Stderr, "error: %v\nRun `%s --help` for usage.\n", err, command.CommandPath())
		return 2
	}
	a.print(a.Stderr, record(field("ok", false), field("error", err.Error())))
	return 1
}

func (a *App) rootCommand() *cobra.Command {
	root := &cobra.Command{
		Use:           "m365",
		Short:         "Read and send Outlook mail and Microsoft Teams messages from one sign-in per account.",
		Version:       Version,
		SilenceUsage:  true,
		SilenceErrors: true,
		Args:          cobra.NoArgs,
	}
	root.CompletionOptions.DisableDefaultCmd = true
	root.PersistentFlags().StringVar(&a.account, "account", "",
		"Signed-in account to use, by address or a unique part of it (needed only when several are signed in)")
	root.AddCommand(a.accountCommands()...)
	root.AddCommand(a.mailCommand(), a.teamsCommand(), a.pushCommand(), a.watchCommand())
	return root
}

func group(use, short string, commands ...*cobra.Command) *cobra.Command {
	parent := &cobra.Command{
		Use:   use,
		Short: short,
		Args:  cobra.NoArgs,
		RunE: func(command *cobra.Command, _ []string) error {
			return usagef("%s needs a subcommand", command.CommandPath())
		},
	}
	parent.AddCommand(commands...)
	return parent
}

func (a *App) mailClient(forceRefresh bool) (*mail.Client, auth.GraphCredentials, error) {
	return a.mailClientFor(a.account, forceRefresh)
}

func (a *App) mailClientFor(account string, forceRefresh bool) (*mail.Client, auth.GraphCredentials, error) {
	credentials, err := a.Auth.Graph(account, forceRefresh)
	if err != nil {
		return nil, credentials, err
	}
	client := mail.NewClient(credentials.AccessToken, credentials.IPv4Only, func() (string, error) {
		renewed, err := a.Auth.Graph(account, true)
		return renewed.AccessToken, err
	})
	if a.GraphURL != "" {
		client.GraphURL = a.GraphURL
	}
	return client, credentials, nil
}

func (a *App) teamsClient(forceRefresh bool) (*teams.Client, auth.TeamsCredentials, error) {
	return a.teamsClientFor(a.account, forceRefresh)
}

func (a *App) teamsClientFor(account string, forceRefresh bool) (*teams.Client, auth.TeamsCredentials, error) {
	credentials, err := a.Auth.Teams(account, forceRefresh)
	if err != nil {
		return nil, credentials, err
	}
	client, err := teams.NewClient(credentials.SkypeToken, credentials.DisplayName, credentials.Region,
		credentials.IPv4Only)
	if err != nil {
		return nil, credentials, err
	}
	if a.TeamsHost != "" {
		client.MessageHost = a.TeamsHost
	}
	return client, credentials, nil
}

func pageSize(limit int) error {
	if limit < 1 || limit > 200 {
		return usagef("--limit must be between 1 and 200")
	}
	return nil
}

func nonEmpty(name, value string) error {
	if strings.TrimSpace(value) == "" {
		return usagef("%s cannot be empty", name)
	}
	return nil
}

var addressPattern = regexp.MustCompile(`^[^@\s<>,;]+@[^@\s<>,;]+$`)

func addresses(name string, values []string) ([]string, error) {
	var parsed []string
	for _, value := range values {
		for _, address := range strings.Split(value, ",") {
			address = strings.TrimSpace(address)
			if address == "" {
				continue
			}
			if !addressPattern.MatchString(address) {
				return nil, usagef("%s: %q is not an email address", name, address)
			}
			parsed = append(parsed, address)
		}
	}
	return parsed, nil
}

// readSecretFile reads a secret from a file, or from standard input for "-", without its
// surrounding whitespace.
func (a *App) readSecretFile(name, path string) (string, error) {
	var raw []byte
	var err error
	if path == "-" {
		raw, err = io.ReadAll(a.Stdin)
	} else {
		raw, err = os.ReadFile(path)
	}
	if err != nil {
		return "", config.Errorf("Could not read the file for %s: %v", name, err)
	}
	secret := strings.TrimSpace(string(raw))
	if secret == "" {
		return "", config.Errorf("The file for %s is empty.", name)
	}
	return secret, nil
}
