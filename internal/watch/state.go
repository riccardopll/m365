package watch

import (
	"encoding/json"

	"github.com/riccardopll/m365/internal/config"
)

type MailState struct {
	FolderID string           `json:"folder_id"`
	Cursor   string           `json:"cursor"`
	Seen     map[string]int64 `json:"seen"`
}

type TeamsState struct {
	Since   int64            `json:"since"`
	Seen    map[string]int64 `json:"seen"`
	Threads map[string]int64 `json:"threads,omitempty"`
}

type SourceState struct {
	LastOK    int64  `json:"last_ok,omitempty"`
	LastError string `json:"last_error,omitempty"`
}

type SignInFailure struct {
	Since int64  `json:"since"`
	Error string `json:"error"`
}

type AccountState struct {
	Mail           *MailState               `json:"mail,omitempty"`
	Teams          *TeamsState              `json:"teams,omitempty"`
	Sources        map[string]*SourceState  `json:"sources,omitempty"`
	SignInFailures map[string]SignInFailure `json:"sign_in_failures,omitempty"`
	Alerts         []int64                  `json:"alerts,omitempty"`
}

type OutboxItem struct {
	EventID     string          `json:"event_id"`
	Account     string          `json:"account"`
	Kind        string          `json:"kind"`
	RouteKind   string          `json:"route_kind"`
	Created     string          `json:"created"`
	Data        json.RawMessage `json:"data"`
	Senders     []string        `json:"senders,omitempty"`
	Detail      string          `json:"detail"`
	Attempts    int             `json:"attempts"`
	NextAttempt int64           `json:"next_attempt"`
}

type LogEntry struct {
	At      string  `json:"at"`
	Account string  `json:"account"`
	Kind    string  `json:"kind"`
	EventID string  `json:"event_id"`
	Outcome string  `json:"outcome"`
	Detail  string  `json:"detail"`
	Rule    *string `json:"rule,omitempty"`
}

type State struct {
	Version  int                      `json:"version"`
	Accounts map[string]*AccountState `json:"accounts"`
	Outbox   []OutboxItem             `json:"outbox"`
	Log      []LogEntry               `json:"log"`
}

func LoadState(dir string) (*State, error) {
	raw, err := config.Read(dir, stateFile)
	if err != nil {
		return nil, err
	}
	state := &State{Version: 1}
	if raw != nil && (json.Unmarshal(raw, state) != nil || state.Version != 1) {
		return nil, config.Errorf("The m365 watch state in %s is invalid. Remove it to start over "+
			"from what arrives next.", stateFile)
	}
	if state.Accounts == nil {
		state.Accounts = map[string]*AccountState{}
	}
	return state, nil
}

func SaveState(dir string, state *State) error {
	raw, err := json.Marshal(state)
	if err != nil {
		return config.Errorf("Could not save the m365 watch state.")
	}
	return config.Write(dir, stateFile, raw)
}

func (s *State) account(account string) *AccountState {
	found := s.Accounts[account]
	if found == nil {
		found = &AccountState{}
		s.Accounts[account] = found
	}
	return found
}

func (a *AccountState) source(kind string) *SourceState {
	if a.Sources == nil {
		a.Sources = map[string]*SourceState{}
	}
	found := a.Sources[kind]
	if found == nil {
		found = &SourceState{}
		a.Sources[kind] = found
	}
	return found
}
