package cli

import (
	"sort"
	"strings"

	"github.com/spf13/cobra"
	toon "github.com/toon-format/toon-go"

	"github.com/riccardopll/m365/internal/parallel"
	"github.com/riccardopll/m365/internal/teams"
)

const targetHelp = "<target> is an exact group-chat name, a conversation ID, or 'me'."

func (a *App) teamsCommand() *cobra.Command {
	chats := &cobra.Command{
		Use:   "chats",
		Short: "List named chats and conversation IDs",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			client, _, err := a.teamsClient(false)
			if err != nil {
				return nil, err
			}
			chats, err := client.ListChats()
			if err != nil {
				return nil, err
			}
			records := make([]any, len(chats))
			for i, chat := range chats {
				records[i] = chatRecord(chat)
			}
			return records, nil
		}),
	}

	var messagesLimit int
	messages := &cobra.Command{
		Use:   "messages <target>",
		Short: "Read messages from a chat",
		Long:  "Read messages from a chat.\n\n" + targetHelp,
		Args:  cobra.ExactArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			if err := pageSize(messagesLimit); err != nil {
				return nil, err
			}
			client, _, err := a.teamsClient(false)
			if err != nil {
				return nil, err
			}
			chat, err := client.FindChat(args[0])
			if err != nil {
				return nil, err
			}
			found, truncated, err := readPage(client, chat.ID, messagesLimit, nil)
			if err != nil {
				return nil, err
			}
			return record(field("chat", chatRecord(chat)), field("message_count", len(found)),
				field("possibly_truncated", truncated), field("messages", found)), nil
		}),
	}
	messages.Flags().IntVar(&messagesLimit, "limit", 50, "Messages to fetch (1-200)")

	var unreadLimit int
	unread := &cobra.Command{
		Use:   "unread",
		Short: "Read unread messages across all chats",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			if err := pageSize(unreadLimit); err != nil {
				return nil, err
			}
			client, _, err := a.teamsClient(false)
			if err != nil {
				return nil, err
			}
			return unreadMessages(client, unreadLimit)
		}),
	}
	unread.Flags().IntVar(&unreadLimit, "limit", 50, "Messages to fetch per unread chat (1-200)")

	var text string
	sendChat := &cobra.Command{
		Use:   "chat <target>",
		Short: "Send to a group chat name, conversation ID, or me",
		Long:  "Send a message and verify that Teams shows it.\n\n" + targetHelp,
		Args:  cobra.ExactArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			if text == "" {
				return nil, usagef("--message cannot be empty")
			}
			client, _, err := a.teamsClient(false)
			if err != nil {
				return nil, err
			}
			chat, err := client.FindChat(args[0])
			if err != nil {
				return nil, err
			}
			sent, err := client.SendMessage(chat.ID, text)
			if err != nil {
				return nil, err
			}
			return record(
				field("sent", true),
				field("verified", true),
				field("message_id", sent.MessageID),
				field("client_message_id", sent.ClientMessageID),
				field("arrival_time", sent.ArrivalTime),
				field("target", chatRecord(chat)),
			), nil
		}),
	}
	sendChat.Flags().StringVarP(&text, "message", "m", "", "Message text")
	_ = sendChat.MarkFlagRequired("message")

	return group("teams", "Read and send Microsoft Teams messages",
		chats, messages, unread, group("send", "Send a message", sendChat))
}

func chatRecord(chat teams.Chat) toon.Object {
	return record(field("name", chat.Name), field("id", chat.ID), field("type", chat.Type))
}

func unreadMessages(client *teams.Client, limit int) (any, error) {
	conversations, err := client.ListConversations()
	if err != nil {
		return nil, err
	}
	type unreadChat struct {
		conversation map[string]any
		horizon      int64
	}
	unknown := 0
	var unread []unreadChat
	for _, conversation := range conversations {
		if isInternalStream(conversation) {
			continue
		}
		horizon, known := teams.ReadHorizon(conversation)
		lastMessage, _ := conversation["lastMessage"].(map[string]any)
		lastID, hasLast := teams.NumericMessageID(lastMessage)
		if !known || !hasLast {
			unknown++
			continue
		}
		if lastID > horizon {
			unread = append(unread, unreadChat{conversation, horizon})
		}
	}
	type page struct {
		messages  []any
		truncated bool
	}
	pages, err := parallel.Map(4, unread, func(chat unreadChat) (page, error) {
		id, _ := chat.conversation["id"].(string)
		messages, truncated, err := readPage(client, id, limit, &chat.horizon)
		return page{messages, truncated}, err
	})
	if err != nil {
		return nil, err
	}
	total := 0
	chats := make([]any, len(unread))
	for i, chat := range unread {
		conversation, messages := chat.conversation, pages[i].messages
		total += len(messages)
		id, _ := conversation["id"].(string)
		lastMessage, _ := conversation["lastMessage"].(map[string]any)
		name := id
		thread, _ := conversation["threadProperties"].(map[string]any)
		if topic, _ := thread["topic"].(string); topic != "" {
			name = topic
		} else if sender, _ := lastMessage["imdisplayname"].(string); sender != "" {
			name = sender
		}
		chatType := teams.ThreadType(conversation)
		if chatType == "" {
			chatType, _ = conversation["type"].(string)
		}
		chats[i] = record(
			field("name", name), field("id", id), field("type", chatType),
			field("message_count", len(messages)), field("possibly_truncated", pages[i].truncated),
			field("messages", messages),
		)
	}
	return record(
		field("unread_chat_count", len(chats)),
		field("unread_message_count", total),
		field("unknown_chat_count", unknown),
		field("chats", chats),
	), nil
}

func isInternalStream(conversation map[string]any) bool {
	id, _ := conversation["id"].(string)
	thread, _ := conversation["threadProperties"].(map[string]any)
	for _, key := range []string{"productThreadType", "threadType"} {
		if value, _ := thread[key].(string); strings.HasPrefix(strings.ToLower(value), "streamof") {
			return true
		}
	}
	return strings.HasPrefix(id, "48:")
}

// readPage reads one page of a chat, oldest first, and reports whether more matching
// messages may exist. With `after`, only messages newer than that message ID are kept.
func readPage(client *teams.Client, chatID string, limit int, after *int64) ([]any, bool, error) {
	fetched, err := client.ListMessages(chatID, limit)
	if err != nil {
		return nil, false, err
	}
	kept := fetched
	if after != nil {
		kept = nil
		for _, message := range fetched {
			if id, ok := teams.NumericMessageID(message); ok && id > *after {
				kept = append(kept, message)
			}
		}
	}
	sort.SliceStable(kept, func(i, j int) bool {
		left, right := messageTime(kept[i]), messageTime(kept[j])
		if left != right {
			return left < right
		}
		leftID, _ := teams.NumericMessageID(kept[i])
		rightID, _ := teams.NumericMessageID(kept[j])
		return leftID < rightID
	})
	records := make([]any, len(kept))
	for i, message := range kept {
		records[i] = teamsMessageRecord(message)
	}
	truncated := len(fetched) == limit && (after == nil || len(kept) == len(fetched))
	return records, truncated, nil
}

func messageTime(message map[string]any) string {
	for _, key := range []string{"originalarrivaltime", "composetime"} {
		if value, _ := message[key].(string); value != "" {
			return value
		}
	}
	return ""
}

func firstPresent(message map[string]any, keys ...string) any {
	for _, key := range keys {
		if value, ok := message[key]; ok && value != nil && value != "" {
			return value
		}
	}
	return nil
}

func teamsMessageRecord(message map[string]any) toon.Object {
	properties, _ := message["properties"].(map[string]any)
	return record(
		field("id", message["id"]),
		field("sender", firstPresent(message, "imdisplayname", "fromDisplayNameInToken")),
		field("sender_id", message["from"]),
		field("timestamp", firstPresent(message, "originalarrivaltime", "composetime")),
		field("type", message["messagetype"]),
		field("reply_to", message["rootMessageId"]),
		field("importance", properties["importance"]),
		field("subject", properties["subject"]),
		field("content", message["content"]),
	)
}
