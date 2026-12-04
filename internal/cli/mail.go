package cli

import (
	"fmt"
	"io"
	"os"
	"strings"
	"time"

	"github.com/spf13/cobra"
	toon "github.com/toon-format/toon-go"

	"github.com/riccardopll/m365/internal/config"
	"github.com/riccardopll/m365/internal/mail"
)

type bodyFlags struct {
	message  string
	bodyFile string
}

func (b *bodyFlags) register(command *cobra.Command) {
	command.Flags().StringVarP(&b.message, "message", "m", "", "Body text")
	command.Flags().StringVar(&b.bodyFile, "body-file", "",
		"Read the body from a file, or '-' for standard input")
	command.MarkFlagsMutuallyExclusive("message", "body-file")
	command.MarkFlagsOneRequired("message", "body-file")
}

func (a *App) bodyText(command *cobra.Command, flags bodyFlags) (string, error) {
	if command.Flags().Changed("message") {
		return flags.message, nonEmpty("--message", flags.message)
	}
	var raw []byte
	var err error
	if flags.bodyFile == "-" {
		raw, err = io.ReadAll(a.Stdin)
	} else {
		raw, err = os.ReadFile(flags.bodyFile)
	}
	if err != nil {
		return "", config.Errorf("Could not read the message body: %v", err)
	}
	if strings.TrimSpace(string(raw)) == "" {
		return "", config.Errorf("The message body is empty.")
	}
	return string(raw), nil
}

func (a *App) mailCommand() *cobra.Command {
	folders := &cobra.Command{
		Use:   "folders",
		Short: "List mail folders with their paths and IDs",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			folders, err := client.ListFolders()
			if err != nil {
				return nil, err
			}
			records := make([]any, len(folders))
			for i, folder := range folders {
				records[i] = record(field("path", folder.Path), field("total", folder.Total),
					field("unread", folder.Unread), field("id", folder.ID))
			}
			return records, nil
		}),
	}

	const folderHelp = "Folder path, ID, or inbox/drafts/sent/deleted/junk/archive"
	var listFolder string
	var listLimit int
	var unreadOnly bool
	messages := &cobra.Command{
		Use:   "messages",
		Short: "List the newest messages in a folder",
		Args:  cobra.NoArgs,
		RunE: a.run(func(*cobra.Command, []string) (any, error) {
			if err := pageSize(listLimit); err != nil {
				return nil, err
			}
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			folder, err := client.FindFolder(listFolder)
			if err != nil {
				return nil, err
			}
			found, hasMore, err := client.ListMessages(folder.ID, listLimit, unreadOnly)
			if err != nil {
				return nil, err
			}
			return record(append([]toon.Field{field("folder", folder.Path)},
				pageFields(found, hasMore)...)...), nil
		}),
	}
	messages.Flags().StringVar(&listFolder, "folder", "inbox", folderHelp)
	messages.Flags().BoolVar(&unreadOnly, "unread", false, "Only unread messages")
	messages.Flags().IntVar(&listLimit, "limit", 25, "Messages to fetch (1-200)")

	var searchFolder string
	var searchLimit int
	search := &cobra.Command{
		Use:   "search <query>",
		Short: "Search mail, across all folders by default",
		Long: "Search mail, across all folders by default.\n\nThe query accepts Outlook's syntax: " +
			"'from:ada subject:budget', 'hasAttachments:true', 'received>=2026-01-01', " +
			"combined with AND and OR.",
		Args: cobra.ExactArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			if err := nonEmpty("the query", args[0]); err != nil {
				return nil, err
			}
			if err := pageSize(searchLimit); err != nil {
				return nil, err
			}
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			folder := mail.Folder{Path: "all"}
			if searchFolder != "" {
				if folder, err = client.FindFolder(searchFolder); err != nil {
					return nil, err
				}
			}
			found, hasMore, err := client.SearchMessages(args[0], searchLimit, folder.ID)
			if err != nil {
				return nil, err
			}
			return record(append([]toon.Field{field("query", args[0]), field("folder", folder.Path)},
				pageFields(found, hasMore)...)...), nil
		}),
	}
	search.Flags().StringVar(&searchFolder, "folder", "", folderHelp+" (defaults to every folder)")
	search.Flags().IntVar(&searchLimit, "limit", 25, "Messages to fetch (1-200)")

	var asHTML, markRead bool
	read := &cobra.Command{
		Use:   "read <message-id>",
		Short: "Read one message in full, leaving it unread",
		Args:  cobra.ExactArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			if err := nonEmpty("the message ID", args[0]); err != nil {
				return nil, err
			}
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			message, err := client.GetMessage(args[0], asHTML)
			if err != nil {
				return nil, err
			}
			var attachments []map[string]any
			if hasAttachments, _ := message["hasAttachments"].(bool); hasAttachments {
				if attachments, err = client.ListAttachments(args[0]); err != nil {
					return nil, err
				}
			}
			if isRead, _ := message["isRead"].(bool); markRead && !isRead {
				if err := client.MarkRead(args[0]); err != nil {
					return nil, err
				}
				message["isRead"] = true
			}
			return messageRecord(message, attachments), nil
		}),
	}
	read.Flags().BoolVar(&asHTML, "html", false, "Return the HTML body, not plain text")
	read.Flags().BoolVar(&markRead, "mark-read", false, "Mark the message as read")

	var to, cc, bcc []string
	var subject string
	var sendHTML, sendAsDraft bool
	var sendBody bodyFlags
	send := &cobra.Command{
		Use:   "send",
		Short: "Send a new message",
		Args:  cobra.NoArgs,
		RunE: a.run(func(command *cobra.Command, _ []string) (any, error) {
			draft := mail.Draft{Subject: subject, AsHTML: sendHTML}
			var err error
			if draft.To, err = addresses("--to", to); err != nil {
				return nil, err
			}
			if len(draft.To) == 0 {
				return nil, usagef("--to needs at least one address")
			}
			if draft.Cc, err = addresses("--cc", cc); err != nil {
				return nil, err
			}
			if draft.Bcc, err = addresses("--bcc", bcc); err != nil {
				return nil, err
			}
			if err := nonEmpty("--subject", subject); err != nil {
				return nil, err
			}
			if draft.Body, err = a.bodyText(command, sendBody); err != nil {
				return nil, err
			}
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			draftID, err := client.CreateDraft(draft)
			if err != nil {
				return nil, err
			}
			return deliver(client, draftID, sendAsDraft)
		}),
	}
	send.Flags().StringSliceVar(&to, "to", nil, "Recipients, comma-separated")
	send.Flags().StringSliceVar(&cc, "cc", nil, "Cc recipients")
	send.Flags().StringSliceVar(&bcc, "bcc", nil, "Bcc recipients")
	send.Flags().StringVarP(&subject, "subject", "s", "", "Subject line")
	send.Flags().BoolVar(&sendHTML, "html", false, "Treat the body as HTML")
	send.Flags().BoolVar(&sendAsDraft, "draft", false, "Save to Drafts for review instead of sending")
	_ = send.MarkFlagRequired("to")
	_ = send.MarkFlagRequired("subject")
	sendBody.register(send)

	var replyAll, replyAsDraft bool
	var replyBody bodyFlags
	reply := &cobra.Command{
		Use:   "reply <message-id>",
		Short: "Reply to a message, quoting the original",
		Args:  cobra.ExactArgs(1),
		RunE: a.run(func(command *cobra.Command, args []string) (any, error) {
			if err := nonEmpty("the message ID", args[0]); err != nil {
				return nil, err
			}
			body, err := a.bodyText(command, replyBody)
			if err != nil {
				return nil, err
			}
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			draftID, err := client.CreateReplyDraft(args[0], body, replyAll)
			if err != nil {
				return nil, err
			}
			return deliver(client, draftID, replyAsDraft)
		}),
	}
	reply.Flags().BoolVar(&replyAll, "all", false, "Reply to all recipients")
	reply.Flags().BoolVar(&replyAsDraft, "draft", false, "Save to Drafts for review instead of sending")
	replyBody.register(reply)

	var permanent bool
	deleteMessage := &cobra.Command{
		Use:   "delete <message-id>",
		Short: "Delete a message, moving it to Deleted Items",
		Long: "Delete a message the way Outlook's Delete does: it moves to Deleted Items and " +
			"keeps its ID, so `m365 mail read` still finds it there.\n\n" +
			"A message that is already in Deleted Items is only removed with --permanent.",
		Args: cobra.ExactArgs(1),
		RunE: a.run(func(_ *cobra.Command, args []string) (any, error) {
			if err := nonEmpty("the message ID", args[0]); err != nil {
				return nil, err
			}
			client, _, err := a.mailClient(false)
			if err != nil {
				return nil, err
			}
			message, err := client.GetMessageLocation(args[0])
			if err != nil {
				return nil, err
			}
			if permanent {
				err = client.DeletePermanently(args[0])
			} else {
				err = moveToDeletedItems(client, args[0], message)
			}
			if err != nil {
				return nil, err
			}
			return record(field("deleted", true), field("permanent", permanent),
				field("message_id", args[0]), field("subject", message["subject"])), nil
		}),
	}
	deleteMessage.Flags().BoolVar(&permanent, "permanent", false,
		"Skip Deleted Items, as Shift+Delete does in Outlook")

	return group("mail", "Read, search, send, and delete Outlook mail",
		folders, messages, search, read, send, reply, deleteMessage)
}

func moveToDeletedItems(client *mail.Client, messageID string, message map[string]any) error {
	deletedItems, err := client.GetFolder("deleteditems")
	if err != nil {
		return err
	}
	if folderID, _ := deletedItems["id"].(string); folderID != "" && folderID == message["parentFolderId"] {
		return config.Errorf("That message is already in Deleted Items. " +
			"Pass --permanent to remove it from there.")
	}
	return client.MoveToDeletedItems(messageID)
}

// deliver sends a draft once and checks that Outlook shows it as sent. A send is never
// repeated automatically.
func deliver(client *mail.Client, draftID string, keepAsDraft bool) (any, error) {
	if keepAsDraft {
		return record(field("sent", false), field("saved_as_draft", true),
			field("message_id", draftID)), nil
	}
	if err := client.SendDraft(draftID); err != nil {
		message := fmt.Sprintf("%v The message was saved as a draft and may not have been sent. "+
			"Check `m365 mail read %s` before retrying, to avoid a duplicate.", err, draftID)
		status := 0
		if apiErr, ok := err.(*mail.APIError); ok {
			status = apiErr.Status
		}
		return nil, &mail.APIError{Message: message, Status: status}
	}
	sent, err := client.ConfirmSent(draftID, 10*time.Second)
	if err != nil || sent == nil {
		return record(
			field("sent", true),
			field("verified", false),
			field("message_id", draftID),
			field("note", "Outlook accepted the message but it did not appear as sent within "+
				"10 seconds. Do not resend; check it with `m365 mail read`."),
		), nil
	}
	return record(field("sent", true), field("verified", true), field("message_id", draftID),
		field("sent_time", sent["sentDateTime"])), nil
}

func pageFields(messages []map[string]any, hasMore bool) []toon.Field {
	records := make([]any, len(messages))
	for i, message := range messages {
		records[i] = record(
			field("id", message["id"]),
			field("received", message["receivedDateTime"]),
			field("from", mailbox(message["from"])),
			field("to", mailboxes(message["toRecipients"])),
			field("subject", message["subject"]),
			field("is_read", message["isRead"]),
			field("has_attachments", message["hasAttachments"]),
			field("preview", message["bodyPreview"]),
		)
	}
	return []toon.Field{
		field("message_count", len(messages)),
		field("has_more", hasMore),
		field("messages", records),
	}
}

func messageRecord(message map[string]any, attachments []map[string]any) toon.Object {
	body, _ := message["body"].(map[string]any)
	attachmentRecords := make([]any, len(attachments))
	for i, attachment := range attachments {
		attachmentRecords[i] = record(
			field("name", attachment["name"]),
			field("content_type", attachment["contentType"]),
			field("size", attachment["size"]),
			field("inline", attachment["isInline"]),
		)
	}
	return record(
		field("id", message["id"]),
		field("conversation_id", message["conversationId"]),
		field("subject", message["subject"]),
		field("from", mailbox(message["from"])),
		field("to", mailboxes(message["toRecipients"])),
		field("cc", mailboxes(message["ccRecipients"])),
		field("bcc", mailboxes(message["bccRecipients"])),
		field("reply_to", mailboxes(message["replyTo"])),
		field("sent", message["sentDateTime"]),
		field("received", message["receivedDateTime"]),
		field("is_read", message["isRead"]),
		field("is_draft", message["isDraft"]),
		field("importance", message["importance"]),
		field("web_link", message["webLink"]),
		field("attachments", attachmentRecords),
		field("body_type", body["contentType"]),
		field("body", body["content"]),
	)
}

func mailbox(recipient any) string {
	object, _ := recipient.(map[string]any)
	address, _ := object["emailAddress"].(map[string]any)
	name, _ := address["name"].(string)
	email, _ := address["address"].(string)
	switch {
	case name != "" && email != "" && name != email:
		return name + " <" + email + ">"
	case email != "":
		return email
	}
	return name
}

func mailboxes(recipients any) string {
	list, _ := recipients.([]any)
	formatted := make([]string, len(list))
	for i, recipient := range list {
		formatted[i] = mailbox(recipient)
	}
	return strings.Join(formatted, "; ")
}
