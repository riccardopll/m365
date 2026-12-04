import { plainText, preview } from "./mailText";

export type Kind = "mail" | "teams";

export function isKind(value: string): value is Kind {
  return value === "mail" || value === "teams";
}

/** What a webhook receives for each new item. */
export interface PushEvent {
  /** Stable for an item, so a receiver can ignore a repeated delivery. */
  id: string;
  kind: Kind;
  account: string;
  /** When the Worker first saw the item. */
  created: string;
  test?: true;
  data: Record<string, unknown>;
}

function hex(bytes: ArrayBuffer): string {
  return [...new Uint8Array(bytes)].map((byte) => byte.toString(16).padStart(2, "0")).join("");
}

export async function eventId(account: string, kind: Kind, itemId: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`${account}\n${kind}\n${itemId}`));
  return `evt_${hex(digest).slice(0, 32)}`;
}

/**
 * The `X-M365-Signature` header for a request body:
 * `t=<unix seconds>,v1=<hex HMAC-SHA256 of "<t>.<body>" keyed with the route's secret>`.
 */
export async function signature(secret: string, body: string, unixSeconds: number): Promise<string> {
  const encoder = new TextEncoder();
  const key = await crypto.subtle.importKey("raw", encoder.encode(secret), { name: "HMAC", hash: "SHA-256" }, false, [
    "sign",
  ]);
  const mac = await crypto.subtle.sign("HMAC", key, encoder.encode(`${unixSeconds}.${body}`));
  return `t=${unixSeconds},v1=${hex(mac)}`;
}

export async function secretsMatch(left: string, right: string): Promise<boolean> {
  const encoder = new TextEncoder();
  const [leftDigest, rightDigest] = await Promise.all([
    crypto.subtle.digest("SHA-256", encoder.encode(left)),
    crypto.subtle.digest("SHA-256", encoder.encode(right)),
  ]);
  return crypto.subtle.timingSafeEqual(leftDigest, rightDigest);
}

type Json = Record<string, unknown>;

function object(value: unknown): Json {
  return value !== null && typeof value === "object" && !Array.isArray(value) ? (value as Json) : {};
}

function mailbox(recipient: unknown): string {
  const address = object(object(recipient).emailAddress);
  const name = typeof address.name === "string" ? address.name : "";
  const email = typeof address.address === "string" ? address.address : "";
  return name && email && name !== email ? `${name} <${email}>` : email || name;
}

function mailboxes(recipients: unknown): string {
  return Array.isArray(recipients) ? recipients.map(mailbox).join("; ") : "";
}

/**
 * A mail message in the shape `m365 mail read` prints, with two differences that keep an
 * event readable: the body is plain text whose links are unwrapped from Outlook safelinks,
 * and a preview of it comes first, so a receiver that shows only the start still shows it.
 */
export function mailData(message: Json, attachments: Json[]): Json {
  const body = object(message.body);
  const text = typeof body.content === "string" ? plainText(body.content, body.contentType) : null;
  return {
    preview: text === null ? null : preview(text),
    id: message.id ?? null,
    conversation_id: message.conversationId ?? null,
    subject: message.subject ?? null,
    from: mailbox(message.from),
    to: mailboxes(message.toRecipients),
    cc: mailboxes(message.ccRecipients),
    bcc: mailboxes(message.bccRecipients),
    reply_to: mailboxes(message.replyTo),
    sent: message.sentDateTime ?? null,
    received: message.receivedDateTime ?? null,
    is_read: message.isRead ?? null,
    is_draft: message.isDraft ?? null,
    importance: message.importance ?? null,
    web_link: message.webLink ?? null,
    attachments: attachments.map((attachment) => ({
      name: attachment.name ?? null,
      content_type: attachment.contentType ?? null,
      size: attachment.size ?? null,
      inline: attachment.isInline ?? null,
    })),
    body_type: text === null ? (body.contentType ?? null) : "text",
    body: text,
  };
}

function threadType(conversation: Json): unknown {
  const thread = object(conversation.threadProperties);
  return thread.productThreadType || thread.threadType || conversation.type || null;
}

/** A Teams message in the shape `m365 teams messages` prints, with the chat it belongs to. */
export function teamsData(conversation: Json, message: Json): Json {
  const properties = object(message.properties);
  const sender = message.imdisplayname || message.fromDisplayNameInToken || null;
  return {
    chat: {
      name: object(conversation.threadProperties).topic || sender || conversation.id || null,
      id: conversation.id ?? null,
      type: threadType(conversation),
    },
    id: message.id ?? null,
    sender,
    sender_id: message.from ?? null,
    timestamp: message.originalarrivaltime || message.composetime || null,
    type: message.messagetype ?? null,
    reply_to: message.rootMessageId ?? null,
    importance: properties.importance ?? null,
    subject: properties.subject ?? null,
    content: message.content ?? null,
  };
}

export function numericId(value: unknown): number | undefined {
  const id = typeof value === "string" ? Number(value) : value;
  return typeof id === "number" && Number.isSafeInteger(id) ? id : undefined;
}

const SELF_CHAT_ID = "48:notes";

/** Chats and channels are watched; Teams' internal activity streams are not, except notes to self. */
export function isWatchedConversation(conversation: Json): boolean {
  const id = typeof conversation.id === "string" ? conversation.id : "";
  return id === SELF_CHAT_ID || id.startsWith("19:");
}

/**
 * A message someone wrote, as opposed to membership changes, call events, deletions, and the
 * account's own messages. Notes to self are the exception: there the account is the only author.
 */
export function isNewMessageForAccount(conversation: Json, message: Json, senderId: string): boolean {
  const type = typeof message.messagetype === "string" ? message.messagetype : "";
  if (type !== "Text" && !type.startsWith("RichText")) return false;
  if (object(message.properties).deletetime) return false;
  const fromSelf = typeof message.from === "string" && message.from.endsWith(`/${senderId}`);
  return !fromSelf || conversation.id === SELF_CHAT_ID;
}
