import { plainText, preview } from "./mailText";

export type Kind = "mail" | "teams";

export function isKind(value: string): value is Kind {
  return value === "mail" || value === "teams";
}

/** An alert tells an account's webhook that forwarding for that account broke or resumed. */
export type EventKind = Kind | "alert";

/** What a webhook receives for each new item. */
export interface PushEvent {
  /** Stable for an item, so a receiver can ignore a repeated delivery. */
  id: string;
  kind: EventKind;
  account: string;
  /** When the Worker first saw the item. */
  created: string;
  test?: true;
  data: Record<string, unknown>;
}

export function hex(bytes: ArrayBuffer | Uint8Array): string {
  return [...new Uint8Array(bytes)].map((byte) => byte.toString(16).padStart(2, "0")).join("");
}

export async function eventId(account: string, kind: EventKind, itemId: string): Promise<string> {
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
  const thread = object(conversation.threadProperties);
  const sender = message.imdisplayname || message.fromDisplayNameInToken || null;
  return {
    chat: {
      name: thread.topic || thread.spaceThreadTopic || sender || conversation.id || null,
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
  return !isFromAccount(message, senderId) || conversation.id === SELF_CHAT_ID;
}

/** The sender's Teams ID: `8:…` for a person, `28:…` for an app or bot. */
function senderOf(message: Json): string {
  return typeof message.from === "string" ? (message.from.split("/").pop() ?? "") : "";
}

export function isFromAccount(message: Json, senderId: string): boolean {
  return senderOf(message) === senderId;
}

/** A chat between two people, or the account's notes to self. */
export function isDirectChat(conversation: Json): boolean {
  const id = typeof conversation.id === "string" ? conversation.id : "";
  return id === SELF_CHAT_ID || id.endsWith("@unq.gbl.spaces") || threadType(conversation) === "OneToOneChat";
}

function mentionsIn(message: Json): Json[] {
  const listed = object(message.properties).mentions;
  let mentions: unknown = listed;
  if (typeof listed === "string") {
    try {
      mentions = JSON.parse(listed);
    } catch {
      return [];
    }
  }
  return Array.isArray(mentions) ? mentions.map(object) : [];
}

/** Whether a message @mentions the account itself. */
export function mentionsAccount(message: Json, senderId: string): boolean {
  const own = senderId.toLowerCase();
  return mentionsIn(message).some((mention) => String(mention.mri).toLowerCase() === own);
}

/**
 * Whether a message @mentions a group instead of a person: everyone in a chat, a channel, a
 * team, or a tag. The account sees the message, so it is in that chat, channel or team. Who
 * a tag covers is not known here, so a tag counts as if it covered the account.
 */
export function mentionsGroup(message: Json): boolean {
  return mentionsIn(message).some(
    (mention) => typeof mention.mentionType === "string" && mention.mentionType.toLowerCase() !== "person",
  );
}

/** The message that started the thread a message belongs to; a message outside a thread starts its own. */
export function threadOf(message: Json): string {
  const linked = /;messageid=(\d+)/.exec(typeof message.conversationLink === "string" ? message.conversationLink : "");
  return String(message.rootMessageId || linked?.[1] || message.id);
}

/**
 * Why a message is not worth waking its receiver for, or undefined when it is: a message a
 * person wrote in a direct chat, one that mentions the account or a group, or one in a
 * thread the account wrote in.
 */
export function teamsSkipReason(
  conversation: Json,
  message: Json,
  senderId: string,
  inAccountsThread: boolean,
): string | undefined {
  if (!senderOf(message).startsWith("8:")) return "sent by an app or bot";
  if (isDirectChat(conversation) || inAccountsThread) return undefined;
  if (mentionsAccount(message, senderId) || mentionsGroup(message)) return undefined;
  return "does not mention the account or a group and is not in a thread it wrote in";
}

/** What an alert event carries. The preview comes first, as it does for mail. */
export function signInAlert(
  account: string,
  alert: "sign_in_failed" | "sign_in_restored",
  since: number,
  subscribed: string[],
  error?: string,
): Json {
  const resubscribe = `m365 push subscribe --account ${account} --kind ${subscribed.join(",") || "mail"}`;
  if (alert === "sign_in_restored") {
    return {
      preview: `m365 push can sign in to ${account} again. What arrived meanwhile is being forwarded now.`,
      alert,
      failed_since: new Date(since).toISOString(),
      affected: subscribed,
    };
  }
  return {
    preview:
      `m365 push can no longer sign in to ${account}, so nothing new from it is being forwarded. ` +
      `Its owner has to run \`m365 login\` for that account, then \`${resubscribe}\`.`,
    alert,
    failed_since: new Date(since).toISOString(),
    affected: subscribed,
    error: error ?? null,
    fix: ["m365 login", resubscribe],
  };
}

export function skipRule(value: string): string | undefined {
  const rule = value.trim().toLowerCase();
  if (!rule || rule.length > 320 || /[\u0000-\u001f\u007f]/.test(rule)) return undefined;
  return rule;
}

export function skipRuleMatches(rule: string, sender: string): boolean {
  const value = sender.trim().toLowerCase();
  if (!value) return false;
  if (rule.includes("*")) {
    const literals = rule.split("*").map((part) => part.replace(/[.+?^${}()|[\]\\]/g, "\\$&"));
    return new RegExp(`^${literals.join(".*")}$`, "s").test(value);
  }
  if (value === rule) return true;
  if (rule.slice(1).includes("@")) return false;
  const domain = rule.replace(/^@/, "");
  const host = value.includes("@") ? value.slice(value.lastIndexOf("@") + 1) : "";
  return host === domain || host.endsWith(`.${domain}`);
}

export function addressOf(mailbox: unknown): string {
  const text = typeof mailbox === "string" ? mailbox.trim() : "";
  return /<([^<>]+)>$/.exec(text)?.[1] ?? text;
}

export function sendersOf(kind: Kind, data: Json): string[] {
  if (kind === "mail") return [addressOf(data.from)];
  const id = typeof data.sender_id === "string" ? (data.sender_id.split("/").pop() ?? "") : "";
  return [typeof data.sender === "string" ? data.sender : "", id];
}
