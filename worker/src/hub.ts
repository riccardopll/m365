import { DurableObject } from "cloudflare:workers";

import {
  addressOf,
  type EventKind,
  eventId,
  hex,
  isDirectChat,
  isFromAccount,
  isKind,
  isNewMessageForAccount,
  isWatchedConversation,
  type Kind,
  mailData,
  numericId,
  type PushEvent,
  secretsMatch,
  sendersOf,
  signature,
  signInAlert,
  skipRule,
  skipRuleMatches,
  teamsData,
  teamsSkipReason,
  threadOf,
} from "./events";
import {
  describe,
  endpoints,
  graph,
  MicrosoftError,
  needsNewSignIn,
  renewGraphToken,
  renewTeamsAccess,
  type TeamsAccess,
  teamsMessaging,
  TeamsSignInError,
} from "./microsoft";

const MINUTE = 60_000;
const HOUR = 60 * MINUTE;
/** Under Graph's limit for mail subscriptions; the Worker renews well before it runs out. */
const MAIL_SUBSCRIPTION_LIFETIME = 70 * HOUR;
const RENEW_WHEN_REMAINING = 24 * HOUR;
const RETRY_AFTER_ERROR = 5 * MINUTE;
const TOKEN_MARGIN = 5 * MINUTE;
const WEBHOOK_TIMEOUT = 15_000;
/** Waits between delivery attempts; after the last one the event is dropped. */
const DELIVERY_RETRIES = [1, 5, 15, 60, 180, 360, 720].map((minutes) => minutes * MINUTE);
// Small batches keep one run within the Workers limit on outgoing requests; a run that
// leaves work behind is followed by another.
const DELIVERIES_PER_RUN = 8;
const CONVERSATIONS_PER_POLL = 8;
const CATCH_UP_PAGE = 50;
const CATCH_UP_PAGES = 10;
const DELIVERIES_KEPT = 400;
const REFUSAL_EXCERPT = 300;
const SEEN_KEPT = 14 * 24 * HOUR;
const THREADS_KEPT = 90 * 24 * HOUR;
const PRUNE_INTERVAL = HOUR;
const SKIPPED_SHOWN = 20;
/** A sign-in that keeps failing and recovering must not wake a receiver over and over. */
const ALERTS_PER_DAY = 6;

const MESSAGE_FIELDS =
  "id,conversationId,subject,from,toRecipients,ccRecipients,bccRecipients,replyTo," +
  "sentDateTime,receivedDateTime,isRead,isDraft,importance,hasAttachments,webLink,body";

const SCHEMA = `
  CREATE TABLE IF NOT EXISTS accounts (
    account TEXT PRIMARY KEY,
    tenant TEXT NOT NULL,
    client_id TEXT NOT NULL,
    refresh_token TEXT NOT NULL,
    display_name TEXT NOT NULL DEFAULT '',
    graph_token TEXT,
    graph_expires INTEGER NOT NULL DEFAULT 0,
    skype_token TEXT,
    skype_expires INTEGER NOT NULL DEFAULT 0,
    sender_id TEXT,
    message_host TEXT
  );
  CREATE TABLE IF NOT EXISTS routes (
    account TEXT NOT NULL,
    kind TEXT NOT NULL,
    url TEXT NOT NULL,
    secret TEXT NOT NULL,
    PRIMARY KEY (account, kind)
  );
  CREATE TABLE IF NOT EXISTS subscriptions (
    account TEXT NOT NULL,
    kind TEXT NOT NULL,
    folder_id TEXT,
    watching TEXT NOT NULL,
    graph_id TEXT,
    client_state TEXT,
    expires INTEGER NOT NULL DEFAULT 0,
    cursor TEXT,
    needs_renewal INTEGER NOT NULL DEFAULT 0,
    needs_catch_up INTEGER NOT NULL DEFAULT 0,
    last_ok INTEGER,
    last_error TEXT,
    retry_at INTEGER NOT NULL DEFAULT 0,
    PRIMARY KEY (account, kind)
  );
  CREATE TABLE IF NOT EXISTS outbox (
    seq INTEGER PRIMARY KEY AUTOINCREMENT,
    account TEXT NOT NULL,
    kind TEXT NOT NULL,
    item_id TEXT NOT NULL,
    data TEXT,
    created INTEGER NOT NULL,
    attempts INTEGER NOT NULL DEFAULT 0,
    next_attempt INTEGER NOT NULL DEFAULT 0
  );
  CREATE TABLE IF NOT EXISTS seen (
    account TEXT NOT NULL,
    kind TEXT NOT NULL,
    item_id TEXT NOT NULL,
    at INTEGER NOT NULL,
    PRIMARY KEY (account, kind, item_id)
  );
  CREATE TABLE IF NOT EXISTS deliveries (
    seq INTEGER PRIMARY KEY AUTOINCREMENT,
    at INTEGER NOT NULL,
    account TEXT NOT NULL,
    kind TEXT NOT NULL,
    event_id TEXT NOT NULL,
    outcome TEXT NOT NULL,
    detail TEXT NOT NULL
  );
  CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT NOT NULL);
  CREATE TABLE IF NOT EXISTS threads (
    account TEXT NOT NULL,
    conversation TEXT NOT NULL,
    root TEXT NOT NULL,
    at INTEGER NOT NULL,
    PRIMARY KEY (account, conversation, root)
  );
  CREATE TABLE IF NOT EXISTS sign_in_failures (
    account TEXT NOT NULL,
    resource TEXT NOT NULL,
    since INTEGER NOT NULL,
    error TEXT NOT NULL,
    PRIMARY KEY (account, resource)
  );
  CREATE TABLE IF NOT EXISTS skip_rules (
    account TEXT NOT NULL,
    kind TEXT NOT NULL,
    rule TEXT NOT NULL,
    created INTEGER NOT NULL,
    PRIMARY KEY (account, kind, rule)
  );
`;

/** The two credentials a sign-in is renewed into; Microsoft can refuse either one. */
type Resource = "graph" | "teams";

const TEAMS_UNFILTERED = "all chats and channels";
const TEAMS_FILTERED = "direct chats, mentions of the account or of a group, and threads it wrote in";

type Json = Record<string, unknown>;

type AccountRow = {
  account: string;
  tenant: string;
  client_id: string;
  refresh_token: string;
  display_name: string;
  graph_token: string | null;
  graph_expires: number;
  skype_token: string | null;
  skype_expires: number;
  sender_id: string | null;
  message_host: string | null;
};

type RouteRow = { account: string; kind: Kind; url: string; secret: string };

type SkipRuleRow = { account: string; kind: Kind; rule: string; created: number };

type SubscriptionRow = {
  account: string;
  kind: Kind;
  folder_id: string | null;
  watching: string;
  graph_id: string | null;
  client_state: string | null;
  expires: number;
  cursor: string | null;
  needs_renewal: number;
  needs_catch_up: number;
  last_ok: number | null;
  last_error: string | null;
  retry_at: number;
};

type OutboxRow = {
  seq: number;
  account: string;
  kind: EventKind;
  item_id: string;
  data: string | null;
  created: number;
  attempts: number;
};

type WebhookAnswer = { accepted: boolean; summary: string };

/** Which message each Teams conversation was last seen at. */
type TeamsCursor = { since: number; seen: Record<string, number> };

class Refusal extends Error {
  constructor(
    message: string,
    readonly status = 400,
  ) {
    super(message);
  }
}

function json(body: unknown, status = 200): Response {
  return Response.json(body, { status });
}

function iso(milliseconds: number | null): string | null {
  return milliseconds ? new Date(milliseconds).toISOString() : null;
}

function text(body: Json, key: string): string {
  const value = body[key];
  return typeof value === "string" ? value.trim() : "";
}

function objects(value: unknown): Json[] {
  return Array.isArray(value) ? value.filter((each): each is Json => each !== null && typeof each === "object") : [];
}

/** When Graph says a subscription ends; it may grant less time than was asked for. */
function grantedExpiry(subscription: Json, requested: number): number {
  const granted = Date.parse(String(subscription.expirationDateTime));
  return Number.isNaN(granted) ? requested : granted;
}

function skippedDetail(kind: EventKind, data: Json): string {
  if (kind === "mail") return `${String(data.from || "unknown sender")}: ${String(data.subject ?? "")}`;
  return `${String(data.sender ?? "someone")} in ${String((data.chat as Json | undefined)?.name ?? "a chat")}`;
}

function randomSecret(): string {
  return hex(crypto.getRandomValues(new Uint8Array(24)));
}

/**
 * Holds the routes, the accounts' sign-ins, and the outbox, and does all the work: it keeps
 * the Graph subscriptions alive, polls Teams, and delivers events to the webhooks.
 */
export class Hub extends DurableObject<Env> {
  private readonly sql = this.ctx.storage.sql;
  private readonly urls = endpoints(this.env);
  private queue: Promise<unknown> = Promise.resolve();
  private pruneDue = 0;

  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    this.sql.exec(SCHEMA);
    const logged = this.sql.exec<{ name: string }>("PRAGMA table_info(deliveries)").toArray();
    if (!logged.some((column) => column.name === "rule")) this.sql.exec("ALTER TABLE deliveries ADD COLUMN rule TEXT");
  }

  /** Runs tasks that talk to Microsoft or the webhooks one at a time. */
  private exclusive<T>(task: () => Promise<T>): Promise<T> {
    const run = this.queue.then(task);
    this.queue = run.catch(() => undefined);
    return run;
  }

  /** The every-minute schedule: renew what is due, poll Teams, and deliver. */
  async tick(): Promise<void> {
    await this.exclusive(async () => {
      await this.maintainMailSubscriptions(false);
      await this.pollTeams();
      await this.deliverDue();
      this.prune();
    });
  }

  /** Runs right after a notification arrives. */
  override async alarm(): Promise<void> {
    await this.exclusive(async () => {
      await this.maintainMailSubscriptions(false);
      await this.deliverDue();
    });
  }

  override async fetch(request: Request): Promise<Response> {
    const url = new URL(request.url);
    try {
      const segments = url.pathname.split("/").filter(Boolean).map(decodeURIComponent);
      if (segments[0] === "graph") {
        return await this.receive(await request.json(), segments[1] === "lifecycle");
      }
      const body: Json = request.method === "PUT" || request.method === "POST" ? await request.json() : {};
      return await this.administer(request.method, segments.slice(1), body, url.origin);
    } catch (error) {
      if (error instanceof Refusal) return json({ error: error.message }, error.status);
      if (error instanceof MicrosoftError) return json({ error: error.message }, 502);
      if (error instanceof SyntaxError || error instanceof URIError) {
        return json({ error: "The request is malformed." }, 400);
      }
      throw error;
    }
  }

  // Microsoft Graph notifications

  private async receive(payload: unknown, lifecycle: boolean): Promise<Response> {
    const subscriptions = this.sql
      .exec<SubscriptionRow>("SELECT * FROM subscriptions WHERE kind = 'mail' AND client_state IS NOT NULL")
      .toArray();
    for (const notification of objects((payload as Json | null)?.value)) {
      const subscription = await this.subscriptionFor(subscriptions, notification.clientState);
      if (!subscription) continue;
      const event = notification.lifecycleEvent;
      if (lifecycle || typeof event === "string") {
        this.noteLifecycleEvent(subscription, event);
        continue;
      }
      const itemId = (notification.resourceData as Json | undefined)?.id;
      if (typeof itemId === "string" && itemId) this.enqueue(subscription.account, "mail", itemId, null);
    }
    await this.ctx.storage.setAlarm(Date.now());
    return new Response(null, { status: 202 });
  }

  /** The subscription whose secret client state a notification carries, if any. */
  private async subscriptionFor(
    subscriptions: SubscriptionRow[],
    clientState: unknown,
  ): Promise<SubscriptionRow | undefined> {
    if (typeof clientState !== "string") return undefined;
    for (const subscription of subscriptions) {
      if (await secretsMatch(subscription.client_state ?? "", clientState)) return subscription;
    }
    return undefined;
  }

  private noteLifecycleEvent(subscription: SubscriptionRow, event: unknown): void {
    const change =
      event === "subscriptionRemoved"
        ? "graph_id = NULL, needs_catch_up = 1"
        : event === "missed"
          ? "needs_catch_up = 1"
          : "needs_renewal = 1";
    this.sql.exec(
      `UPDATE subscriptions SET ${change}, retry_at = 0 WHERE account = ? AND kind = 'mail'`,
      subscription.account,
    );
  }

  /** Queues an item for delivery unless it was already queued or delivered. */
  private enqueue(account: string, kind: EventKind, itemId: string, data: Json | null): void {
    const now = Date.now();
    const fresh = this.sql.exec(
      "INSERT OR IGNORE INTO seen (account, kind, item_id, at) VALUES (?, ?, ?, ?)",
      account,
      kind,
      itemId,
      now,
    ).rowsWritten;
    if (!fresh) return;
    this.sql.exec(
      "INSERT INTO outbox (account, kind, item_id, data, created) VALUES (?, ?, ?, ?, ?)",
      account,
      kind,
      itemId,
      data && JSON.stringify(data),
      now,
    );
    // Delivery starts right away instead of waiting for the next scheduled run.
    void this.ctx.storage.setAlarm(now);
  }

  // Sign-ins

  private account(account: string): AccountRow {
    const row = this.sql.exec<AccountRow>("SELECT * FROM accounts WHERE account = ?", account).toArray()[0];
    if (!row) throw new Refusal(`The Worker holds no sign-in for ${account}. Run \`m365 push subscribe\`.`, 409);
    return row;
  }

  private signIn(row: AccountRow) {
    return { tenant: row.tenant, clientId: row.client_id, refreshToken: row.refresh_token };
  }

  private async graphToken(account: string, forceRenewal = false): Promise<string> {
    const row = this.account(account);
    if (!forceRenewal && row.graph_token && row.graph_expires - Date.now() > TOKEN_MARGIN) return row.graph_token;
    const tokens = await this.renewing(account, "graph", () => renewGraphToken(this.urls, this.signIn(row)));
    this.sql.exec(
      "UPDATE accounts SET refresh_token = ?, graph_token = ?, graph_expires = ? WHERE account = ?",
      tokens.refreshToken,
      tokens.accessToken,
      tokens.expiresAt,
      account,
    );
    return tokens.accessToken;
  }

  /** Runs a renewal and keeps track of whether Microsoft still accepts the account's sign-in. */
  private async renewing<T>(account: string, resource: Resource, renewal: () => Promise<T>): Promise<T> {
    let renewed: T;
    try {
      renewed = await renewal();
    } catch (error) {
      if (needsNewSignIn(error)) this.signInFailed(account, resource, error.message);
      throw error;
    }
    this.signInWorks(account, resource);
    return renewed;
  }

  /** Alerts the account's webhooks the first time Microsoft refuses its sign-in. */
  private signInFailed(account: string, resource: Resource, error: string): void {
    const since = Date.now();
    const alreadyFailing = this.sql.exec("SELECT 1 FROM sign_in_failures WHERE account = ?", account).toArray().length > 0;
    this.sql.exec(
      "INSERT OR IGNORE INTO sign_in_failures (account, resource, since, error) VALUES (?, ?, ?, ?)",
      account,
      resource,
      since,
      error,
    );
    if (!alreadyFailing) this.alert(account, "sign_in_failed", since, error);
  }

  /** Alerts the account's webhooks once every credential that had failed works again. */
  private signInWorks(account: string, resource: Resource): void {
    const failures = this.sql
      .exec<{ resource: string; since: number }>("SELECT resource, since FROM sign_in_failures WHERE account = ?", account)
      .toArray();
    if (!failures.some((failure) => failure.resource === resource)) return;
    this.sql.exec("DELETE FROM sign_in_failures WHERE account = ? AND resource = ?", account, resource);
    // Mail that waited for the sign-in is due again.
    void this.ctx.storage.setAlarm(Date.now());
    if (failures.length === 1) this.alert(account, "sign_in_restored", Math.min(...failures.map((failure) => failure.since)));
  }

  /** Queues an alert for each webhook the account's items go to. */
  private alert(account: string, alert: "sign_in_failed" | "sign_in_restored", since: number, error?: string): void {
    const subscribed = this.sql
      .exec<{ kind: string }>("SELECT kind FROM subscriptions WHERE account = ? ORDER BY kind", account)
      .toArray()
      .map((subscription) => subscription.kind);
    const routes = this.sql.exec<RouteRow>("SELECT * FROM routes WHERE account = ? ORDER BY kind", account).toArray();
    const today = this.sql
      .exec<{ sent: number }>(
        "SELECT COUNT(*) AS sent FROM seen WHERE account = ? AND kind = 'alert' AND at > ?",
        account,
        Date.now() - 24 * HOUR,
      )
      .one().sent;
    if (today >= ALERTS_PER_DAY) {
      return this.log(account, "alert", alert, "dropped", `not sent: ${ALERTS_PER_DAY} alerts already went out in the last day`);
    }
    const told = new Set<string>();
    for (const route of routes) {
      if (told.has(route.url)) continue;
      told.add(route.url);
      // The item names the route whose webhook and secret the alert is sent with.
      this.enqueue(account, "alert", `${route.kind}/${alert}/${since}`, signInAlert(account, alert, since, subscribed, error));
    }
  }

  /** Calls Graph for an account, renewing its token once if Graph rejects it. */
  private async graph(account: string, path: string, request?: Parameters<typeof graph>[3]): Promise<Json> {
    try {
      return await graph(this.urls, await this.graphToken(account), path, request);
    } catch (error) {
      if (!(error instanceof MicrosoftError) || error.status !== 401) throw error;
      return graph(this.urls, await this.graphToken(account, true), path, request);
    }
  }

  private async teamsAccess(account: string, forceRenewal = false): Promise<TeamsAccess> {
    const row = this.account(account);
    const usable = row.skype_expires - Date.now() > TOKEN_MARGIN;
    if (!forceRenewal && usable && row.skype_token && row.sender_id && row.message_host) {
      return {
        skypeToken: row.skype_token,
        expiresAt: row.skype_expires,
        senderId: row.sender_id,
        messageHost: row.message_host,
        refreshToken: row.refresh_token,
      };
    }
    try {
      const access = await this.renewing(account, "teams", () => renewTeamsAccess(this.urls, this.signIn(row)));
      this.sql.exec(
        `UPDATE accounts SET refresh_token = ?, skype_token = ?, skype_expires = ?, sender_id = ?, message_host = ?
         WHERE account = ?`,
        access.refreshToken,
        access.skypeToken,
        access.expiresAt,
        access.senderId,
        access.messageHost,
        account,
      );
      return access;
    } catch (error) {
      if (error instanceof TeamsSignInError) {
        this.sql.exec("UPDATE accounts SET refresh_token = ? WHERE account = ?", error.refreshToken, account);
      }
      throw error;
    }
  }

  /** Calls Teams for an account, renewing its token once if Teams rejects it. */
  private async teams(account: string, path: string): Promise<Json> {
    const access = await this.teamsAccess(account);
    try {
      return await teamsMessaging(access, path);
    } catch (error) {
      if (!(error instanceof MicrosoftError) || error.status !== 401) throw error;
      return teamsMessaging(await this.teamsAccess(account, true), path);
    }
  }

  // Mail subscriptions

  private subscription(account: string, kind: Kind): SubscriptionRow | undefined {
    return this.sql
      .exec<SubscriptionRow>("SELECT * FROM subscriptions WHERE account = ? AND kind = ?", account, kind)
      .toArray()[0];
  }

  private setting(key: string): string | undefined {
    return this.sql.exec<{ value: string }>("SELECT value FROM settings WHERE key = ?", key).toArray()[0]?.value;
  }

  private async createMailSubscription(subscription: SubscriptionRow): Promise<void> {
    const origin = this.setting("origin");
    if (!origin) throw new Refusal("The Worker does not know its own address yet. Run `m365 push subscribe`.", 409);
    // The client state is saved first, so a notification that arrives before Graph's
    // response is already recognized.
    const clientState = randomSecret();
    this.sql.exec(
      "UPDATE subscriptions SET client_state = ?, graph_id = NULL WHERE account = ? AND kind = 'mail'",
      clientState,
      subscription.account,
    );
    const expires = Date.now() + MAIL_SUBSCRIPTION_LIFETIME;
    const created = await this.graph(subscription.account, "/subscriptions", {
      method: "POST",
      body: {
        changeType: "created",
        resource: `me/mailFolders('${subscription.folder_id}')/messages`,
        notificationUrl: `${origin}/graph/notifications`,
        lifecycleNotificationUrl: `${origin}/graph/lifecycle`,
        expirationDateTime: new Date(expires).toISOString(),
        clientState,
      },
    });
    if (typeof created.id !== "string" || !created.id) {
      throw new MicrosoftError("Microsoft Graph created a subscription but returned no ID for it.", 502);
    }
    this.sql.exec(
      "UPDATE subscriptions SET graph_id = ?, expires = ?, needs_renewal = 0 WHERE account = ? AND kind = 'mail'",
      created.id,
      grantedExpiry(created, expires),
      subscription.account,
    );
  }

  /** Extends a subscription, or replaces it when Graph no longer has it. */
  private async renewMailSubscription(subscription: SubscriptionRow): Promise<void> {
    const expires = Date.now() + MAIL_SUBSCRIPTION_LIFETIME;
    let renewed: Json;
    try {
      renewed = await this.graph(
        subscription.account,
        `/subscriptions/${encodeURIComponent(subscription.graph_id ?? "")}`,
        { method: "PATCH", body: { expirationDateTime: new Date(expires).toISOString() } },
      );
    } catch (error) {
      if (!(error instanceof MicrosoftError) || error.status !== 404) throw error;
      await this.createMailSubscription(subscription);
      await this.catchUp(subscription);
      return;
    }
    this.sql.exec(
      "UPDATE subscriptions SET expires = ?, needs_renewal = 0 WHERE account = ? AND kind = 'mail'",
      grantedExpiry(renewed, expires),
      subscription.account,
    );
  }

  /** Queues the mail that arrived while no subscription was reporting it. */
  private async catchUp(subscription: SubscriptionRow): Promise<void> {
    const since = this.subscription(subscription.account, "mail")?.cursor;
    if (!since) return;
    this.setNeedsCatchUp(subscription.account, true);
    let last: unknown;
    let complete = false;
    for (let page = 0; page < CATCH_UP_PAGES && !complete; page++) {
      const listing = await this.graph(
        subscription.account,
        `/me/mailFolders/${encodeURIComponent(subscription.folder_id ?? "")}/messages`,
        {
          query: {
            $select: "id,receivedDateTime",
            $filter: `receivedDateTime gt ${since}`,
            $orderby: "receivedDateTime asc",
            $top: String(CATCH_UP_PAGE),
            $skip: String(page * CATCH_UP_PAGE),
          },
        },
      );
      for (const message of objects(listing.value)) {
        if (typeof message.id === "string") this.enqueue(subscription.account, "mail", message.id, null);
        last = message.receivedDateTime;
      }
      complete = !listing["@odata.nextLink"];
    }
    this.advanceMailCursor(subscription.account, last);
    if (complete) this.setNeedsCatchUp(subscription.account, false);
  }

  private setNeedsCatchUp(account: string, needed: boolean): void {
    this.sql.exec("UPDATE subscriptions SET needs_catch_up = ? WHERE account = ? AND kind = 'mail'", Number(needed), account);
  }

  private advanceMailCursor(account: string, received: unknown): void {
    if (typeof received !== "string" || !/^\d{4}-\d\d-\d\dT[\d:.]+Z$/.test(received)) return;
    this.sql.exec(
      "UPDATE subscriptions SET cursor = ? WHERE account = ? AND kind = 'mail' AND (cursor IS NULL OR cursor < ?)",
      received,
      account,
      received,
    );
  }

  private recordOutcome(subscription: SubscriptionRow, error?: unknown): void {
    if (error === undefined) {
      this.sql.exec(
        "UPDATE subscriptions SET last_ok = ?, last_error = NULL, retry_at = 0 WHERE account = ? AND kind = ?",
        Date.now(),
        subscription.account,
        subscription.kind,
      );
      return;
    }
    this.sql.exec(
      "UPDATE subscriptions SET last_error = ?, retry_at = ? WHERE account = ? AND kind = ?",
      describe(error),
      Date.now() + RETRY_AFTER_ERROR,
      subscription.account,
      subscription.kind,
    );
  }

  private async maintainMailSubscriptions(renewAll: boolean): Promise<void> {
    const subscriptions = this.sql.exec<SubscriptionRow>("SELECT * FROM subscriptions WHERE kind = 'mail'").toArray();
    for (const subscription of subscriptions) {
      const now = Date.now();
      const renewalDue = subscription.needs_renewal || subscription.expires - now < RENEW_WHEN_REMAINING;
      const due = !subscription.graph_id || renewalDue || subscription.needs_catch_up;
      if (!renewAll && (!due || subscription.retry_at > now)) continue;
      try {
        if (!subscription.graph_id) {
          await this.createMailSubscription(subscription);
          await this.catchUp(subscription);
        } else {
          if (renewAll || renewalDue) await this.renewMailSubscription(subscription);
          if (subscription.needs_catch_up) await this.catchUp(subscription);
        }
        this.recordOutcome(subscription);
      } catch (error) {
        this.recordOutcome(subscription, error);
      }
    }
  }

  // Teams

  private async pollTeams(): Promise<void> {
    const subscriptions = this.sql
      .exec<SubscriptionRow>("SELECT * FROM subscriptions WHERE kind = 'teams' AND retry_at <= ?", Date.now())
      .toArray();
    for (const subscription of subscriptions) {
      try {
        await this.pollTeamsAccount(subscription);
        this.recordOutcome(subscription);
      } catch (error) {
        this.recordOutcome(subscription, error);
      }
    }
  }

  private async pollTeamsAccount(subscription: SubscriptionRow): Promise<void> {
    const { account } = subscription;
    const access = await this.teamsAccess(account);
    const listing = await this.teams(account, "/v1/users/ME/conversations?view=msnp24Equivalent&pageSize=200");
    const conversations = objects(listing.conversations).filter(isWatchedConversation);
    const latest = (conversation: Json) => numericId((conversation.lastMessage as Json | undefined)?.id) ?? 0;
    if (!subscription.cursor) {
      // Only messages that arrive after subscribing are pushed.
      this.saveTeamsCursor(account, { since: Math.max(0, ...conversations.map(latest)), seen: {} });
      return;
    }
    const cursor = JSON.parse(subscription.cursor) as TeamsCursor;
    const filtered = !this.isUnfiltered(account);
    const changed = conversations
      .filter((conversation) => latest(conversation) > (cursor.seen[String(conversation.id)] ?? cursor.since))
      .slice(0, CONVERSATIONS_PER_POLL);
    for (const conversation of changed) {
      const id = String(conversation.id);
      const known = cursor.seen[id] ?? cursor.since;
      const page = await this.teams(
        account,
        `/v1/users/ME/conversations/${encodeURIComponent(id)}/messages?pageSize=50&view=msnp24Equivalent`,
      );
      const messages = objects(page.messages);
      if (filtered) this.rememberAccountsThreads(account, conversation, messages, access.senderId);
      const fresh = messages
        .filter((message) => (numericId(message.id) ?? 0) > known)
        .sort((left, right) => (numericId(left.id) ?? 0) - (numericId(right.id) ?? 0));
      for (const message of fresh) {
        if (!isNewMessageForAccount(conversation, message, access.senderId)) continue;
        const itemId = `${id}/${String(message.id)}`;
        const data = teamsData(conversation, message);
        const skipped =
          filtered && teamsSkipReason(conversation, message, access.senderId, this.isAccountsThread(account, id, message));
        if (skipped) {
          const detail = `${skippedDetail("teams", data)}: ${skipped}`;
          this.log(account, "teams", await eventId(account, "teams", itemId), "skipped", detail);
          continue;
        }
        this.enqueue(account, "teams", itemId, data);
      }
      cursor.seen[id] = Math.max(latest(conversation), ...fresh.map((message) => numericId(message.id) ?? 0));
      this.saveTeamsCursor(account, cursor);
    }
  }

  private isUnfiltered(account: string): boolean {
    return this.setting(`teams_unfiltered:${account}`) !== undefined;
  }

  /** Remembers the threads the account wrote in, so later replies there count. */
  private rememberAccountsThreads(account: string, conversation: Json, messages: Json[], senderId: string): void {
    if (isDirectChat(conversation)) return;
    for (const message of messages) {
      if (!isFromAccount(message, senderId)) continue;
      this.sql.exec(
        "INSERT OR REPLACE INTO threads (account, conversation, root, at) VALUES (?, ?, ?, ?)",
        account,
        String(conversation.id),
        threadOf(message),
        Date.now(),
      );
    }
  }

  private isAccountsThread(account: string, conversation: string, message: Json): boolean {
    return (
      this.sql
        .exec("SELECT 1 FROM threads WHERE account = ? AND conversation = ? AND root = ?", account, conversation, threadOf(message))
        .toArray().length > 0
    );
  }

  private saveTeamsCursor(account: string, cursor: TeamsCursor): void {
    this.sql.exec(
      "UPDATE subscriptions SET cursor = ? WHERE account = ? AND kind = 'teams'",
      JSON.stringify(cursor),
      account,
    );
  }

  // Delivery

  private async deliverDue(): Promise<void> {
    // Mail has to be fetched with the account's sign-in, so it waits while Microsoft refuses that.
    const due = this.sql
      .exec<OutboxRow>(
        `SELECT * FROM outbox WHERE next_attempt <= ?
           AND NOT (kind = 'mail' AND account IN (SELECT account FROM sign_in_failures WHERE resource = 'graph'))
         ORDER BY seq LIMIT ?`,
        Date.now(),
        DELIVERIES_PER_RUN + 1,
      )
      .toArray();
    for (const item of due.slice(0, DELIVERIES_PER_RUN)) {
      await this.deliver(item);
    }
    if (due.length > DELIVERIES_PER_RUN) await this.ctx.storage.setAlarm(Date.now() + 1000);
  }

  private log(account: string, kind: EventKind, id: string, outcome: string, detail: string, rule?: string): void {
    this.sql.exec(
      "INSERT INTO deliveries (at, account, kind, event_id, outcome, detail, rule) VALUES (?, ?, ?, ?, ?, ?, ?)",
      Date.now(),
      account,
      kind,
      id,
      outcome,
      detail,
      rule ?? null,
    );
  }

  private matchingSkipRule(account: string, kind: Kind, senders: string[]): string | undefined {
    const rules = this.sql
      .exec<{ rule: string }>("SELECT rule FROM skip_rules WHERE account = ? AND kind = ? ORDER BY rule", account, kind)
      .toArray();
    return rules.find(({ rule }) => senders.some((sender) => skipRuleMatches(rule, sender)))?.rule;
  }

  private async deliver(item: OutboxRow): Promise<void> {
    const id = await eventId(item.account, item.kind, item.item_id);
    const finish = (outcome: string, detail: string, rule?: string) => {
      this.sql.exec("DELETE FROM outbox WHERE seq = ?", item.seq);
      this.log(item.account, item.kind, id, outcome, detail, rule);
    };
    const routeKind = item.kind === "alert" ? (item.item_id.split("/")[0] ?? "") : item.kind;
    const route = isKind(routeKind) ? this.route(item.account, routeKind) : undefined;
    if (!route) return finish("dropped", "no route is set for this account and kind");
    let failure: string;
    try {
      const data = item.data ? (JSON.parse(item.data) as Json) : await this.mailItem(item.account, item.item_id);
      if (!data) return finish("dropped", "the message no longer exists");
      const rule = item.kind === "alert" ? undefined : this.matchingSkipRule(item.account, item.kind, sendersOf(item.kind, data));
      if (rule) return finish("skipped", skippedDetail(item.kind, data), rule);
      const event: PushEvent = {
        id,
        kind: item.kind,
        account: item.account,
        created: new Date(item.created).toISOString(),
        data,
      };
      const answer = await this.post(route, event);
      if (answer.accepted) return finish("delivered", answer.summary);
      failure = `the webhook returned ${answer.summary}`;
    } catch (error) {
      if (needsNewSignIn(error)) {
        // Retrying cannot fix a refused sign-in, so the item keeps its attempts and waits for the next one.
        return this.log(item.account, item.kind, id, "waiting", "paused until the account signs in again");
      }
      failure = describe(error);
    }
    const wait = DELIVERY_RETRIES[item.attempts];
    if (wait === undefined) return finish("dropped", `${failure}; gave up after ${item.attempts + 1} attempts`);
    this.sql.exec(
      "UPDATE outbox SET attempts = attempts + 1, next_attempt = ? WHERE seq = ?",
      Date.now() + wait,
      item.seq,
    );
    this.log(item.account, item.kind, id, "retrying", failure);
  }

  private route(account: string, kind: Kind): RouteRow | undefined {
    return this.sql.exec<RouteRow>("SELECT * FROM routes WHERE account = ? AND kind = ?", account, kind).toArray()[0];
  }

  private async mailItem(account: string, messageId: string): Promise<Json | undefined> {
    const path = `/me/messages/${encodeURIComponent(messageId)}`;
    let message: Json;
    try {
      message = await this.graph(account, path, { query: { $select: MESSAGE_FIELDS }, textBodies: true });
    } catch (error) {
      if (error instanceof MicrosoftError && error.status === 404) return undefined;
      throw error;
    }
    const attachments = message.hasAttachments
      ? await this.graph(account, `${path}/attachments`, { query: { $select: "id,name,contentType,size,isInline" } })
      : {};
    if (!this.subscription(account, "mail")?.needs_catch_up) this.advanceMailCursor(account, message.receivedDateTime);
    return mailData(message, objects(attachments.value));
  }

  /** Posts a signed event to a webhook and returns the HTTP status. */
  private async post(route: RouteRow, event: PushEvent): Promise<WebhookAnswer> {
    const body = JSON.stringify(event);
    const response = await fetch(route.url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "User-Agent": "m365-push",
        "X-M365-Signature": await signature(route.secret, body, Math.floor(Date.now() / 1000)),
      },
      body,
      redirect: "manual",
      signal: AbortSignal.timeout(WEBHOOK_TIMEOUT),
    });
    const accepted = response.status >= 200 && response.status <= 299;
    if (accepted) {
      await response.body?.cancel();
      return { accepted, summary: `HTTP ${response.status}` };
    }
    // What a webhook says when it refuses an event is the only clue to why.
    const said = (await response.text()).replace(/\s+/g, " ").trim().slice(0, REFUSAL_EXCERPT);
    return { accepted, summary: `HTTP ${response.status}${said ? `: ${said}` : ""}` };
  }

  private prune(): void {
    const now = Date.now();
    if (now < this.pruneDue) return;
    this.pruneDue = now + PRUNE_INTERVAL;
    this.sql.exec("DELETE FROM seen WHERE at < ?", now - SEEN_KEPT);
    this.sql.exec("DELETE FROM threads WHERE at < ?", now - THREADS_KEPT);
    this.sql.exec(
      "DELETE FROM deliveries WHERE seq <= (SELECT MAX(seq) FROM deliveries) - ?",
      DELIVERIES_KEPT,
    );
  }

  // Admin API

  private async administer(method: string, segments: string[], body: Json, origin: string): Promise<Response> {
    const [collection, account = "", kind = ""] = segments;
    const action = `${method} ${collection}`;
    if (action === "GET status") return json(this.status());
    if (action === "POST renew") {
      await this.exclusive(() => this.maintainMailSubscriptions(true));
      return json({ subscriptions: this.subscriptionStatuses() });
    }
    if (action === "GET skip-rules") return json({ skip_rules: this.skipRules() });
    if (action === "POST retry") {
      await this.exclusive(async () => {
        this.sql.exec("UPDATE outbox SET next_attempt = 0");
        await this.deliverDue();
      });
      return json({ pending: this.pending() });
    }
    if (!account) throw new Refusal("Not found.", 404);
    if (action === "PUT accounts") return this.exclusive(() => this.saveAccount(account, body));
    if (!isKind(kind)) throw new Refusal("The kind must be mail or teams.", 404);
    switch (action) {
      case "PUT routes":
        return this.saveRoute(account, kind, body);
      case "DELETE routes": {
        const removed = this.sql.exec("DELETE FROM routes WHERE account = ? AND kind = ?", account, kind).rowsWritten;
        return json({ removed: removed > 0 });
      }
      case "PUT subscriptions":
        this.sql.exec("INSERT OR REPLACE INTO settings (key, value) VALUES ('origin', ?)", origin);
        return this.exclusive(() => this.subscribe(account, kind, body));
      case "DELETE subscriptions":
        return this.exclusive(() => this.unsubscribe(account, kind));
      case "POST test":
        return this.exclusive(() => this.sendTestEvent(account, kind));
      case "PUT skip-rules":
        return this.addSkipRule(account, kind, segments[3] ?? "");
      case "DELETE skip-rules":
        return this.removeSkipRule(account, kind, segments[3] ?? "");
      case "POST skip-check":
        return this.checkSkipRules(account, kind, text(body, "sender"));
    }
    throw new Refusal("Not found.", 404);
  }

  private async saveAccount(account: string, body: Json): Promise<Response> {
    const tenant = text(body, "tenant");
    const clientId = text(body, "client_id");
    const refreshToken = text(body, "refresh_token");
    if (!/^[a-zA-Z0-9][a-zA-Z0-9.-]{0,252}$/.test(tenant)) throw new Refusal("The tenant is not valid.");
    if (!/^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$/.test(clientId)) {
      throw new Refusal("The client ID is not valid.");
    }
    if (!refreshToken) throw new Refusal("The sign-in is missing its refresh token.");
    this.sql.exec(
      `INSERT INTO accounts (account, tenant, client_id, refresh_token, display_name) VALUES (?, ?, ?, ?, ?)
       ON CONFLICT (account) DO UPDATE SET
         tenant = excluded.tenant, client_id = excluded.client_id, refresh_token = excluded.refresh_token,
         display_name = excluded.display_name, graph_token = NULL, graph_expires = 0, skype_token = NULL`,
      account,
      tenant,
      clientId,
      refreshToken,
      text(body, "display_name"),
    );
    // Proves that the sign-in also works from the Worker, not only from the machine it came from.
    await this.graphToken(account, true);
    this.sql.exec("UPDATE subscriptions SET retry_at = 0 WHERE account = ?", account);
    return json({ ok: true });
  }

  private saveRoute(account: string, kind: Kind, body: Json): Response {
    const secret = text(body, "secret");
    let target: URL;
    try {
      target = new URL(text(body, "url"));
    } catch {
      throw new Refusal("The webhook URL is not a URL.");
    }
    const local = target.hostname === "localhost" || target.hostname === "127.0.0.1";
    if (target.protocol !== "https:" && !(target.protocol === "http:" && local)) {
      throw new Refusal("The webhook URL must start with https://.");
    }
    if (secret.length < 16) throw new Refusal("The route secret must be at least 16 characters long.");
    this.sql.exec(
      "INSERT OR REPLACE INTO routes (account, kind, url, secret) VALUES (?, ?, ?, ?)",
      account,
      kind,
      target.toString(),
      secret,
    );
    return json({ ok: true });
  }

  private validSkipRule(kind: Kind, value: string): string {
    const rule = skipRule(value);
    if (!rule) throw new Refusal("The skip rule is empty, too long, or has control characters.");
    if (kind === "mail" && /\s/.test(rule)) {
      throw new Refusal("A mail skip rule is an address, a domain, or a pattern with *, without spaces.");
    }
    return rule;
  }

  private addSkipRule(account: string, kind: Kind, value: string): Response {
    const rule = this.validSkipRule(kind, value);
    const added = this.sql.exec(
      "INSERT OR IGNORE INTO skip_rules (account, kind, rule, created) VALUES (?, ?, ?, ?)",
      account,
      kind,
      rule,
      Date.now(),
    ).rowsWritten;
    return json({ account, kind, rule, added: added > 0 });
  }

  private removeSkipRule(account: string, kind: Kind, value: string): Response {
    const rule = this.validSkipRule(kind, value);
    const removed = this.sql.exec(
      "DELETE FROM skip_rules WHERE account = ? AND kind = ? AND rule = ?",
      account,
      kind,
      rule,
    ).rowsWritten;
    return json({ account, kind, rule, removed: removed > 0 });
  }

  private checkSkipRules(account: string, kind: Kind, sender: string): Response {
    if (!sender) throw new Refusal("The sender to check is missing.");
    const rule = this.matchingSkipRule(account, kind, kind === "mail" ? [addressOf(sender)] : [sender]);
    return json({ account, kind, sender, skipped: rule !== undefined, rule: rule ?? null });
  }

  private skipRules(): Json[] {
    return this.sql
      .exec<SkipRuleRow>("SELECT account, kind, rule, created FROM skip_rules ORDER BY account, kind, rule")
      .toArray()
      .map((row) => ({ ...row, created: iso(row.created) }));
  }

  private async subscribe(account: string, kind: Kind, body: Json): Promise<Response> {
    this.account(account);
    const existing = this.subscription(account, kind);
    if (kind === "teams") {
      if (text(body, "unfiltered") === "true") {
        this.sql.exec("INSERT OR REPLACE INTO settings (key, value) VALUES (?, 'true')", `teams_unfiltered:${account}`);
      } else {
        this.sql.exec("DELETE FROM settings WHERE key = ?", `teams_unfiltered:${account}`);
      }
      if (!existing) {
        this.sql.exec(
          "INSERT INTO subscriptions (account, kind, watching) VALUES (?, 'teams', 'all chats and channels')",
          account,
        );
      }
      const subscription = this.subscription(account, kind)!;
      try {
        await this.pollTeamsAccount(subscription);
      } catch (error) {
        if (!existing) this.forget(account, kind);
        throw error;
      }
      this.recordOutcome(subscription);
      return json(this.subscriptionStatus(this.subscription(account, kind)!));
    }
    const folderId = text(body, "folder_id") || "inbox";
    if (!/^[A-Za-z0-9_=-]+$/.test(folderId)) throw new Refusal("The folder ID is not valid.");
    const unchanged = existing?.graph_id && existing.folder_id === folderId;
    if (!unchanged) {
      if (existing?.graph_id) await this.deleteGraphSubscription(existing);
      this.sql.exec(
        `INSERT OR REPLACE INTO subscriptions (account, kind, folder_id, watching, cursor) VALUES (?, 'mail', ?, ?, ?)`,
        account,
        folderId,
        `new mail in ${text(body, "folder") || folderId}`,
        new Date().toISOString().replace(/\.\d+Z$/, "Z"),
      );
    }
    const subscription = this.subscription(account, kind)!;
    try {
      if (unchanged) await this.renewMailSubscription(subscription);
      else await this.createMailSubscription(subscription);
    } catch (error) {
      if (!unchanged) this.forget(account, kind);
      throw error;
    }
    this.recordOutcome(subscription);
    return json(this.subscriptionStatus(this.subscription(account, kind)!));
  }

  private async deleteGraphSubscription(subscription: SubscriptionRow): Promise<void> {
    try {
      await this.graph(subscription.account, `/subscriptions/${encodeURIComponent(subscription.graph_id ?? "")}`, {
        method: "DELETE",
      });
    } catch {
      // A subscription that cannot be deleted lapses on its own, and its notifications
      // are ignored once its client state is forgotten.
    }
  }

  private forget(account: string, kind: Kind): void {
    this.sql.exec("DELETE FROM subscriptions WHERE account = ? AND kind = ?", account, kind);
    this.sql.exec("DELETE FROM outbox WHERE account = ? AND kind = ?", account, kind);
    this.sql.exec("DELETE FROM sign_in_failures WHERE account = ? AND resource = ?", account, kind === "mail" ? "graph" : "teams");
    if (kind === "teams") {
      this.sql.exec("DELETE FROM threads WHERE account = ?", account);
      this.sql.exec("DELETE FROM settings WHERE key = ?", `teams_unfiltered:${account}`);
    }
    const remaining = this.sql.exec("SELECT 1 FROM subscriptions WHERE account = ?", account).toArray().length;
    // The Worker keeps a sign-in only for as long as it needs it.
    if (!remaining) {
      this.sql.exec("DELETE FROM accounts WHERE account = ?", account);
      this.sql.exec("DELETE FROM sign_in_failures WHERE account = ?", account);
    }
  }

  private async unsubscribe(account: string, kind: Kind): Promise<Response> {
    const subscription = this.subscription(account, kind);
    if (!subscription) return json({ removed: false });
    if (subscription.graph_id) await this.deleteGraphSubscription(subscription);
    this.forget(account, kind);
    return json({ removed: true });
  }

  private async sendTestEvent(account: string, kind: Kind): Promise<Response> {
    const route = this.route(account, kind);
    if (!route) throw new Refusal(`No route is set for ${account} ${kind}. Run \`m365 push route set\`.`, 409);
    const event: PushEvent = {
      id: await eventId(account, kind, `test-${Date.now()}`),
      kind,
      account,
      created: new Date().toISOString(),
      test: true,
      data: { note: "A test event from `m365 push test`. No mail or message is behind it." },
    };
    let delivered = false;
    let detail: string;
    try {
      const answer = await this.post(route, event);
      delivered = answer.accepted;
      detail = answer.summary;
    } catch (error) {
      detail = describe(error);
    }
    this.log(account, kind, event.id, delivered ? "delivered" : "failed", `test event: ${detail}`);
    return json({ delivered, detail, event_id: event.id });
  }

  private subscriptionStatus(subscription: SubscriptionRow): Json {
    return {
      account: subscription.account,
      kind: subscription.kind,
      source: subscription.kind === "mail" ? "graph change notifications" : "polled every minute",
      watching:
        subscription.kind === "mail"
          ? subscription.watching
          : this.isUnfiltered(subscription.account)
            ? TEAMS_UNFILTERED
            : TEAMS_FILTERED,
      subscription_id: subscription.graph_id,
      expires: iso(subscription.expires),
      last_ok: iso(subscription.last_ok),
      error: subscription.last_error,
      routed: this.route(subscription.account, subscription.kind) !== undefined,
    };
  }

  private subscriptionStatuses(): Json[] {
    return this.sql
      .exec<SubscriptionRow>("SELECT * FROM subscriptions ORDER BY account, kind")
      .toArray()
      .map((subscription) => this.subscriptionStatus(subscription));
  }

  private pending(): number {
    return this.sql.exec<{ pending: number }>("SELECT COUNT(*) AS pending FROM outbox").one().pending;
  }

  private logged(which: string, limit: number): Json[] {
    return this.sql
      .exec<{ at: number }>(
        `SELECT at, account, kind, event_id, outcome, detail FROM deliveries WHERE ${which} ORDER BY seq DESC LIMIT ?`,
        limit,
      )
      .toArray()
      .map((entry) => ({ ...entry, at: iso(entry.at) }));
  }

  private recentlySkipped(): Json[] {
    return this.sql
      .exec<{ at: number }>(
        `SELECT at, account, kind, event_id, outcome, detail, rule FROM (
           SELECT *, ROW_NUMBER() OVER (PARTITION BY kind, rule IS NULL ORDER BY seq DESC) AS position
           FROM deliveries WHERE outcome = 'skipped'
         ) WHERE position <= ? ORDER BY seq DESC`,
        SKIPPED_SHOWN,
      )
      .toArray()
      .map((entry) => ({ ...entry, at: iso(entry.at) }));
  }

  private status(): Json {
    return {
      accounts: this.sql.exec("SELECT account, display_name FROM accounts ORDER BY account").toArray(),
      routes: this.sql.exec("SELECT account, kind, url FROM routes ORDER BY account, kind").toArray(),
      skip_rules: this.skipRules(),
      subscriptions: this.subscriptionStatuses(),
      pending: this.pending(),
      deliveries: this.logged("outcome != 'skipped'", 20),
      skipped: this.recentlySkipped(),
    };
  }
}
