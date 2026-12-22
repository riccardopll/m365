import { type ChildProcess, spawn } from "node:child_process";
import { createHmac } from "node:crypto";
import { mkdtempSync, rmSync } from "node:fs";
import { createServer, type IncomingMessage, type Server, type ServerResponse } from "node:http";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

type Json = Record<string, any>;

export const ADMIN_TOKEN = "test-admin-token";

function base64url(value: unknown): string {
  return Buffer.from(JSON.stringify(value)).toString("base64url");
}

async function readBody(request: IncomingMessage): Promise<string> {
  const chunks: Buffer[] = [];
  for await (const chunk of request) chunks.push(chunk as Buffer);
  return Buffer.concat(chunks).toString("utf8");
}

function listen(handler: (request: IncomingMessage, response: ServerResponse) => Promise<void>): Promise<Server> {
  const server = createServer((request, response) => {
    handler(request, response).catch((error) => {
      response.writeHead(500).end(String(error));
    });
  });
  return new Promise((resolve) => server.listen(0, "127.0.0.1", () => resolve(server)));
}

function address(server: Server): string {
  return `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
}

function reply(response: ServerResponse, status: number, body?: unknown): void {
  response.writeHead(status, { "Content-Type": "application/json" });
  response.end(body === undefined ? undefined : JSON.stringify(body));
}

export interface GraphSubscription {
  id: string;
  clientState: string;
  resource: string;
  changeType: string;
  notificationUrl: string;
  lifecycleNotificationUrl: string;
  expirationDateTime: string;
  preferHeader: string;
}

/** One account as the fake Microsoft services see it. */
export class FakeAccount {
  renewals = 0;
  revoked = false;
  subscriptions = new Map<string, GraphSubscription>();
  deletedSubscriptions: string[] = [];
  renewedSubscriptions: string[] = [];
  /** Makes Graph grant this expiry instead of the requested one. */
  grantedExpiry?: string;
  /** Makes Graph reject a subscription, e.g. `{ status: 403, code: "Forbidden" }`. */
  subscriptionFailure?: { status: number; code: string };
  rejectedTokens = new Set<string>();
  messages = new Map<string, Json>();
  attachments = new Map<string, Json[]>();
  folderQueries: string[] = [];
  failFolderQueryAt?: number;
  conversations: Json[] = [];
  chatMessages = new Map<string, Json[]>();
  teamsAuthorizations = 0;
  /** Makes the Teams messaging service reject the account's token. */
  teamsDown = false;

  constructor(readonly name: string) {}

  get senderId(): string {
    return `8:orgid:${this.name}`;
  }

  signIn(): Json {
    return {
      tenant: "11111111-2222-3333-4444-555555555555",
      client_id: "1fec8e78-bce4-4aaf-ab1b-5451cc387264",
      refresh_token: `refresh:${this.name}:0`,
      display_name: `Display ${this.name}`,
    };
  }

  addMail(id: string, fields: Json = {}): void {
    this.messages.set(id, {
      id,
      conversationId: `conversation-${id}`,
      subject: `Subject ${id}`,
      from: { emailAddress: { name: "Ada Lovelace", address: "ada@example.com" } },
      toRecipients: [{ emailAddress: { name: this.name, address: this.name } }],
      ccRecipients: [],
      bccRecipients: [],
      replyTo: [],
      sentDateTime: "2026-12-04T10:00:00Z",
      receivedDateTime: "2026-12-04T10:00:05Z",
      isRead: false,
      isDraft: false,
      importance: "normal",
      hasAttachments: false,
      webLink: `https://outlook.example/${id}`,
      body: { contentType: "text", content: `Body of ${id}` },
      ...fields,
    });
  }

  /** Puts a message in a chat, as Teams would when someone writes there. */
  addChatMessage(conversationId: string, message: Json, thread: Json = { productThreadType: "OneToOneChat" }): void {
    const messages = this.chatMessages.get(conversationId) ?? [];
    messages.unshift(message);
    this.chatMessages.set(conversationId, messages);
    const conversation = { id: conversationId, threadProperties: thread, lastMessage: message };
    this.conversations = [conversation, ...this.conversations.filter((each) => each.id !== conversationId)];
  }
}

export interface Delivery {
  path: string;
  signature: string;
  body: string;
  event: Json;
}

/** Fake Microsoft sign-in, Graph, and Teams services plus a webhook receiver. */
export class FakeWorld {
  accounts = new Map<string, FakeAccount>();
  deliveries: Delivery[] = [];
  /** Statuses the receiver answers with, per path; 200 once a list runs out. */
  receiverStatuses = new Map<string, number[]>();
  private microsoft!: Server;
  private receiver!: Server;
  private subscriptionCount = 0;

  async start(): Promise<void> {
    this.microsoft = await listen((request, response) => this.serveMicrosoft(request, response));
    this.receiver = await listen((request, response) => this.receive(request, response));
  }

  stop(): void {
    this.microsoft.close();
    this.receiver.close();
  }

  get microsoftUrl(): string {
    return address(this.microsoft);
  }

  webhook(path: string): string {
    return `${address(this.receiver)}/${path}`;
  }

  account(name: string): FakeAccount {
    let account = this.accounts.get(name);
    if (!account) {
      account = new FakeAccount(name);
      this.accounts.set(name, account);
    }
    return account;
  }

  deliveriesTo(path: string): Delivery[] {
    return this.deliveries.filter((delivery) => delivery.path === `/${path}`);
  }

  private async receive(request: IncomingMessage, response: ServerResponse): Promise<void> {
    const body = await readBody(request);
    const path = request.url ?? "";
    const status = this.receiverStatuses.get(path.slice(1))?.shift() ?? 200;
    if (status === 200) {
      this.deliveries.push({
        path,
        signature: String(request.headers["x-m365-signature"]),
        body,
        event: JSON.parse(body),
      });
    }
    response.writeHead(status).end(status === 200 ? undefined : `{"error":\n  "refused by the receiver"}`);
  }

  private accountFor(request: IncomingMessage, prefix: string): { account: FakeAccount; token: string } | undefined {
    const header = String(request.headers.authorization ?? request.headers.authentication ?? "");
    const token = header.replace(/^Bearer /, "").replace(/^skypetoken=/, "");
    const subject = token.startsWith("skype.") ? JSON.parse(Buffer.from(token.split(".")[1]!, "base64url").toString()).sub : token;
    const [kind, name] = String(subject).split(":");
    const account = name === undefined ? undefined : this.accounts.get(name);
    if (kind !== prefix || !account || account.rejectedTokens.has(String(subject))) return undefined;
    return { account, token };
  }

  private async serveMicrosoft(request: IncomingMessage, response: ServerResponse): Promise<void> {
    const url = new URL(request.url ?? "/", this.microsoftUrl);
    const body = await readBody(request);
    const path = url.pathname;

    if (path.endsWith("/oauth2/v2.0/token")) {
      const form = new URLSearchParams(body);
      const [, name] = (form.get("refresh_token") ?? "").split(":");
      const account = this.accounts.get(name ?? "");
      if (!account || account.revoked) {
        return reply(response, 400, { error: "invalid_grant", error_codes: [50173], error_description: "secret detail" });
      }
      account.renewals += 1;
      const resource = form.get("scope")?.includes("graph.microsoft.com") ? "graph" : "teams";
      return reply(response, 200, {
        access_token: `${resource}:${account.name}:${account.renewals}`,
        expires_in: 3600,
        refresh_token: `refresh:${account.name}:${account.renewals}`,
      });
    }

    if (path === "/authz") {
      const caller = this.accountFor(request, "teams");
      if (!caller) return reply(response, 401);
      caller.account.teamsAuthorizations += 1;
      const claims = {
        sub: `skype:${caller.account.name}:${caller.account.teamsAuthorizations}`,
        exp: Math.floor(Date.now() / 1000) + 3600,
        rgn: "emea",
        skypeid: `orgid:${caller.account.name}`,
      };
      return reply(response, 200, { tokens: { skypeToken: `skype.${base64url(claims)}.signature` } });
    }

    if (path.startsWith("/v1/users/ME/conversations")) {
      const caller = this.accountFor(request, "skype");
      if (!caller || caller.account.teamsDown) return reply(response, 401);
      const conversationId = path.split("/")[5];
      if (conversationId === undefined) return reply(response, 200, { conversations: caller.account.conversations });
      const messages = caller.account.chatMessages.get(decodeURIComponent(conversationId)) ?? [];
      return reply(response, 200, { messages });
    }

    const caller = this.accountFor(request, "graph");
    if (!caller) return reply(response, 401, { error: { code: "InvalidAuthenticationToken", message: "expired" } });
    const { account } = caller;
    const graphPath = path.replace(/^\/v1\.0/, "");

    if (graphPath === "/subscriptions" && request.method === "POST") {
      if (account.subscriptionFailure) {
        const { status, code } = account.subscriptionFailure;
        return reply(response, status, { error: { code, message: "The subscription was refused." } });
      }
      const requested = JSON.parse(body) as GraphSubscription;
      // Graph accepts a subscription only after both endpoints echo a validation token.
      for (const endpoint of [requested.notificationUrl, requested.lifecycleNotificationUrl]) {
        const validation = await fetch(`${endpoint}?validationToken=${encodeURIComponent("valid token+1")}`, {
          method: "POST",
        });
        if (validation.status !== 200 || (await validation.text()) !== "valid token+1") {
          return reply(response, 400, { error: { code: "ValidationError", message: "Validation request failed." } });
        }
      }
      const subscription: GraphSubscription = {
        ...requested,
        id: `subscription-${++this.subscriptionCount}`,
        expirationDateTime: account.grantedExpiry ?? requested.expirationDateTime,
        preferHeader: String(request.headers.prefer),
      };
      account.subscriptions.set(subscription.id, subscription);
      return reply(response, 201, subscription);
    }

    const subscriptionId = graphPath.match(/^\/subscriptions\/(.+)$/)?.[1];
    if (subscriptionId !== undefined) {
      const subscription = account.subscriptions.get(decodeURIComponent(subscriptionId));
      if (!subscription) return reply(response, 404, { error: { code: "ResourceNotFound", message: "Gone." } });
      if (request.method === "DELETE") {
        account.subscriptions.delete(subscription.id);
        account.deletedSubscriptions.push(subscription.id);
        return reply(response, 204);
      }
      subscription.expirationDateTime = account.grantedExpiry ?? JSON.parse(body).expirationDateTime;
      account.renewedSubscriptions.push(subscription.id);
      return reply(response, 200, subscription);
    }

    const folderId = graphPath.match(/^\/me\/mailFolders\/([^/]+)\/messages$/)?.[1];
    if (folderId !== undefined) {
      const filter = url.searchParams.get("$filter") ?? "";
      account.folderQueries.push(`${decodeURIComponent(folderId)}: ${filter}`);
      const since = filter.replace("receivedDateTime gt ", "");
      const skip = Number(url.searchParams.get("$skip") ?? 0);
      if (skip === account.failFolderQueryAt) {
        account.failFolderQueryAt = undefined;
        return reply(response, 503, { error: { code: "ServiceUnavailable", message: "Try later." } });
      }
      const end = skip + Number(url.searchParams.get("$top") ?? 10);
      const matching = [...account.messages.values()]
        .filter((message) => message.receivedDateTime > since)
        .sort((left, right) => left.receivedDateTime.localeCompare(right.receivedDateTime))
        .map(({ id, receivedDateTime }) => ({ id, receivedDateTime }));
      const more = matching.length > end ? { "@odata.nextLink": `${this.microsoftUrl}/v1.0/next` } : {};
      return reply(response, 200, { value: matching.slice(skip, end), ...more });
    }

    const [, messageId, attachments] = graphPath.match(/^\/me\/messages\/([^/]+)(\/attachments)?$/) ?? [];
    if (messageId !== undefined) {
      const id = decodeURIComponent(messageId);
      const message = account.messages.get(id);
      if (!message) return reply(response, 404, { error: { code: "ErrorItemNotFound", message: "Not found." } });
      if (attachments) return reply(response, 200, { value: account.attachments.get(id) ?? [] });
      return reply(response, 200, message);
    }
    return reply(response, 404, { error: { code: "BadRequest", message: `Unexpected ${graphPath}` } });
  }
}

export function expectedSignature(secret: string, delivery: Delivery): string {
  const timestamp = delivery.signature.match(/^t=(\d+),v1=[0-9a-f]{64}$/)?.[1];
  if (timestamp === undefined) return "the signature header is malformed";
  return `t=${timestamp},v1=${createHmac("sha256", secret).update(`${timestamp}.${delivery.body}`).digest("hex")}`;
}

async function freePorts(count: number): Promise<number[]> {
  const servers = await Promise.all(Array.from({ length: count }, () => listen(async () => undefined)));
  const ports = servers.map((server) => (server.address() as AddressInfo).port);
  await Promise.all(servers.map((server) => new Promise((resolve) => server.close(resolve))));
  return ports;
}

export async function waitFor<T>(
  what: string,
  check: () => T | undefined | false | Promise<T | undefined | false>,
  timeout = 4_000,
): Promise<T> {
  const deadline = Date.now() + timeout;
  for (;;) {
    const found = await check();
    if (found) return found;
    if (Date.now() > deadline) throw new Error(`Timed out waiting for ${what}`);
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
}

/** The Worker under test, run locally by `wrangler dev` against the fake services. */
export class LocalWorker {
  url = "";
  private process?: ChildProcess;
  private state = mkdtempSync(join(tmpdir(), "m365-push-test-"));
  private output = "";

  async start(world: FakeWorld): Promise<void> {
    const [port, inspectorPort] = await freePorts(2);
    this.url = `http://127.0.0.1:${port}`;
    const variables = {
      ADMIN_TOKEN,
      LOGIN_URL: world.microsoftUrl,
      GRAPH_URL: `${world.microsoftUrl}/v1.0`,
      TEAMS_AUTHZ_URL: `${world.microsoftUrl}/authz`,
      TEAMS_MESSAGES_URL: world.microsoftUrl,
    };
    this.process = spawn(
      "npx",
      [
        "wrangler", "dev", "--local", "--test-scheduled", "--ip", "127.0.0.1",
        "--port", String(port), "--inspector-port", String(inspectorPort),
        "--persist-to", this.state, "--show-interactive-dev-session=false",
        ...Object.entries(variables).flatMap(([key, value]) => ["--var", `${key}:${value}`]),
      ],
      {
        cwd: join(dirname(fileURLToPath(import.meta.url)), ".."),
        stdio: ["ignore", "pipe", "pipe"],
        env: { ...process.env, CI: "1" },
        // Its own process group, so that stopping it also stops the runtime it starts.
        detached: true,
      },
    );
    this.process.stdout?.on("data", (chunk) => (this.output += chunk));
    this.process.stderr?.on("data", (chunk) => (this.output += chunk));
    try {
      await waitFor("the Worker to start", async () => {
        try {
          return (await fetch(this.url)).status === 404;
        } catch {
          return false;
        }
      }, 50_000);
    } catch (error) {
      throw new Error(`${error}\n${this.output}`);
    }
  }

  async stop(): Promise<void> {
    const worker = this.process;
    if (worker?.pid !== undefined && worker.exitCode === null) {
      const exited = new Promise((resolve) => worker.once("exit", resolve));
      process.kill(-worker.pid, "SIGTERM");
      await exited;
    }
    rmSync(this.state, { recursive: true, force: true });
  }

  async admin(method: string, path: string, body?: unknown, token = ADMIN_TOKEN): Promise<{ status: number; body: Json }> {
    const response = await fetch(`${this.url}/admin/${path}`, {
      method,
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    return { status: response.status, body: (await response.json()) as Json };
  }

  /** Does what the Worker's every-minute schedule does. */
  async tick(): Promise<void> {
    const response = await fetch(`${this.url}/__scheduled?cron=*+*+*+*+*`);
    if (!response.ok) throw new Error(`The scheduled run failed: ${response.status}\n${this.output}`);
  }

  /** Sends what Microsoft Graph sends when a subscription has something to report. */
  async notify(subscription: GraphSubscription, notification: Json, endpoint = subscription.notificationUrl): Promise<number> {
    const response = await fetch(endpoint, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        value: [{ subscriptionId: subscription.id, clientState: subscription.clientState, ...notification }],
      }),
    });
    return response.status;
  }

  async status(): Promise<Json> {
    return (await this.admin("GET", "status")).body;
  }
}
