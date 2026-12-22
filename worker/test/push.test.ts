import { afterAll, beforeAll, describe, expect, it } from "vitest";

import { expectedSignature, FakeWorld, LocalWorker, waitFor } from "./harness";

const world = new FakeWorld();
const worker = new LocalWorker();
const SECRET = "route-secret-0123456789abcdef";

beforeAll(async () => {
  await world.start();
  await worker.start(world);
}, 60_000);

afterAll(async () => {
  await worker.stop();
  world.stop();
});

/** Signs an account in to the Worker, routes its items to a webhook, and subscribes. */
async function subscribe(name: string, kind: "mail" | "teams", secret = SECRET) {
  const account = world.account(name);
  expect((await worker.admin("PUT", `accounts/${name}`, account.signIn())).status).toBe(200);
  const route = { url: world.webhook(`${name}/${kind}`), secret };
  expect((await worker.admin("PUT", `routes/${name}/${kind}`, route)).status).toBe(200);
  const subscribed = await worker.admin("PUT", `subscriptions/${name}/${kind}`, { folder_id: "inbox", folder: "inbox" });
  expect(subscribed.body).toMatchObject({ account: name, kind });
  return { account, subscribed: subscribed.body };
}

function onlySubscription(account: ReturnType<FakeWorld["account"]>) {
  expect(account.subscriptions.size).toBe(1);
  return [...account.subscriptions.values()][0]!;
}

async function subscriptionStatus(name: string, kind: string) {
  const status = await worker.status();
  return status.subscriptions.find((each: any) => each.account === name && each.kind === kind);
}

describe("admin API", () => {
  it("rejects requests without the admin token", async () => {
    expect((await worker.admin("GET", "status", undefined, "wrong")).status).toBe(401);
    expect((await fetch(`${worker.url}/admin/status`)).status).toBe(401);
  });

  it("answers Microsoft Graph's validation request with the token as plain text", async () => {
    for (const endpoint of ["notifications", "lifecycle"]) {
      const response = await fetch(`${worker.url}/graph/${endpoint}?validationToken=a%20b%2Bc`, { method: "POST" });
      expect(response.status).toBe(200);
      expect(response.headers.get("Content-Type")).toBe("text/plain");
      expect(await response.text()).toBe("a b+c");
    }
  });

  it("refuses a webhook that is not HTTPS and a secret that is too short", async () => {
    const insecure = await worker.admin("PUT", "routes/x@example.com/mail", { url: "http://example.com/hook", secret: SECRET });
    expect(insecure.status).toBe(400);
    const weak = await worker.admin("PUT", "routes/x@example.com/mail", { url: "https://example.com/hook", secret: "short" });
    expect(weak.status).toBe(400);
  });

  it("refuses a sign-in that Microsoft no longer accepts, without echoing Microsoft's response", async () => {
    const account = world.account("revoked@example.com");
    account.revoked = true;
    const saved = await worker.admin("PUT", "accounts/revoked@example.com", account.signIn());
    expect(saved.status).toBe(502);
    expect(saved.body.error).toBe(
      "Microsoft authentication failed (HTTP 400, invalid_grant, AADSTS50173). Run `m365 login`, then `m365 push subscribe` again.",
    );
  });

  it("refuses to subscribe an account it holds no sign-in for", async () => {
    const subscribed = await worker.admin("PUT", "subscriptions/nobody@example.com/mail", {});
    expect(subscribed.status).toBe(409);
  });
});

describe("mail", () => {
  it("creates a Graph subscription for new inbox mail and forwards each new message, signed", async () => {
    const { account, subscribed } = await subscribe("mail@example.com", "mail");
    const subscription = onlySubscription(account);
    expect(subscription).toMatchObject({
      changeType: "created",
      resource: "me/mailFolders('inbox')/messages",
      notificationUrl: `${worker.url}/graph/notifications`,
      lifecycleNotificationUrl: `${worker.url}/graph/lifecycle`,
    });
    expect(subscription.preferHeader).toContain('IdType="ImmutableId"');
    expect(subscription.clientState).toMatch(/^[0-9a-f]{48}$/);
    expect(subscribed).toMatchObject({
      account: "mail@example.com",
      kind: "mail",
      watching: "new mail in inbox",
      subscription_id: subscription.id,
      routed: true,
      error: null,
    });
    expect(Date.parse(subscribed.expires) - Date.now()).toBeGreaterThan(48 * 3600_000);

    account.addMail("message-1", { hasAttachments: true });
    account.attachments.set("message-1", [{ name: "report.pdf", contentType: "application/pdf", size: 1234, isInline: false }]);
    expect(await worker.notify(subscription, { changeType: "created", resourceData: { id: "message-1" } })).toBe(202);

    const [delivery] = await waitFor("the mail delivery", () => world.deliveriesTo("mail@example.com/mail").length > 0 && world.deliveriesTo("mail@example.com/mail"));
    expect(delivery!.signature).toBe(expectedSignature(SECRET, delivery!));
    expect(Math.abs(Number(delivery!.signature.match(/^t=(\d+)/)![1]) - Date.now() / 1000)).toBeLessThan(30);
    expect(delivery!.event).toMatchObject({
      kind: "mail",
      account: "mail@example.com",
      data: {
        preview: "Body of message-1",
        id: "message-1",
        conversation_id: "conversation-message-1",
        subject: "Subject message-1",
        from: "Ada Lovelace <ada@example.com>",
        to: "mail@example.com",
        received: "2026-12-04T10:00:05Z",
        is_read: false,
        attachments: [{ name: "report.pdf", content_type: "application/pdf", size: 1234, inline: false }],
        body_type: "text",
        body: "Body of message-1",
      },
    });
    expect(delivery!.event.id).toMatch(/^evt_[0-9a-f]{32}$/);
    expect(delivery!.event.test).toBeUndefined();
  });

  it("delivers a message once even when Graph reports it twice", async () => {
    const { account } = await subscribe("twice@example.com", "mail");
    const subscription = onlySubscription(account);
    account.addMail("message-1");
    await worker.notify(subscription, { resourceData: { id: "message-1" } });
    await worker.notify(subscription, { resourceData: { id: "message-1" } });
    account.addMail("message-2");
    await worker.notify(subscription, { resourceData: { id: "message-2" } });
    await waitFor("the second message", () => world.deliveriesTo("twice@example.com/mail").length >= 2);
    await worker.tick();
    expect(world.deliveriesTo("twice@example.com/mail").map((delivery) => delivery.event.data.id)).toEqual([
      "message-1",
      "message-2",
    ]);
  });

  it("ignores notifications that do not carry the subscription's client state", async () => {
    const { account } = await subscribe("forged@example.com", "mail");
    const subscription = onlySubscription(account);
    account.addMail("message-1");
    expect(await worker.notify({ ...subscription, clientState: "guess" }, { resourceData: { id: "message-1" } })).toBe(202);
    await worker.tick();
    expect((await worker.status()).pending).toBe(0);
    expect(world.deliveriesTo("forged@example.com/mail")).toEqual([]);
  });

  it("follows a routing change immediately, per account and per kind", async () => {
    const { account } = await subscribe("routed@example.com", "mail");
    const subscription = onlySubscription(account);
    const otherSecret = "another-secret-0123456789";
    await worker.admin("PUT", "routes/routed@example.com/mail", { url: world.webhook("elsewhere"), secret: otherSecret });
    account.addMail("message-1");
    await worker.notify(subscription, { resourceData: { id: "message-1" } });
    const [delivery] = await waitFor("the rerouted delivery", () => world.deliveriesTo("elsewhere").length > 0 && world.deliveriesTo("elsewhere"));
    expect(delivery!.signature).toBe(expectedSignature(otherSecret, delivery!));
    expect(delivery!.signature).not.toBe(expectedSignature(SECRET, delivery!));
    expect(world.deliveriesTo("routed@example.com/mail")).toEqual([]);

    expect((await worker.admin("DELETE", "routes/routed@example.com/mail")).body).toEqual({ removed: true });
    account.addMail("message-2");
    await worker.notify(subscription, { resourceData: { id: "message-2" } });
    const dropped = await waitFor("the unrouted message to be dropped", async () =>
      (await worker.status()).deliveries.find((each: any) => each.account === "routed@example.com" && each.outcome === "dropped"),
    );
    expect(dropped.detail).toBe("no route is set for this account and kind");
    expect(world.deliveriesTo("elsewhere")).toHaveLength(1);
  });

  it("keeps an event and retries when the webhook fails", async () => {
    const { account } = await subscribe("retry@example.com", "mail");
    world.receiverStatuses.set("retry@example.com/mail", [500]);
    account.addMail("message-1");
    await worker.notify(onlySubscription(account), { resourceData: { id: "message-1" } });
    const failed = await waitFor("the failed attempt", async () =>
      (await worker.status()).deliveries.find((each: any) => each.account === "retry@example.com"),
    );
    expect(failed).toMatchObject({ outcome: "retrying", detail: 'the webhook returned HTTP 500: {"error": "refused by the receiver"}' });
    await worker.tick();
    expect(world.deliveriesTo("retry@example.com/mail")).toEqual([]);

    const firstId = failed.event_id;
    expect((await worker.admin("POST", "retry", {})).body).toEqual({ pending: 0 });
    const [delivery] = world.deliveriesTo("retry@example.com/mail");
    expect(delivery!.event.id).toBe(firstId);
    expect(delivery!.signature).toBe(expectedSignature(SECRET, delivery!));
  });

  it("renews its Graph token when Graph rejects it", async () => {
    const { account } = await subscribe("expired@example.com", "mail");
    account.rejectedTokens.add(`graph:expired@example.com:${account.renewals}`);
    account.addMail("message-1");
    await worker.notify(onlySubscription(account), { resourceData: { id: "message-1" } });
    await waitFor("the delivery", () => world.deliveriesTo("expired@example.com/mail").length === 1);
  });

  it("drops a message that no longer exists", async () => {
    const { account } = await subscribe("gone@example.com", "mail");
    await worker.notify(onlySubscription(account), { resourceData: { id: "never-existed" } });
    const dropped = await waitFor("the drop", async () =>
      (await worker.status()).deliveries.find((each: any) => each.account === "gone@example.com"),
    );
    expect(dropped).toMatchObject({ outcome: "dropped", detail: "the message no longer exists" });
  });

  it("renews a subscription on schedule before it expires", async () => {
    const account = world.account("renew@example.com");
    account.grantedExpiry = new Date(Date.now() + 3600_000).toISOString();
    await subscribe("renew@example.com", "mail");
    const subscription = onlySubscription(account);
    expect((await subscriptionStatus("renew@example.com", "mail")).expires).toBe(account.grantedExpiry);

    account.grantedExpiry = undefined;
    await worker.tick();
    expect(account.renewedSubscriptions).toEqual([subscription.id]);
    const renewed = await subscriptionStatus("renew@example.com", "mail");
    expect(Date.parse(renewed.expires) - Date.now()).toBeGreaterThan(48 * 3600_000);

    await worker.tick();
    expect(account.renewedSubscriptions).toEqual([subscription.id]);
  });

  it("renews every subscription on request", async () => {
    const { account } = await subscribe("renew-now@example.com", "mail");
    const renewed = await worker.admin("POST", "renew", {});
    expect(account.renewedSubscriptions).toEqual([onlySubscription(account).id]);
    expect(renewed.body.subscriptions.find((each: any) => each.account === "renew-now@example.com").error).toBeNull();
  });

  it("replaces a subscription that Graph lost and forwards the mail that arrived meanwhile", async () => {
    const { account } = await subscribe("lost@example.com", "mail");
    const lost = onlySubscription(account);
    account.subscriptions.clear();
    account.addMail("missed-1", { receivedDateTime: "2099-01-01T00:00:01Z" });
    account.addMail("missed-2", { receivedDateTime: "2099-01-01T00:00:02Z" });
    account.addMail("old", { receivedDateTime: "2020-01-01T00:00:00Z" });

    await worker.admin("POST", "renew", {});
    const replacement = onlySubscription(account);
    expect(replacement.id).not.toBe(lost.id);
    expect(account.folderQueries).toHaveLength(1);
    expect(account.folderQueries[0]).toMatch(/^inbox: receivedDateTime gt \d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$/);
    await waitFor("the missed mail", () => world.deliveriesTo("lost@example.com/mail").length === 2);
    expect(world.deliveriesTo("lost@example.com/mail").map((delivery) => delivery.event.data.id)).toEqual([
      "missed-1",
      "missed-2",
    ]);

    expect(await worker.notify(lost, { resourceData: { id: "old" } })).toBe(202);
    await worker.tick();
    expect(world.deliveriesTo("lost@example.com/mail")).toHaveLength(2);
  });

  describe("a backlog longer than one page", () => {
    const missed = Array.from({ length: 60 }, (_, index) => `missed-${String(index).padStart(2, "0")}`);

    async function loseWithBacklog(name: string) {
      const { account } = await subscribe(name, "mail");
      const lost = onlySubscription(account);
      for (const id of missed) account.addMail(id, { receivedDateTime: "2099-01-01T00:00:01Z" });
      account.subscriptions.clear();
      return { account, lost };
    }

    async function delivered(name: string, count: number) {
      await waitFor("the backlog", async () => {
        const { pending } = (await worker.admin("POST", "retry", {})).body;
        return pending === 0 && world.deliveriesTo(`${name}/mail`).length >= count;
      });
      return world.deliveriesTo(`${name}/mail`).map((delivery) => delivery.event.data.id).sort();
    }

    it("is forwarded whole, asking Graph once per page", async () => {
      const name = "backlog@example.com";
      const { account, lost } = await loseWithBacklog(name);
      await worker.notify(lost, { lifecycleEvent: "subscriptionRemoved" }, lost.lifecycleNotificationUrl);
      expect(await delivered(name, 60)).toEqual(missed);
      expect(account.folderQueries).toHaveLength(2);
    });

    it("is completed after a failed page, even when newer mail was forwarded first", async () => {
      const name = "backlog-failure@example.com";
      const { account } = await loseWithBacklog(name);
      account.failFolderQueryAt = 50;
      await worker.admin("POST", "renew", {});
      expect((await subscriptionStatus(name, "mail")).error).toContain("HTTP 503");
      account.addMail("newest", { receivedDateTime: "2099-01-01T00:00:09Z" });
      await worker.notify(onlySubscription(account), { resourceData: { id: "newest" } });
      expect(await delivered(name, 51)).toHaveLength(51);
      await worker.admin("POST", "renew", {});
      expect(await delivered(name, 61)).toEqual([...missed, "newest"]);
    });
  });

  it("acts on Graph's lifecycle notifications", async () => {
    const { account } = await subscribe("lifecycle@example.com", "mail");
    const subscription = onlySubscription(account);
    const lifecycle = subscription.lifecycleNotificationUrl;

    expect(await worker.notify(subscription, { lifecycleEvent: "reauthorizationRequired" }, lifecycle)).toBe(202);
    await waitFor("the reauthorization", () => account.renewedSubscriptions.length === 1);

    account.addMail("missed", { receivedDateTime: "2099-01-01T00:00:01Z" });
    await worker.notify(subscription, { lifecycleEvent: "missed" }, lifecycle);
    await waitFor("the missed mail", () => world.deliveriesTo("lifecycle@example.com/mail").length === 1);

    account.subscriptions.clear();
    await worker.notify(subscription, { lifecycleEvent: "subscriptionRemoved" }, lifecycle);
    await waitFor("the replacement subscription", () => account.subscriptions.size === 1);
    expect(onlySubscription(account).id).not.toBe(subscription.id);
  });

  it("reports why a subscription cannot be kept alive and recovers after a new sign-in", async () => {
    const { account } = await subscribe("broken@example.com", "mail");
    account.revoked = true;
    account.rejectedTokens.add(`graph:broken@example.com:${account.renewals}`);
    const failed = await worker.admin("POST", "renew", {});
    const status = failed.body.subscriptions.find((each: any) => each.account === "broken@example.com");
    expect(status.error).toContain("invalid_grant, AADSTS50173");
    expect(status.error).toContain("Run `m365 login`, then `m365 push subscribe` again.");

    account.revoked = false;
    const { subscribed } = await subscribe("broken@example.com", "mail");
    expect(subscribed.error).toBeNull();
    expect(account.renewedSubscriptions).toHaveLength(1);
  });

  it("alerts the account's webhook once when its sign-in is refused, holds its mail, and says when it is back", async () => {
    const name = "alert@example.com";
    const { account } = await subscribe(name, "mail");
    const webhook = `${name}/mail`;
    await worker.admin("PUT", `routes/${name}/teams`, { url: world.webhook(webhook), secret: SECRET });
    account.revoked = true;
    account.rejectedTokens.add(`graph:${name}:${account.renewals}`);
    account.addMail("message-1");
    await worker.notify(onlySubscription(account), { resourceData: { id: "message-1" } });

    const [alert] = await waitFor("the alert", () => world.deliveriesTo(webhook).length > 0 && world.deliveriesTo(webhook));
    expect(alert!.signature).toBe(expectedSignature(SECRET, alert!));
    expect(alert!.event).toMatchObject({
      kind: "alert",
      account: name,
      data: {
        alert: "sign_in_failed",
        affected: ["mail"],
        error: "Microsoft authentication failed (HTTP 400, invalid_grant, AADSTS50173). Run `m365 login`, then `m365 push subscribe` again.",
        fix: ["m365 login", `m365 push subscribe --account ${name} --kind mail`],
      },
    });
    expect(Object.keys(alert!.event.data)[0]).toBe("preview");
    expect(alert!.event.data.preview).toContain(`can no longer sign in to ${name}`);

    account.addMail("message-2");
    await worker.notify(onlySubscription(account), { resourceData: { id: "message-2" } });
    await worker.tick();
    await worker.admin("POST", "renew", {});
    expect((await worker.admin("POST", "retry", {})).body).toEqual({ pending: 2 });
    expect(world.deliveriesTo(webhook)).toHaveLength(1);
    const logged = (await worker.status()).deliveries.filter((each: any) => each.account === name);
    expect(logged.map((each: any) => `${each.kind} ${each.outcome}`).sort()).toEqual(["alert delivered", "mail waiting"]);

    account.revoked = false;
    await subscribe(name, "mail");
    const after = await waitFor("the recovery", () => world.deliveriesTo(webhook).length === 4 && world.deliveriesTo(webhook));
    expect(after.slice(1).map((delivery) => delivery.event.data.alert ?? delivery.event.data.id).sort()).toEqual([
      "message-1",
      "message-2",
      "sign_in_restored",
    ]);
    expect((await worker.status()).pending).toBe(0);
  });

  it("stops alerting an account whose sign-in keeps failing and recovering", async () => {
    const name = "flapping@example.com";
    const account = world.account(name);
    await worker.admin("PUT", `accounts/${name}`, account.signIn());
    await worker.admin("PUT", `routes/${name}/mail`, { url: world.webhook(`${name}/mail`), secret: SECRET });
    for (let cycle = 0; cycle < 4; cycle++) {
      account.revoked = true;
      expect((await worker.admin("PUT", `accounts/${name}`, account.signIn())).status).toBe(502);
      account.revoked = false;
      expect((await worker.admin("PUT", `accounts/${name}`, account.signIn())).status).toBe(200);
    }
    await worker.tick();
    const alerts = world.deliveriesTo(`${name}/mail`).map((delivery) => delivery.event.data.alert);
    expect(alerts).toEqual([
      "sign_in_failed",
      "sign_in_restored",
      "sign_in_failed",
      "sign_in_restored",
      "sign_in_failed",
      "sign_in_restored",
    ]);
    const dropped = (await worker.status()).deliveries.filter((each: any) => each.account === name && each.outcome === "dropped");
    expect(dropped.map((each: any) => each.detail)).toEqual(Array(2).fill("not sent: 6 alerts already went out in the last day"));
  });

  it("watches another folder when asked, replacing the earlier subscription", async () => {
    const { account } = await subscribe("folder@example.com", "mail");
    const inbox = onlySubscription(account);
    const moved = await worker.admin("PUT", "subscriptions/folder@example.com/mail", { folder_id: "AAMkAD-_=", folder: "Inbox/Clients" });
    expect(moved.body.watching).toBe("new mail in Inbox/Clients");
    expect(account.deletedSubscriptions).toEqual([inbox.id]);
    expect(onlySubscription(account).resource).toBe("me/mailFolders('AAMkAD-_=')/messages");
    const injected = await worker.admin("PUT", "subscriptions/folder@example.com/mail", { folder_id: "x')/y" });
    expect(injected.status).toBe(400);
  });

  it("passes on Graph's refusal and keeps nothing when a subscription cannot be created", async () => {
    const account = world.account("refused@example.com");
    account.subscriptionFailure = { status: 403, code: "Forbidden" };
    await worker.admin("PUT", "accounts/refused@example.com", account.signIn());
    const subscribed = await worker.admin("PUT", "subscriptions/refused@example.com/mail", {});
    expect(subscribed.status).toBe(502);
    expect(subscribed.body.error).toBe("Microsoft Graph returned HTTP 403 (Forbidden): The subscription was refused.");
    const status = await worker.status();
    expect(status.subscriptions.filter((each: any) => each.account === "refused@example.com")).toEqual([]);
    expect(status.accounts.filter((each: any) => each.account === "refused@example.com")).toEqual([]);
  });

  it("removes the Graph subscription and the sign-in when unsubscribing", async () => {
    const { account } = await subscribe("leaving@example.com", "mail");
    const subscription = onlySubscription(account);
    expect((await worker.admin("DELETE", "subscriptions/leaving@example.com/mail")).body).toEqual({ removed: true });
    expect(account.deletedSubscriptions).toEqual([subscription.id]);
    const status = await worker.status();
    expect(status.accounts.map((each: any) => each.account)).not.toContain("leaving@example.com");
    expect((await worker.admin("DELETE", "subscriptions/leaving@example.com/mail")).body).toEqual({ removed: false });
  });
});

describe("teams", () => {
  const chat = "19:ada_account@unq.gbl.spaces";
  const from = (sender: string) => `https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/${sender}`;
  const message = (id: number, fields: Record<string, unknown> = {}) => ({
    id: String(id),
    messagetype: "RichText/Html",
    imdisplayname: "Ada Lovelace",
    from: from("8:orgid:ada"),
    originalarrivaltime: "2026-12-04T10:00:00.000Z",
    content: `<p>message ${id}</p>`,
    properties: {},
    ...fields,
  });

  it("forwards messages that arrive after subscribing, and nothing older", async () => {
    const account = world.account("teams@example.com");
    account.addChatMessage(chat, message(1000));
    const { subscribed } = await subscribe("teams@example.com", "teams");
    expect(subscribed).toMatchObject({
      kind: "teams",
      watching: "direct chats, mentions of the account or of a group, and threads it wrote in",
      routed: true,
      error: null,
    });
    await worker.tick();
    expect(world.deliveriesTo("teams@example.com/teams")).toEqual([]);

    account.addChatMessage(chat, message(1001));
    account.addChatMessage(chat, message(1002, { content: "<p>second</p>" }));
    await worker.tick();
    const deliveries = world.deliveriesTo("teams@example.com/teams");
    expect(deliveries.map((delivery) => delivery.event.data.id)).toEqual(["1001", "1002"]);
    expect(deliveries[0]!.signature).toBe(expectedSignature(SECRET, deliveries[0]!));
    expect(deliveries[1]!.event).toMatchObject({
      kind: "teams",
      account: "teams@example.com",
      data: {
        chat: { name: "Ada Lovelace", id: chat, type: "OneToOneChat" },
        id: "1002",
        sender: "Ada Lovelace",
        sender_id: from("8:orgid:ada"),
        timestamp: "2026-12-04T10:00:00.000Z",
        type: "RichText/Html",
        content: "<p>second</p>",
      },
    });

    await worker.tick();
    expect(world.deliveriesTo("teams@example.com/teams")).toHaveLength(2);
    expect(account.teamsAuthorizations).toBe(1);
  });

  it("skips the account's own messages, deletions, and activity, but forwards notes to self", async () => {
    const { account } = await subscribe("self@example.com", "teams");
    const own = from(account.senderId);
    account.addChatMessage(chat, message(2001, { from: own }));
    account.addChatMessage(chat, message(2002, { messagetype: "ThreadActivity/AddMember" }));
    account.addChatMessage(chat, message(2003, { properties: { deletetime: "1796411331544" } }));
    account.addChatMessage(chat, message(2004, { messagetype: "Text", content: "kept" }));
    account.addChatMessage("48:notes", message(2005, { from: own, content: "<p>note to self</p>" }), { productThreadType: "StreamOfNotes" });
    account.addChatMessage("48:notifications", message(2006), { productThreadType: "StreamOfNotifications" });
    await worker.tick();
    const forwarded = world.deliveriesTo("self@example.com/teams").map((delivery) => delivery.event.data.id);
    expect(forwarded.sort()).toEqual(["2004", "2005"]);
  });

  const group = "19:group@thread.v2";
  const groupChat = { productThreadType: "Chat", topic: "Deploys" };
  const channel = "19:channel@thread.tacv2";
  const uatChannel = { productThreadType: "TeamsPrivateChannel", spaceThreadTopic: "UAT" };
  const mention = (mri: string, mentionType = "person") => ({
    mentions: JSON.stringify([{ "@type": "http://schema.skype.com/Mention", itemid: 0, mri, mentionType, displayName: "Someone" }]),
  });
  const workflows = { from: from("28:workflows-app"), imdisplayname: "Workflows" };

  it("forwards from group chats and channels only what concerns the account, and logs the rest", async () => {
    const name = "filter@example.com";
    const { account } = await subscribe(name, "teams");
    const me = account.senderId;
    account.addChatMessage(group, message(4001), groupChat);
    account.addChatMessage(group, message(4002, { properties: mention(me) }), groupChat);
    account.addChatMessage(group, message(4003, { properties: mention(group, "everyone") }), groupChat);
    account.addChatMessage(group, message(4006, { properties: mention("8:orgid:someone-else") }), groupChat);
    account.addChatMessage(group, message(4007, { ...workflows, properties: mention(group, "everyone") }), groupChat);
    account.addChatMessage(group, message(4004, { ...workflows, properties: mention(me) }), groupChat);
    account.addChatMessage(chat, message(4005, workflows));
    account.addChatMessage(channel, message(4010, { from: from(me), rootMessageId: "4010" }), uatChannel);
    account.addChatMessage(channel, message(4011, { rootMessageId: "4010" }), uatChannel);
    account.addChatMessage(channel, message(4012, { rootMessageId: "4000" }), uatChannel);
    account.addChatMessage(channel, message(4013, { rootMessageId: "4013", properties: mention(me) }), uatChannel);
    const inThread = (root: string) => ({
      conversationLink: `https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations/${channel};messageid=${root}`,
    });
    account.addChatMessage(channel, message(4014, inThread("4013")), uatChannel);
    account.addChatMessage(channel, message(4015, inThread("4010")), uatChannel);
    account.addChatMessage(channel, message(4016, { rootMessageId: "4016", properties: mention(channel, "channel") }), uatChannel);
    account.addChatMessage(channel, message(4017, { rootMessageId: "4016" }), uatChannel);
    account.addChatMessage(channel, message(4018, { rootMessageId: "4018", properties: mention("19:team@thread.tacv2", "team") }), uatChannel);
    account.addChatMessage(channel, message(4019, { rootMessageId: "4019", properties: mention("tag-on-call", "tag") }), uatChannel);
    await worker.tick();

    const forwarded = world.deliveriesTo(`${name}/teams`).map((delivery) => delivery.event.data);
    expect(forwarded.map((data) => data.id).sort()).toEqual(["4002", "4003", "4011", "4013", "4015", "4016", "4018", "4019"]);
    expect(forwarded.find((data) => data.id === "4011").chat).toMatchObject({ name: "UAT", type: "TeamsPrivateChannel" });
    const status = await worker.status();
    const skipped = status.skipped.filter((each: any) => each.account === name).map((each: any) => each.detail);
    expect(skipped.sort()).toEqual([
      "Ada Lovelace in Deploys: does not mention the account or a group and is not in a thread it wrote in",
      "Ada Lovelace in Deploys: does not mention the account or a group and is not in a thread it wrote in",
      "Ada Lovelace in UAT: does not mention the account or a group and is not in a thread it wrote in",
      "Ada Lovelace in UAT: does not mention the account or a group and is not in a thread it wrote in",
      "Ada Lovelace in UAT: does not mention the account or a group and is not in a thread it wrote in",
      "Workflows in Deploys: sent by an app or bot",
      "Workflows in Deploys: sent by an app or bot",
      "Workflows in Workflows: sent by an app or bot",
    ]);
    expect(status.deliveries.some((each: any) => each.outcome === "skipped")).toBe(false);
    expect(status.pending).toBe(0);
  });

  it("forwards every message when the subscription asks for it", async () => {
    const name = "unfiltered@example.com";
    const { account } = await subscribe(name, "teams");
    const everything = await worker.admin("PUT", `subscriptions/${name}/teams`, { unfiltered: "true" });
    expect(everything.body).toMatchObject({ watching: "all chats and channels" });
    account.addChatMessage(group, message(5001), groupChat);
    account.addChatMessage(group, message(5002, workflows), groupChat);
    await worker.tick();
    expect(world.deliveriesTo(`${name}/teams`).map((delivery) => delivery.event.data.id)).toEqual(["5001", "5002"]);

    await subscribe(name, "teams");
    account.addChatMessage(group, message(5003), groupChat);
    await worker.tick();
    expect(world.deliveriesTo(`${name}/teams`)).toHaveLength(2);
  });

  it("renews its Teams token when Teams rejects it, without missing a check", async () => {
    const name = "teams-expired@example.com";
    const { account } = await subscribe(name, "teams");
    account.rejectedTokens.add(`skype:${name}:${account.teamsAuthorizations}`);
    account.addChatMessage(chat, message(3501));
    await worker.tick();
    expect(world.deliveriesTo(`${name}/teams`).map((delivery) => delivery.event.data.id)).toEqual(["3501"]);
    expect(account.teamsAuthorizations).toBe(2);
    expect((await subscriptionStatus(name, "teams")).error).toBeNull();
  });

  it("reports a Teams failure and picks up where it left off", async () => {
    const { account } = await subscribe("outage@example.com", "teams");
    account.teamsDown = true;
    account.addChatMessage(chat, message(3001));
    await worker.tick();
    expect((await subscriptionStatus("outage@example.com", "teams")).error).toBe(
      "The Teams messaging service returned HTTP 401.",
    );
    expect(world.deliveriesTo("outage@example.com/teams")).toEqual([]);

    account.teamsDown = false;
    const { subscribed } = await subscribe("outage@example.com", "teams");
    expect(subscribed.error).toBeNull();
    await worker.tick();
    expect(world.deliveriesTo("outage@example.com/teams").map((delivery) => delivery.event.data.id)).toEqual(["3001"]);
    expect(account.teamsAuthorizations).toBe(3);
  });
});

describe("skip rules", () => {
  const rulesOf = async (name: string) =>
    (await worker.status()).skip_rules.filter((each: any) => each.account === name).map((each: any) => `${each.kind} ${each.rule}`);
  const skippedOf = async (name: string) => (await worker.status()).skipped.filter((each: any) => each.account === name);
  const rule = (name: string, kind: string, value: string) => `skip-rules/${name}/${kind}/${encodeURIComponent(value)}`;

  it("are added, listed, checked, and removed per account and kind", async () => {
    const name = "rules@example.com";
    const added = await worker.admin("PUT", rule(name, "mail", " Splunk@Example.NET "), {});
    expect(added.body).toEqual({ account: name, kind: "mail", rule: "splunk@example.net", added: true });
    expect((await worker.admin("PUT", rule(name, "mail", "splunk@example.net"), {})).body.added).toBe(false);
    await worker.admin("PUT", rule(name, "mail", "*@*.example.org"), {});
    await worker.admin("PUT", rule(name, "teams", "Workflows"), {});
    expect(await rulesOf(name)).toEqual(["mail *@*.example.org", "mail splunk@example.net", "teams workflows"]);
    const listed = await worker.admin("GET", "skip-rules");
    expect(listed.body.skip_rules.filter((each: any) => each.account === name)).toHaveLength(3);
    expect(listed.body.skip_rules[0].created).toMatch(/^\d{4}-\d\d-\d\dT/);

    const check = async (kind: string, sender: string) => (await worker.admin("POST", `skip-check/${name}/${kind}`, { sender })).body;
    expect(await check("mail", "Splunk <SPLUNK@example.net>")).toMatchObject({ skipped: true, rule: "splunk@example.net" });
    expect(await check("mail", "news@lists.example.org")).toMatchObject({ skipped: true, rule: "*@*.example.org" });
    expect(await check("mail", "ada@example.com")).toMatchObject({ skipped: false, rule: null });
    expect(await check("teams", "splunk@example.net")).toMatchObject({ skipped: false, rule: null });
    expect(await check("teams", "Workflows")).toMatchObject({ skipped: true, rule: "workflows" });
    expect((await worker.admin("POST", `skip-check/${name}/mail`, {})).status).toBe(400);

    expect((await worker.admin("PUT", rule(name, "mail", "John Smith"), {})).status).toBe(400);
    expect((await worker.admin("PUT", `skip-rules/${name}/mail`, {})).status).toBe(400);
    expect((await worker.admin("PUT", `skip-rules/${name}/calendar/x.example`, {})).status).toBe(404);

    const removed = await worker.admin("DELETE", rule(name, "mail", "SPLUNK@example.net"));
    expect(removed.body).toEqual({ account: name, kind: "mail", rule: "splunk@example.net", removed: true });
    expect((await worker.admin("DELETE", rule(name, "mail", "splunk@example.net"))).body.removed).toBe(false);
    expect(await rulesOf(name)).toEqual(["mail *@*.example.org", "teams workflows"]);
  });

  it("skip mail from a matching sender, log the rule that matched, and deliver the rest", async () => {
    const name = "noisy@example.com";
    const { account } = await subscribe(name, "mail");
    for (const each of ["splunk@example.net", "example.org", "*@sns.amazonaws.com"]) {
      await worker.admin("PUT", rule(name, "mail", each), {});
    }
    await worker.admin("PUT", rule("other@example.com", "mail", "ada@example.com"), {});
    await worker.admin("PUT", rule(name, "teams", "ada@example.com"), {});
    const senders: Record<string, string> = {
      "skip-1": "SPLUNK@example.net",
      "skip-2": "no-reply@mail.example.org",
      "skip-3": "no-reply@sns.amazonaws.com",
      "keep-1": "ada@example.com",
      "keep-2": "splunk@example.net.example",
    };
    for (const [id, address] of Object.entries(senders)) {
      account.addMail(id, { from: { emailAddress: { name: "Sender", address } } });
      await worker.notify(onlySubscription(account), { resourceData: { id } });
    }
    await waitFor("the kept mail", async () => world.deliveriesTo(`${name}/mail`).length >= 2 && (await worker.status()).pending === 0);
    expect(world.deliveriesTo(`${name}/mail`).map((delivery) => delivery.event.data.id).sort()).toEqual(["keep-1", "keep-2"]);

    const skipped = await skippedOf(name);
    expect(skipped.map((each: any) => `${each.rule} | ${each.detail}`).sort()).toEqual([
      "*@sns.amazonaws.com | Sender <no-reply@sns.amazonaws.com>: Subject skip-3",
      "example.org | Sender <no-reply@mail.example.org>: Subject skip-2",
      "splunk@example.net | Sender <SPLUNK@example.net>: Subject skip-1",
    ]);
    expect(skipped.every((each: any) => each.kind === "mail" && each.outcome === "skipped")).toBe(true);
    const delivered = (await worker.status()).deliveries.filter((each: any) => each.account === name);
    expect(delivered.map((each: any) => each.outcome)).toEqual(["delivered", "delivered"]);
  });

  it("follow a change of rules at once, without resubscribing", async () => {
    const name = "changing@example.com";
    const { account } = await subscribe(name, "mail");
    const arrive = async (id: string) => {
      account.addMail(id, { from: { emailAddress: { name: "Splunk", address: "splunk@example.net" } } });
      await worker.notify(onlySubscription(account), { resourceData: { id } });
      await waitFor(`${id} to be handled`, async () => {
        const status = await worker.status();
        const logged = [...status.deliveries, ...status.skipped].filter((each: any) => each.account === name);
        return status.pending === 0 && logged.length === Number(id.slice(-1));
      });
    };
    await arrive("mail-1");
    await worker.admin("PUT", rule(name, "mail", "example.net"), {});
    await arrive("mail-2");
    await worker.admin("DELETE", rule(name, "mail", "example.net"));
    await arrive("mail-3");
    expect(world.deliveriesTo(`${name}/mail`).map((delivery) => delivery.event.data.id)).toEqual(["mail-1", "mail-3"]);
    expect(await skippedOf(name)).toMatchObject([{ rule: "example.net", detail: "Splunk <splunk@example.net>: Subject mail-2" }]);
  });

  it("never skip an alert, even when a rule covers every sender", async () => {
    const name = "alerted@example.com";
    const { account } = await subscribe(name, "mail");
    const webhook = `${name}/mail`;
    await worker.admin("PUT", rule(name, "mail", "*"), {});
    await worker.admin("PUT", rule(name, "teams", "*"), {});
    account.revoked = true;
    account.rejectedTokens.add(`graph:${name}:${account.renewals}`);
    account.addMail("message-1");
    await worker.notify(onlySubscription(account), { resourceData: { id: "message-1" } });
    const [alert] = await waitFor("the alert", () => world.deliveriesTo(webhook).length > 0 && world.deliveriesTo(webhook));
    expect(alert!.event).toMatchObject({ kind: "alert", data: { alert: "sign_in_failed" } });

    account.revoked = false;
    await subscribe(name, "mail");
    const after = await waitFor("the recovery", async () => {
      await worker.tick();
      return (await worker.status()).pending === 0 && world.deliveriesTo(webhook).length === 2 && world.deliveriesTo(webhook);
    });
    expect(after.map((delivery) => delivery.event.data.alert)).toEqual(["sign_in_failed", "sign_in_restored"]);
    expect((await skippedOf(name)).map((each: any) => `${each.kind} ${each.rule}`)).toEqual(["mail *"]);
  });

  it("skip Teams messages whose sender's name or Teams ID matches", async () => {
    const name = "teamsrules@example.com";
    const { account } = await subscribe(name, "teams");
    await worker.admin("PUT", rule(name, "teams", "grace *"), {});
    await worker.admin("PUT", rule(name, "teams", "8:orgid:linus"), {});
    await worker.admin("PUT", rule(name, "mail", "ada lovelace"), {});
    const chat = "19:direct@unq.gbl.spaces";
    const message = (id: number, sender: string, mri: string) => ({
      id: String(id),
      messagetype: "Text",
      imdisplayname: sender,
      from: `https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/${mri}`,
      content: `message ${id}`,
      properties: {},
    });
    account.addChatMessage(chat, message(6001, "Grace Hopper", "8:orgid:grace"));
    account.addChatMessage(chat, message(6002, "Ada Lovelace", "8:orgid:ada"));
    account.addChatMessage(chat, message(6003, "Linus Torvalds", "8:orgid:linus"));
    await worker.tick();
    await waitFor("the Teams messages", async () => (await worker.status()).pending === 0);
    expect(world.deliveriesTo(`${name}/teams`).map((delivery) => delivery.event.data.id)).toEqual(["6002"]);
    const skipped = await skippedOf(name);
    expect(skipped.map((each: any) => `${each.kind} | ${each.rule} | ${each.detail}`).sort()).toEqual([
      "teams | 8:orgid:linus | Linus Torvalds in Linus Torvalds",
      "teams | grace * | Grace Hopper in Grace Hopper",
    ]);
  });
});

describe("status and test events", () => {
  it("sends a signed test event to a route", async () => {
    await subscribe("probe@example.com", "mail");
    const sent = await worker.admin("POST", "test/probe@example.com/mail", {});
    expect(sent.body).toMatchObject({ delivered: true, detail: "HTTP 200" });
    const [delivery] = world.deliveriesTo("probe@example.com/mail");
    expect(delivery!.event).toMatchObject({ id: sent.body.event_id, kind: "mail", account: "probe@example.com", test: true });
    expect(delivery!.signature).toBe(expectedSignature(SECRET, delivery!));
    world.receiverStatuses.set("probe@example.com/mail", [401]);
    const refused = await worker.admin("POST", "test/probe@example.com/mail", {});
    expect(refused.body).toMatchObject({ delivered: false, detail: 'HTTP 401: {"error": "refused by the receiver"}' });
    expect((await worker.status()).pending).toBe(0);
    const unrouted = await worker.admin("POST", "test/probe@example.com/teams", {});
    expect(unrouted.status).toBe(409);
  });

  it("never reveals secrets or sign-ins", async () => {
    await subscribe("private@example.com", "mail");
    const status = JSON.stringify(await worker.status());
    expect(status).toContain("private@example.com");
    expect(status).not.toContain(SECRET);
    expect(status).not.toContain("refresh:");
    expect(status).not.toContain("graph:");
    expect(status).not.toMatch(/[0-9a-f]{48}/);
  });
});
