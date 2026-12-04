import { secretsMatch } from "./events";

export { Hub } from "./hub";

function hub(env: Env) {
  return env.HUB.get(env.HUB.idFromName("hub"));
}

function refuse(status: number, error: string): Response {
  return Response.json({ error }, { status });
}

async function isAdmin(request: Request, adminToken: string): Promise<boolean> {
  const [scheme, token] = (request.headers.get("Authorization") ?? "").split(" ");
  return scheme === "Bearer" && token !== undefined && (await secretsMatch(token, adminToken));
}

export default {
  async fetch(request, env): Promise<Response> {
    const url = new URL(request.url);
    if (url.pathname === "/graph/notifications" || url.pathname === "/graph/lifecycle") {
      if (request.method !== "POST") return refuse(405, "Method not allowed.");
      // Microsoft Graph checks that this endpoint is live before it accepts a subscription.
      const validationToken = url.searchParams.get("validationToken");
      if (validationToken !== null) {
        return new Response(validationToken, { headers: { "Content-Type": "text/plain" } });
      }
      return hub(env).fetch(request);
    }
    if (url.pathname.startsWith("/admin/")) {
      if (!env.ADMIN_TOKEN) return refuse(503, "The Worker has no ADMIN_TOKEN secret.");
      if (!(await isAdmin(request, env.ADMIN_TOKEN))) return refuse(401, "The admin token is missing or wrong.");
      return hub(env).fetch(request);
    }
    return refuse(404, "Not found.");
  },

  async scheduled(_controller, env): Promise<void> {
    await hub(env).tick();
  },
} satisfies ExportedHandler<Env>;
