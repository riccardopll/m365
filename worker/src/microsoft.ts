const GRAPH_SCOPE = "https://graph.microsoft.com/.default offline_access openid profile";
const TEAMS_SCOPE = "https://api.spaces.skype.com/.default offline_access openid profile";
const REQUEST_TIMEOUT_MS = 20_000;

export interface Endpoints {
  login: string;
  graph: string;
  teamsAuthz: string;
  /** Overrides the messaging host that is otherwise derived from the account's region. */
  teamsMessages?: string;
}

export function endpoints(env: Env): Endpoints {
  return {
    login: env.LOGIN_URL ?? "https://login.microsoftonline.com",
    graph: env.GRAPH_URL ?? "https://graph.microsoft.com/v1.0",
    teamsAuthz: env.TEAMS_AUTHZ_URL ?? "https://authsvc.teams.microsoft.com/v1.0/authz",
    teamsMessages: env.TEAMS_MESSAGES_URL,
  };
}

/** The sign-in errors that only the account's owner can clear, by signing in again. */
const NEEDS_NEW_SIGN_IN = ["invalid_grant", "interaction_required", "login_required", "consent_required"];

export function needsNewSignIn(error: unknown): error is MicrosoftError {
  return error instanceof MicrosoftError && NEEDS_NEW_SIGN_IN.includes(error.code);
}

/** A failed call to a Microsoft service, safe to show to the account's owner. */
export class MicrosoftError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly code = "",
  ) {
    super(message);
  }
}

export interface SignIn {
  tenant: string;
  clientId: string;
  refreshToken: string;
}

export interface Tokens {
  accessToken: string;
  expiresAt: number;
  /** The refresh token to use from now on; Microsoft rotates it on every renewal. */
  refreshToken: string;
}

async function send(url: string, init: RequestInit): Promise<Response> {
  try {
    return await fetch(url, {
      ...init,
      redirect: "manual",
      signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });
  } catch (error) {
    throw new MicrosoftError(`Could not reach ${new URL(url).host}: ${describe(error)}`, 0);
  }
}

export function describe(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

async function jsonObject(response: Response): Promise<Record<string, unknown>> {
  const text = await response.text();
  if (!text) return {};
  try {
    const parsed: unknown = JSON.parse(text);
    return parsed !== null && typeof parsed === "object" ? (parsed as Record<string, unknown>) : {};
  } catch {
    return {};
  }
}

async function renew(urls: Endpoints, signIn: SignIn, scope: string): Promise<Tokens> {
  const response = await send(`${urls.login}/${signIn.tenant}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { Accept: "application/json", "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      client_id: signIn.clientId,
      grant_type: "refresh_token",
      refresh_token: signIn.refreshToken,
      scope,
    }),
  });
  const result = await jsonObject(response);
  if (!response.ok) {
    // The response body is not echoed: it can contain identifiers and tokens.
    const code = typeof result.error === "string" && /^[a-z_]{1,60}$/.test(result.error) ? result.error : "request_failed";
    const details = Array.isArray(result.error_codes)
      ? result.error_codes.filter((each) => Number.isInteger(each)).slice(0, 5).map((each) => `, AADSTS${each}`)
      : [];
    let message = `Microsoft authentication failed (HTTP ${response.status}, ${code}${details.join("")}).`;
    if (NEEDS_NEW_SIGN_IN.includes(code)) {
      message += " Run `m365 login`, then `m365 push subscribe` again.";
    }
    throw new MicrosoftError(message, response.status, code);
  }
  const accessToken = result.access_token;
  const lifetime = result.expires_in;
  if (typeof accessToken !== "string" || !accessToken || typeof lifetime !== "number" || !(lifetime > 0)) {
    throw new MicrosoftError("Microsoft authentication returned no usable access token.", response.status);
  }
  const rotated = result.refresh_token;
  return {
    accessToken,
    expiresAt: Date.now() + lifetime * 1000,
    refreshToken: typeof rotated === "string" && rotated ? rotated : signIn.refreshToken,
  };
}

export function renewGraphToken(urls: Endpoints, signIn: SignIn): Promise<Tokens> {
  return renew(urls, signIn, GRAPH_SCOPE);
}

export interface TeamsAccess {
  skypeToken: string;
  expiresAt: number;
  /** The account's own sender ID, e.g. `8:orgid:<guid>`. */
  senderId: string;
  messageHost: string;
  refreshToken: string;
}

function tokenClaims(token: string): Record<string, unknown> {
  const payload = token.split(".")[1];
  if (!payload || !/^[A-Za-z0-9_-]+$/.test(payload)) return {};
  try {
    const parsed: unknown = JSON.parse(atob(payload.replace(/-/g, "+").replace(/_/g, "/")));
    return parsed !== null && typeof parsed === "object" ? (parsed as Record<string, unknown>) : {};
  } catch {
    return {};
  }
}

/** Exchanges the sign-in for a Teams messaging token, as the Teams client does. */
export async function renewTeamsAccess(urls: Endpoints, signIn: SignIn): Promise<TeamsAccess> {
  const tokens = await renew(urls, signIn, TEAMS_SCOPE);
  const response = await send(urls.teamsAuthz, {
    method: "POST",
    headers: {
      Accept: "application/json",
      Authorization: `Bearer ${tokens.accessToken}`,
      "ms-teams-authz-type": "TokenRefresh",
    },
  });
  const failure = (reason: string) =>
    new TeamsSignInError(`Teams authentication ${reason}.`, response.status, tokens.refreshToken);
  if (!response.ok) throw failure(`failed (HTTP ${response.status})`);
  const exchanged = (await jsonObject(response)).tokens;
  const skypeToken = (exchanged as Record<string, unknown> | undefined)?.skypeToken;
  if (typeof skypeToken !== "string" || !skypeToken) throw failure("returned no token");
  const claims = tokenClaims(skypeToken);
  const { exp, rgn, skypeid } = claims;
  if (typeof exp !== "number" || typeof rgn !== "string" || !/^[a-zA-Z0-9-]+$/.test(rgn) || typeof skypeid !== "string") {
    throw failure("returned a token without an expiry, region, or account");
  }
  return {
    skypeToken,
    expiresAt: exp * 1000,
    senderId: `8:${skypeid}`,
    messageHost: urls.teamsMessages ?? `https://${rgn.toLowerCase()}.ng.msg.teams.microsoft.com`,
    refreshToken: tokens.refreshToken,
  };
}

/** A Teams exchange that failed after Microsoft had already rotated the refresh token. */
export class TeamsSignInError extends MicrosoftError {
  constructor(
    message: string,
    status: number,
    readonly refreshToken: string,
  ) {
    super(message, status);
  }
}

export interface GraphRequest {
  method?: string;
  query?: Record<string, string>;
  body?: unknown;
  textBodies?: boolean;
}

/** Calls Microsoft Graph with immutable message IDs, which survive moves between folders. */
export async function graph(
  urls: Endpoints,
  accessToken: string,
  path: string,
  request: GraphRequest = {},
): Promise<Record<string, unknown>> {
  const query = new URLSearchParams(request.query).toString().replace(/\+/g, "%20").replace(/%24/g, "$");
  const preferences = ['IdType="ImmutableId"'];
  if (request.textBodies) preferences.push('outlook.body-content-type="text"');
  const response = await send(`${urls.graph}${path}${query ? `?${query}` : ""}`, {
    method: request.method ?? "GET",
    headers: {
      Accept: "application/json",
      Authorization: `Bearer ${accessToken}`,
      Prefer: preferences.join(", "),
      ...(request.body === undefined ? {} : { "Content-Type": "application/json" }),
    },
    body: request.body === undefined ? undefined : JSON.stringify(request.body),
  });
  const result = await jsonObject(response);
  if (!response.ok) {
    const error = (result.error ?? {}) as Record<string, unknown>;
    const code = typeof error.code === "string" ? error.code.slice(0, 80) : "";
    const detail = typeof error.message === "string" ? `: ${error.message.slice(0, 300)}` : "";
    throw new MicrosoftError(
      `Microsoft Graph returned HTTP ${response.status}${code ? ` (${code})` : ""}${detail}`,
      response.status,
      code,
    );
  }
  return result;
}

/** Calls the Teams messaging service. */
export async function teamsMessaging(access: TeamsAccess, path: string): Promise<Record<string, unknown>> {
  const response = await send(`${access.messageHost}${path}`, {
    headers: {
      Accept: "application/json",
      Authentication: `skypetoken=${access.skypeToken}`,
      "User-Agent": "Mozilla/5.0 Teams/26183",
    },
  });
  if (!response.ok) {
    throw new MicrosoftError(`The Teams messaging service returned HTTP ${response.status}.`, response.status);
  }
  return jsonObject(response);
}
