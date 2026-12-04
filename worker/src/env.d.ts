interface Env {
  /** Set with `wrangler secret put ADMIN_TOKEN`; authorizes the admin API. */
  ADMIN_TOKEN?: string;
  /** Service addresses, overridden only by the tests. */
  LOGIN_URL?: string;
  GRAPH_URL?: string;
  TEAMS_AUTHZ_URL?: string;
  TEAMS_MESSAGES_URL?: string;
}
