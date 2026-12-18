import { describe, expect, it } from "vitest";

import { addressOf, sendersOf, skipRule, skipRuleMatches } from "../src/events";

describe("skip rules", () => {
  it("are stored trimmed and in lower case, and refuse what cannot be a rule", () => {
    expect(skipRule("  Splunk@Example.NET ")).toBe("splunk@example.net");
    expect(skipRule("   ")).toBeUndefined();
    expect(skipRule("a\nb")).toBeUndefined();
    expect(skipRule("x".repeat(321))).toBeUndefined();
  });

  it("match an address exactly, ignoring case", () => {
    expect(skipRuleMatches("splunk@example.net", "Splunk@Example.net")).toBe(true);
    expect(skipRuleMatches("splunk@example.net", "splunk@example.net.example")).toBe(false);
    expect(skipRuleMatches("splunk@example.net", "other@example.net")).toBe(false);
    expect(skipRuleMatches("splunk@example.net", "splunk@mail.example.net")).toBe(false);
    expect(skipRuleMatches("splunk@example.net", "")).toBe(false);
  });

  it("match a domain and its subdomains, with or without the @", () => {
    for (const rule of ["example.net", "@example.net"]) {
      expect(skipRuleMatches(rule, "privacy@example.net")).toBe(true);
      expect(skipRuleMatches(rule, "alerts@mail.example.net")).toBe(true);
      expect(skipRuleMatches(rule, "someone@notexample.net")).toBe(false);
      expect(skipRuleMatches(rule, "example.net@example.com")).toBe(false);
    }
  });

  it("treat * as any run of characters and nothing else as special", () => {
    expect(skipRuleMatches("no-reply@*", "no-reply@example.org")).toBe(true);
    expect(skipRuleMatches("no-reply@*", "noreply@example.org")).toBe(false);
    expect(skipRuleMatches("*@*.amazonaws.com", "no-reply@sns.amazonaws.com")).toBe(true);
    expect(skipRuleMatches("*@*.amazonaws.com", "no-reply@amazonaws.com")).toBe(false);
    expect(skipRuleMatches("a.b@example.com", "axb@example.com")).toBe(false);
    expect(skipRuleMatches("a.*@example.com", "axb@example.com")).toBe(false);
    expect(skipRuleMatches("workflows*", "Workflows")).toBe(true);
    expect(skipRuleMatches("*", "anyone@example.com")).toBe(true);
  });

  it("read the address out of a mailbox", () => {
    expect(addressOf("Splunk <splunk@example.net>")).toBe("splunk@example.net");
    expect(addressOf("splunk@example.net")).toBe("splunk@example.net");
    expect(addressOf(null)).toBe("");
  });

  it("take the address of a mail and the name and Teams ID of a Teams message as its senders", () => {
    expect(sendersOf("mail", { from: "Splunk <splunk@example.net>" })).toEqual(["splunk@example.net"]);
    expect(sendersOf("teams", { sender: "Workflows", sender_id: "https://teams.example/v1/users/ME/contacts/28:bot" })).toEqual([
      "Workflows",
      "28:bot",
    ]);
    expect(sendersOf("teams", {})).toEqual(["", ""]);
  });
});
