import { describe, expect, it } from "vitest";

import { addressOf, sendersOf, skipRule, skipRuleMatches } from "../src/events";

describe("skip rules", () => {
  it("are stored trimmed and in lower case, and refuse what cannot be a rule", () => {
    expect(skipRule("  Splunk@Unipol.IT ")).toBe("splunk@unipol.it");
    expect(skipRule("   ")).toBeUndefined();
    expect(skipRule("a\nb")).toBeUndefined();
    expect(skipRule("x".repeat(321))).toBeUndefined();
  });

  it("match an address exactly, ignoring case", () => {
    expect(skipRuleMatches("splunk@unipol.it", "Splunk@Unipol.it")).toBe(true);
    expect(skipRuleMatches("splunk@unipol.it", "splunk@unipol.it.example")).toBe(false);
    expect(skipRuleMatches("splunk@unipol.it", "other@unipol.it")).toBe(false);
    expect(skipRuleMatches("splunk@unipol.it", "splunk@mail.unipol.it")).toBe(false);
    expect(skipRuleMatches("splunk@unipol.it", "")).toBe(false);
  });

  it("match a domain and its subdomains, with or without the @", () => {
    for (const rule of ["unipol.it", "@unipol.it"]) {
      expect(skipRuleMatches(rule, "privacy@unipol.it")).toBe(true);
      expect(skipRuleMatches(rule, "alerts@mail.unipol.it")).toBe(true);
      expect(skipRuleMatches(rule, "someone@notunipol.it")).toBe(false);
      expect(skipRuleMatches(rule, "unipol.it@example.com")).toBe(false);
    }
  });

  it("treat * as any run of characters and nothing else as special", () => {
    expect(skipRuleMatches("no-reply@*", "no-reply@berebel.it")).toBe(true);
    expect(skipRuleMatches("no-reply@*", "noreply@berebel.it")).toBe(false);
    expect(skipRuleMatches("*@*.amazonaws.com", "no-reply@sns.amazonaws.com")).toBe(true);
    expect(skipRuleMatches("*@*.amazonaws.com", "no-reply@amazonaws.com")).toBe(false);
    expect(skipRuleMatches("a.b@example.com", "axb@example.com")).toBe(false);
    expect(skipRuleMatches("a.*@example.com", "axb@example.com")).toBe(false);
    expect(skipRuleMatches("workflows*", "Workflows")).toBe(true);
    expect(skipRuleMatches("*", "anyone@example.com")).toBe(true);
  });

  it("read the address out of a mailbox", () => {
    expect(addressOf("Splunk <splunk@unipol.it>")).toBe("splunk@unipol.it");
    expect(addressOf("splunk@unipol.it")).toBe("splunk@unipol.it");
    expect(addressOf(null)).toBe("");
  });

  it("take the address of a mail and the name and Teams ID of a Teams message as its senders", () => {
    expect(sendersOf("mail", { from: "Splunk <splunk@unipol.it>" })).toEqual(["splunk@unipol.it"]);
    expect(sendersOf("teams", { sender: "Workflows", sender_id: "https://teams.example/v1/users/ME/contacts/28:bot" })).toEqual([
      "Workflows",
      "28:bot",
    ]);
    expect(sendersOf("teams", {})).toEqual(["", ""]);
  });
});
