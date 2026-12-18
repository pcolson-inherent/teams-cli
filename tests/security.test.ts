import { describe, expect, it } from "vitest";
import {
  assertSafeConversationId,
  hostMatches,
  isSharepointHost,
  sanitizeTerminal,
} from "../src/security.js";

describe("assertSafeConversationId", () => {
  it.each([
    "19:abc123@thread.v2",
    "19:aaaa_bbbb@unq.gbl.spaces",
    "48:notifications",
    "8:orgid:00000000-0000-0000-0000-000000000000",
  ])("accepts %s", (id) => {
    expect(assertSafeConversationId(id)).toBe(id);
  });

  it.each([
    "",
    "19:x/../../threads",
    "19:x?view=other",
    "19:x#frag",
    "19:x%2F..",
    "19:x y",
    "19:x\n",
    "19:..",
  ])("rejects %j", (id) => {
    expect(() => assertSafeConversationId(id)).toThrow(
      /Invalid conversation ID/,
    );
  });
});

describe("hostMatches", () => {
  it("matches exact hosts and dot-prefixed suffixes only", () => {
    const allowed = ["teams.cloud.microsoft", ".teams.microsoft.com"];
    expect(hostMatches("teams.cloud.microsoft", allowed)).toBe(true);
    expect(hostMatches("emea.ng.msg.teams.microsoft.com", allowed)).toBe(true);
    expect(hostMatches("evilteams.microsoft.com", allowed)).toBe(false);
    expect(hostMatches("teams.cloud.microsoft.evil.example", allowed)).toBe(
      false,
    );
  });
});

describe("isSharepointHost", () => {
  it("accepts tenant hosts and rejects lookalikes", () => {
    expect(isSharepointHost("contoso.sharepoint.com")).toBe(true);
    expect(isSharepointHost("contoso-my.sharepoint.com")).toBe(true);
    expect(isSharepointHost("sharepoint.com")).toBe(false);
    expect(isSharepointHost("contoso.sharepoint.com.evil.example")).toBe(false);
    expect(isSharepointHost("contoso.sharepoint.com:443")).toBe(false);
  });
});

describe("sanitizeTerminal", () => {
  it("keeps newlines and tabs, drops other control characters", () => {
    expect(sanitizeTerminal("a\tb\nc\u001b[31md\u0007\u009b")).toBe(
      "a\tb\nc[31md",
    );
  });
});
