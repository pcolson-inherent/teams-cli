import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

vi.mock("../src/auth.js", () => ({
  getToken: async () => "CHAT_TOKEN",
  getSharepointToken: async () => "SP_TOKEN",
  getRegion: () => "emea",
}));

import { getChatClient, getStreamClient } from "../src/client.js";

const fetchMock = vi.fn();

beforeEach(() => {
  fetchMock.mockReset().mockResolvedValue(new Response("{}"));
  vi.stubGlobal("fetch", fetchMock);
});

afterEach(() => {
  vi.unstubAllGlobals();
});

function sentAuth(): string | undefined {
  const init = fetchMock.mock.calls[0][1] as RequestInit;
  return (init.headers as Record<string, string>).Authorization;
}

describe("ApiClient credential scoping", () => {
  it("sends the token to the base host for relative paths", async () => {
    const client = await getChatClient();
    await client.fetch(`${client.baseUrl}/conversations`);
    expect(String(fetchMock.mock.calls[0][0])).toBe(
      "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations",
    );
    expect(sentAuth()).toBe("Bearer CHAT_TOKEN");
  });

  it("sends the chat token to trusted Teams hosts (sync URLs)", async () => {
    const client = await getChatClient();
    await client.fetch("https://emea.ng.msg.teams.microsoft.com/v1/sync");
    expect(sentAuth()).toBe("Bearer CHAT_TOKEN");
  });

  it("strips the token for an untrusted absolute URL", async () => {
    const client = await getChatClient();
    await client.fetch("https://attacker.example/steal");
    expect(sentAuth()).toBeUndefined();
  });

  it("does not leak a SharePoint token to another host", async () => {
    const stream = await getStreamClient(
      "contoso-my.sharepoint.com",
      "https://contoso-my.sharepoint.com/x",
    );
    await stream.fetch("https://other.example/download?tempauth=abc");
    expect(sentAuth()).toBeUndefined();
  });

  it("refuses plain http", async () => {
    const client = await getChatClient();
    await expect(
      client.fetch("http://teams.cloud.microsoft/x"),
    ).rejects.toThrow(/non-HTTPS/);
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("refuses a non-SharePoint recording host", async () => {
    const exit = vi.spyOn(process, "exit").mockImplementation((() => {
      throw new Error("exit");
    }) as never);
    vi.spyOn(console, "error").mockImplementation(() => {});
    await expect(
      getStreamClient("evil.example", "https://evil.example/x"),
    ).rejects.toThrow("exit");
    exit.mockRestore();
  });
});
