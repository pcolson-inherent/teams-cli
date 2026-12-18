import { getRegion, getSharepointToken, getToken } from "./auth.js";
import { CHAT_TRUSTED_HOSTS, CLIENT_INFO } from "./config.js";
import { hostMatches, isSharepointHost } from "./security.js";

export interface ApiClient {
  fetch(url: string, init?: RequestInit): Promise<Response>;
  baseUrl: string;
}

async function requireToken(name: string, label: string): Promise<string> {
  const token = await getToken(name);
  if (!token) {
    console.error(
      `No valid ${label} token found. Run \`teams login\` to authenticate.`,
    );
    process.exit(1);
  }
  return token;
}

// Headers that carry credentials and must never leave the trusted hosts.
const AUTH_HEADERS = ["authorization"];

// Build a fetch wrapper bound to one API surface. Relative URLs are resolved
// against `baseUrl`. Absolute URLs (server-provided sync URLs, temporary
// download URLs) are allowed, but:
//   - only https is accepted, so a bearer token never travels in cleartext;
//   - the default (credential-bearing) headers are only attached when the
//     target host is the base host or matches `trustedHosts`. Any other host
//     gets the request without the Authorization header.
function createClient(
  baseUrl: string,
  headers: Record<string, string>,
  trustedHosts: string[] = [],
): ApiClient {
  const timeout = 30_000;
  const baseHost = new URL(baseUrl).host;
  const allowed = [baseHost, ...trustedHosts];

  return {
    baseUrl,
    async fetch(url: string, init?: RequestInit): Promise<Response> {
      const fullUrl = /^[a-z][a-z0-9+.-]*:/i.test(url)
        ? url
        : `${baseUrl}${url}`;
      const target = new URL(fullUrl);
      if (target.protocol !== "https:") {
        throw new Error(`Refusing non-HTTPS request to ${target.origin}`);
      }

      let defaults = headers;
      if (!hostMatches(target.host, allowed)) {
        defaults = Object.fromEntries(
          Object.entries(headers).filter(
            ([k]) => !AUTH_HEADERS.includes(k.toLowerCase()),
          ),
        );
      }

      return fetch(target, {
        ...init,
        headers: { ...defaults, ...init?.headers },
        signal: AbortSignal.timeout(timeout),
      });
    },
  };
}

export function getChatsvcBaseUrl(): string {
  const region = getRegion();
  return `https://teams.cloud.microsoft/api/chatsvc/${region}/v1/users/ME`;
}

export async function getChatClient(): Promise<ApiClient> {
  const token = await requireToken("ic3", "Teams chat");
  return createClient(
    getChatsvcBaseUrl(),
    {
      Authorization: `Bearer ${token}`,
      "x-ms-test-user": "False",
      "x-ms-migration": "True",
      behavioroverride: "redirectAs404",
      clientinfo: CLIENT_INFO,
    },
    CHAT_TRUSTED_HOSTS,
  );
}

export async function getSearchClient(): Promise<ApiClient> {
  const token = await requireToken("search", "search");
  return createClient("https://substrate.office.com", {
    Authorization: `Bearer ${token}`,
    "Content-Type": "application/json",
    "x-client-version": "T2.1",
  });
}

// Client for the SharePoint/Stream API that hosts meeting recordings and
// transcripts. The bearer token is audience-scoped per host, so the host must
// be supplied (derived from the recording's file URL). `recordingUrl` is the
// recording's share link, opened headlessly to intercept a token if we lack one.
export async function getStreamClient(
  host: string,
  recordingUrl: string,
): Promise<ApiClient> {
  if (!isSharepointHost(host)) {
    console.error(
      `Refusing to fetch a recording from non-SharePoint host ${host}.`,
    );
    process.exit(1);
  }
  const token = await getSharepointToken(host, recordingUrl);
  if (!token) {
    console.error(
      `Could not obtain a SharePoint token for ${host}.\n` +
        "Make sure you can open the recording in Teams, then try again (or re-run `teams login`).",
    );
    process.exit(1);
  }
  return createClient(`https://${host}`, {
    Authorization: `Bearer ${token}`,
    Accept: "application/json",
  });
}

export async function getPresenceClient(): Promise<ApiClient> {
  const token = await requireToken("presence", "presence");
  const region = getRegion();
  return createClient(`https://teams.cloud.microsoft/ups/${region}/v1`, {
    Authorization: `Bearer ${token}`,
    "Content-Type": "application/json",
  });
}
