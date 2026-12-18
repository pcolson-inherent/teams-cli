// Pure security helpers: no I/O, no imports from other project modules.

// C0/C1 control characters (except \t and \n) and Unicode bidi overrides.
// Message content is attacker-controlled (anyone in a chat can write it), so
// it must not be able to emit ANSI escape sequences (cursor moves, screen
// clears, OSC 8 hyperlinks, OSC 52 clipboard writes) or reorder text with bidi
// controls when printed to the user's terminal.
// biome-ignore lint/suspicious/noControlCharactersInRegex: matching control characters is the point
const UNSAFE_TERMINAL_CHARS = /[\u0000-\u0008\u000B-\u001F\u007F-\u009F‎‏‪-‮⁦-⁩]/g;

export function sanitizeTerminal(text: string): string {
  return text.replace(UNSAFE_TERMINAL_CHARS, "");
}

// True when `host` equals one of `patterns`, or ends with a pattern that starts
// with "." (a domain suffix, e.g. ".sharepoint.com").
export function hostMatches(host: string, patterns: string[]): boolean {
  const h = host.toLowerCase();
  return patterns.some((p) => {
    const pattern = p.toLowerCase();
    return pattern.startsWith(".") ? h.endsWith(pattern) : h === pattern;
  });
}

// A SharePoint tenant host: "<tenant>.sharepoint.com" or
// "<tenant>-my.sharepoint.com". No port, no userinfo, no nested lookalikes such
// as "sharepoint.com.attacker.example".
export function isSharepointHost(host: string): boolean {
  return /^[a-z0-9-]+\.sharepoint\.com$/i.test(host);
}

// Conversation IDs are interpolated into API paths. Reject anything that could
// change the path or the query (path separators, dot segments, query/fragment
// markers, percent-encoding, whitespace, control characters).
export function assertSafeConversationId(id: string): string {
  if (
    !id ||
    id.length > 512 ||
    /[/\\?#%\s]/.test(id) ||
    // biome-ignore lint/suspicious/noControlCharactersInRegex: rejecting control characters
    /[\u0000-\u001F\u007F]/.test(id) ||
    id.includes("..")
  ) {
    throw new Error(`Invalid conversation ID: ${JSON.stringify(id)}`);
  }
  return id;
}
