import { isSharepointHost, sanitizeTerminal } from "./security.js";

const NAMED_ENTITIES: Record<string, string> = {
  nbsp: " ",
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
};

// Decode the HTML entities Teams emits (named + numeric). Done in one pass so
// "&amp;lt;" becomes "&lt;" (not "<"). Unknown entities are left as-is.
export function decodeEntities(text: string): string {
  return text.replace(
    /&(#x[0-9a-f]+|#[0-9]+|[a-z]+);/gi,
    (match, ent: string) => {
      if (ent[0] === "#") {
        const code =
          ent[1] === "x" || ent[1] === "X"
            ? Number.parseInt(ent.slice(2), 16)
            : Number.parseInt(ent.slice(1), 10);
        return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
      }
      return NAMED_ENTITIES[ent.toLowerCase()] ?? match;
    },
  );
}

export function stripHtml(text: string): string {
  // Line breaks and paragraph ends become newlines before tags are removed.
  let result = text.replace(/<br\s*\/?>|<\/p>/gi, "\n");
  let prev = "";
  // Repeatedly strip tags until no more remain (handles nested/partial tags)
  while (result !== prev) {
    prev = result;
    result = result.replace(/<[^>]+>/g, "");
  }
  // Decode entities after stripping tags (so "&lt;b&gt;" stays text) and
  // sanitise after decoding (so "&#27;" cannot smuggle an escape character).
  result = decodeEntities(result).replace(/\u00a0/g, " ");
  return sanitizeTerminal(result)
    .split("\n")
    .map((line) => line.trimEnd())
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

export function formatTimestamp(ts: string | null | undefined): string {
  if (!ts) return "";
  try {
    const dt = new Date(ts);
    if (Number.isNaN(dt.getTime())) throw new Error();
    const y = dt.getUTCFullYear();
    const mo = String(dt.getUTCMonth() + 1).padStart(2, "0");
    const d = String(dt.getUTCDate()).padStart(2, "0");
    const h = String(dt.getUTCHours()).padStart(2, "0");
    const mi = String(dt.getUTCMinutes()).padStart(2, "0");
    return `${y}-${mo}-${d} ${h}:${mi}`;
  } catch {
    return ts.length >= 16 ? ts.slice(0, 16) : ts;
  }
}

export function getConversationDisplayName(
  conv: Record<string, unknown>,
): string {
  const threadProps = (conv.threadProperties as Record<string, string>) ?? {};
  const topic = sanitizeTerminal(threadProps.topic ?? "");
  if (topic.trim()) return topic.trim();

  const lastMsg = (conv.lastMessage as Record<string, string>) ?? {};
  const sender = sanitizeTerminal(lastMsg.imdisplayname ?? "");
  if (sender) return `Chat with ${sender}`;

  const convId = (conv.id as string) ?? "";
  return convId.slice(0, 50);
}

export function getConversationType(conv: Record<string, unknown>): string {
  const threadProps = (conv.threadProperties as Record<string, string>) ?? {};
  const productType = threadProps.productThreadType ?? "";
  if (productType) return productType;

  const typeMap: Record<string, string> = {
    meeting: "Meeting",
    chat: "Chat",
    space: "Channel",
    streamofnotifications: "System",
    streamofmentions: "System",
  };
  return typeMap[threadProps.threadType ?? ""] ?? "Chat";
}

export function makeShortId(convId: string): string {
  // Strip prefix before first ":" (e.g. "19:" or "8:orgid:")
  let body = convId;
  const colonIdx = body.indexOf(":");
  if (colonIdx !== -1) body = body.slice(colonIdx + 1);
  // Strip domain suffix after "@"
  const atIdx = body.indexOf("@");
  if (atIdx !== -1) body = body.slice(0, atIdx);
  return body;
}

function assignShortIds(entries: Record<string, unknown>[], minLen = 4): void {
  const hashes = entries.map((e) => makeShortId(e.id as string));
  const maxLen = Math.max(...hashes.map((h) => h.length), minLen);
  let length = minLen;
  while (length <= maxLen) {
    const shortIds = hashes.map((h) => h.slice(-length));
    if (new Set(shortIds).size === shortIds.length) break;
    length++;
  }
  for (let i = 0; i < entries.length; i++) {
    entries[i].short_id = hashes[i].slice(-length);
  }
}

export interface FormattedChat {
  short_id: string;
  name: string;
  type: string;
  preview: string;
  time: string;
  id: string;
}

export function formatChatList(
  conversations: Record<string, unknown>[],
): FormattedChat[] {
  const results: Record<string, unknown>[] = [];

  for (const conv of conversations) {
    const convId = (conv.id as string) ?? "";
    if (convId.startsWith("48:")) continue;

    const lastMsg = (conv.lastMessage as Record<string, unknown>) ?? {};
    const lastBody = stripHtml((lastMsg.content as string) ?? "");
    const lastSender = sanitizeTerminal(
      (lastMsg.imdisplayname as string) ?? "",
    );
    const lastTime = formatTimestamp(lastMsg.originalarrivaltime as string);

    let preview = "";
    if (lastSender && lastBody) {
      preview = `${lastSender}: ${lastBody.slice(0, 60)}`;
    } else if (lastBody) {
      preview = lastBody.slice(0, 80);
    }

    results.push({
      short_id: "",
      name: getConversationDisplayName(conv),
      type: getConversationType(conv),
      preview,
      time: lastTime,
      id: convId,
    });
  }

  assignShortIds(results);
  return results as unknown as FormattedChat[];
}

export interface FormattedMessage {
  time: string;
  sender: string;
  body: string;
  id: string;
  // Where the message came from; set for activity-feed items (mentions,
  // notifications), whose own conversation is a system feed.
  chat?: string;
}

// Activity-feed items carry the real sender and source thread in
// `properties.activity` (an object, or a JSON string in some responses).
function activityProps(
  msg: Record<string, unknown>,
): Record<string, unknown> | null {
  const props = (msg.properties as Record<string, unknown>) ?? {};
  const raw = props.activity;
  if (!raw) return null;
  if (typeof raw === "object") return raw as Record<string, unknown>;
  if (typeof raw === "string") {
    try {
      return JSON.parse(raw) as Record<string, unknown>;
    } catch {
      return null;
    }
  }
  return null;
}

function activityChatName(activity: Record<string, unknown>): string {
  const ctx = (activity.activityContext as Record<string, unknown>) ?? {};
  const topic = String(activity.sourceThreadTopic ?? "").trim();
  const clump = String(ctx.ClumpTitle ?? "").trim();
  if (topic && clump && topic !== clump) return `${clump} > ${topic}`;
  return topic || clump;
}

export function formatMessage(
  msg: Record<string, unknown>,
): FormattedMessage | null {
  const msgType = (msg.messagetype as string) ?? "";
  if (!["RichText/Html", "Text", "RichText"].includes(msgType)) return null;

  const activity = activityProps(msg);
  const sender = sanitizeTerminal(
    String(
      msg.imdisplayname ||
        activity?.sourceUserImDisplayName ||
        (activity?.activityContext as Record<string, unknown> | undefined)
          ?.parentMessageUserImDisplayName ||
        "Unknown",
    ),
  );
  const content = stripHtml((msg.content as string) ?? "");
  if (!content) return null;

  const result: FormattedMessage = {
    time: formatTimestamp(msg.originalarrivaltime as string),
    sender,
    body: content,
    id: (msg.id as string) ?? "",
  };
  const chat = activity ? sanitizeTerminal(activityChatName(activity)) : "";
  if (chat) result.chat = chat;
  return result;
}

export interface FormattedPerson {
  name: string;
  email: string;
  mri: string;
  title: string;
  department: string;
  company: string;
  type: string;
}

export function formatPerson(person: Record<string, unknown>): FormattedPerson {
  const emails = (person.EmailAddresses as string[]) ?? [];
  const str = (v: unknown) => sanitizeTerminal(typeof v === "string" ? v : "");
  return {
    name: str(person.DisplayName),
    email: str(emails[0]),
    mri: str(person.MRI),
    title: str(person.JobTitle),
    department: str(person.Department),
    company: str(person.CompanyName),
    type: str(person.PeopleSubtype),
  };
}

export interface RecordingRef {
  name: string;
  date: string;
  fileUrl: string;
  host: string;
}

function matchAttr(xml: string, re: RegExp): string {
  return (xml.match(re)?.[1] ?? "").replace(/&amp;/g, "&").trim();
}

// Derive a human name for a recording from its URIObject, preferring the
// original filename, then the meeting title, then the file in the URL.
function recordingName(xml: string, fileUrl: string): string {
  const original = matchAttr(xml, /<OriginalName\s+v="([^"]*)"/i);
  if (original) return original;
  const title = matchAttr(xml, /<Title>([^<]*)<\/Title>/i);
  if (title) return title;
  try {
    const last = decodeURIComponent(
      new URL(fileUrl).pathname.split("/").pop() ?? "",
    );
    return last || "Recording";
  } catch {
    return "Recording";
  }
}

// Extract meeting recordings from a list of chat messages. Recordings arrive as
// `RichText/Media_CallRecording` messages whose content is a `<URIObject>` with
// a SharePoint sharing link. The recording goes through several states; only the
// finished one carries a usable link, so empty hrefs are skipped. The sharing
// URL is kept verbatim — it is what the shares API resolves to a drive item.
// De-duplicated by URL.
export function parseRecordings(
  messages: Record<string, unknown>[],
): RecordingRef[] {
  const seen = new Set<string>();
  const results: RecordingRef[] = [];

  for (const msg of messages) {
    if (msg.messagetype !== "RichText/Media_CallRecording") continue;
    const xml = (msg.content as string) ?? "";

    const fileUrl = matchAttr(xml, /<a\s+href="([^"]*)"/i);
    if (!fileUrl || seen.has(fileUrl)) continue;

    // The link is message content, so anyone in the chat controls it. Only
    // accept https links to a real SharePoint tenant host: the host is later
    // opened in the signed-in browser profile and sent a bearer token.
    let parsed: URL;
    try {
      parsed = new URL(fileUrl);
    } catch {
      continue;
    }
    if (parsed.protocol !== "https:" || parsed.username || parsed.password)
      continue;
    if (!isSharepointHost(parsed.host)) continue;
    const host = parsed.host;
    seen.add(fileUrl);

    results.push({
      name: sanitizeTerminal(recordingName(xml, fileUrl)),
      date: formatTimestamp(msg.originalarrivaltime as string),
      fileUrl,
      host,
    });
  }

  return results;
}

interface TranscriptEntry {
  id?: string | number;
  startOffset?: string;
  endOffset?: string;
  speakerDisplayName?: string;
  text?: string;
}

function parseTranscript(jsonText: string): TranscriptEntry[] {
  const data = JSON.parse(jsonText) as { entries?: TranscriptEntry[] };
  return data.entries ?? [];
}

// "HH:MM:SS(.fff)" -> seconds (rounded to ms).
export function timeToSeconds(t: string): number {
  const [h, m, s] = t.split(":");
  return (
    Math.round(
      (Number(h) * 3600 + Number(m) * 60 + Number.parseFloat(s)) * 1000,
    ) / 1000
  );
}

// seconds -> "HH:MM:SS.fff" (WebVTT cue timestamp).
export function secondsToVtt(seconds: number): string {
  const h = String(Math.floor(seconds / 3600)).padStart(2, "0");
  const m = String(Math.floor((seconds % 3600) / 60)).padStart(2, "0");
  const s = (seconds % 60).toFixed(3).padStart(6, "0");
  return `${h}:${m}:${s}`;
}

// Convert the MS Stream transcript JSON to WebVTT with <v Speaker> voice tags.
export function convertTranscriptToVtt(jsonText: string): string {
  const entries = parseTranscript(jsonText);
  let vtt = "WEBVTT\n\n";
  entries.forEach((entry, index) => {
    const start = secondsToVtt(timeToSeconds(entry.startOffset ?? "00:00:00"));
    const end = secondsToVtt(timeToSeconds(entry.endOffset ?? "00:00:00"));
    const speaker = entry.speakerDisplayName || "Unknown";
    const text = entry.text ?? "";
    vtt += `${entry.id ?? index + 1}\n`;
    vtt += `${start} --> ${end}\n`;
    vtt += `<v ${speaker}>${text}\n\n`;
  });
  return vtt;
}

// Convert the transcript JSON to readable text, merging consecutive lines from
// the same speaker into one paragraph.
export function convertTranscriptToGrouped(jsonText: string): string {
  const entries = parseTranscript(jsonText);
  const grouped: string[] = [];
  let currentSpeaker: string | null = null;
  let buffer = "";

  for (const entry of entries) {
    const speaker = entry.speakerDisplayName || "Unknown";
    const text = entry.text ?? "";
    if (speaker !== currentSpeaker) {
      if (buffer) grouped.push(`${currentSpeaker}: ${buffer.trim()}`);
      currentSpeaker = speaker;
      buffer = text;
    } else {
      buffer += ` ${text}`;
    }
  }
  if (buffer && currentSpeaker)
    grouped.push(`${currentSpeaker}: ${buffer.trim()}`);

  return grouped.join("\n\n");
}

const TRANSCRIPT_EXTENSIONS: Record<string, string> = {
  json: ".json",
  vtt: ".vtt",
  grouped: ".txt",
};

// Build a safe default output filename for a downloaded transcript.
export function transcriptFilename(name: string, format: string): string {
  const base = (name || "recording")
    .replace(/\.[^.]+$/, "") // drop extension (e.g. .mp4)
    .replace(/[^\w.-]+/g, "_")
    .replace(/^_+|_+$/g, "");
  const suffix = format === "grouped" ? "_transcript_grouped" : "_transcript";
  const ext = TRANSCRIPT_EXTENSIONS[format] ?? ".txt";
  return `${base || "recording"}${suffix}${ext}`;
}

export interface FormattedMember {
  name: string;
  role: string;
  type: string;
  mri: string;
}

export function formatMember(member: Record<string, unknown>): FormattedMember {
  const mri = sanitizeTerminal((member.id as string) ?? "");
  const name = sanitizeTerminal((member.friendlyName as string) ?? "");
  const role = sanitizeTerminal((member.role as string) ?? "User");

  let memberType = "Other";
  if (mri.startsWith("28:")) memberType = "Bot";
  else if (mri.startsWith("8:orgid:")) memberType = "User";

  return { name: name || mri, role, type: memberType, mri };
}

export interface SearchHit {
  time: string;
  sender: string;
  preview: string;
  conversationId: string;
}

// Read a key in either casing: Substrate search has answered with camelCase
// (`entitySets`) and, more recently, PascalCase (`EntitySets`).
function pick(obj: Record<string, unknown>, key: string): unknown {
  return obj[key] ?? obj[key[0].toUpperCase() + key.slice(1)];
}

function asList(value: unknown): Record<string, unknown>[] {
  return Array.isArray(value) ? (value as Record<string, unknown>[]) : [];
}

export function parseSearchResults(data: Record<string, unknown>): SearchHit[] {
  const hits: SearchHit[] = [];
  for (const entitySet of asList(pick(data, "entitySets"))) {
    for (const resultSet of asList(pick(entitySet, "resultSets"))) {
      for (const hit of asList(pick(resultSet, "results"))) {
        const source = (pick(hit, "source") as Record<string, unknown>) ?? {};
        const from =
          ((pick(source, "from") ?? pick(source, "sender")) as
            | Record<string, unknown>
            | undefined) ?? {};
        const email =
          (pick(from, "emailAddress") as Record<string, unknown>) ?? {};
        const extensions =
          ((pick(hit, "extensions") ?? pick(source, "extensions")) as
            | Record<string, unknown>
            | undefined) ?? {};
        const legacySender =
          extensions.Extension_SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId_String;

        const preview = String(
          pick(hit, "preview") ??
            pick(source, "preview") ??
            pick(hit, "hitHighlightedSummary") ??
            "",
        );
        hits.push({
          time: formatTimestamp(
            (pick(source, "dateTimeSent") ??
              pick(source, "dateTimeReceived")) as string | undefined,
          ),
          sender: sanitizeTerminal(
            String(pick(email, "name") ?? legacySender ?? ""),
          ),
          preview: stripHtml(preview),
          conversationId: sanitizeTerminal(
            String(pick(source, "clientConversationId") ?? ""),
          ),
        });
      }
    }
  }
  return hits;
}
