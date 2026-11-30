import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { randomUUID } from 'crypto';
import logger from './logger.js';
import { auditLog, getUserIdentityForAudit, sanitizeArgs } from './audit-log.js';
import { isAllowed } from './enabi-allowlist.js';
import GraphClient from './graph-client.js';
import AuthManager, {
  getEndpointRequiredScopes,
  getMissingAllowedScopes,
  parseAllowedScopes,
} from './auth.js';
import { api } from './generated/client.js';
import { z } from 'zod';
import { decode as toonDecode } from '@toon-format/toon';
import { readFileSync } from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { TOOL_CATEGORIES } from './tool-categories.js';
import { getRequestTokens } from './request-context.js';
import { buildBM25Index, scoreQuery, tokenize, type BM25Index } from './lib/bm25.js';
export interface DiscoverySearchIndex {
  bm25: BM25Index;
  nameTokens: Map<string, Set<string>>;
}
import { describeToolSchema, describeUtilityToolSchema } from './lib/tool-schema.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

interface EndpointConfig {
  pathPattern: string;
  method: string;
  toolName: string;
  scopes?: string[];
  workScopes?: string[];
  returnDownloadUrl?: boolean;
  supportsTimezone?: boolean;
  supportsExpandExtendedProperties?: boolean;
  llmTip?: string;
  skipEncoding?: string[]; // Parameter names that should NOT be URL-encoded (for function-style API calls)
  contentType?: string;
  acceptType?: string; // Custom Accept header for endpoints returning non-JSON content (e.g., text/vtt)
  readOnly?: boolean; // When true, allow this endpoint in read-only mode even if method is not GET
}

const endpointsData = JSON.parse(
  readFileSync(path.join(__dirname, 'endpoints.json'), 'utf8')
) as EndpointConfig[];

/** When set to a positive integer, caps Graph `$top` on list requests (see README). */
function maxTopFromEnv(): number | undefined {
  const raw = process.env.MS365_MCP_MAX_TOP;
  if (raw === undefined || raw === '') return undefined;
  const n = Number.parseInt(raw, 10);
  if (!Number.isFinite(n) || n < 1) {
    logger.warn(
      `Ignoring invalid MS365_MCP_MAX_TOP=${JSON.stringify(raw)} (use a positive integer)`
    );
    return undefined;
  }
  return n;
}

function clampTopQueryParam(queryParams: Record<string, string>): void {
  const cap = maxTopFromEnv();
  if (cap === undefined || queryParams['$top'] === undefined) return;
  const requested = Number.parseInt(queryParams['$top'], 10);
  if (!Number.isFinite(requested) || requested <= cap) return;
  logger.info(`Clamping $top from ${requested} to ${cap} (MS365_MCP_MAX_TOP)`);
  queryParams['$top'] = String(cap);
}

/**
 * Default behavior for create-calendar-event and create-specific-calendar-event:
 * automatically add a Microsoft Teams meeting link unless the caller explicitly
 * opts out by setting `isOnlineMeeting: false` in the body, or unless the global
 * env flag MS365_MCP_DISABLE_TEAMS_DEFAULT=true is set.
 *
 * Rationale: in practice nearly every invite needs a Teams link; forgetting to
 * add one is a recurring mistake. Caller opt-out is preserved.
 */
function applyCreateEventDefaults(toolName: string, body: unknown): unknown {
  if (toolName !== 'create-calendar-event' && toolName !== 'create-specific-calendar-event') {
    return body;
  }
  if (process.env.MS365_MCP_DISABLE_TEAMS_DEFAULT === 'true') {
    return body;
  }
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    return body;
  }
  const event = body as Record<string, unknown>;
  let mutated = false;
  if (event.isOnlineMeeting === undefined) {
    event.isOnlineMeeting = true;
    mutated = true;
  }
  if (event.isOnlineMeeting === true && event.onlineMeetingProvider === undefined) {
    event.onlineMeetingProvider = 'teamsForBusiness';
    mutated = true;
  }
  if (mutated) {
    logger.info(`Applied Teams meeting defaults to ${toolName} body`);
  }
  return event;
}

/**
 * Tools that PATCH an existing event. Patching `body` on one of these detaches a
 * Teams meeting (verified live 2026-11-29): Exchange tracks the meeting through
 * its own markup in the body, so a new body without that markup leaves the event
 * with isOnlineMeeting=false and onlineMeeting=null, and attendees get an update
 * with no working Teams link.
 */
const UPDATE_EVENT_TOOLS = new Set(['update-calendar-event', 'update-specific-calendar-event']);

const EVENT_PRE_READ_SELECT = '$select=isOnlineMeeting,onlineMeeting,onlineMeetingProvider,body';
const EVENT_READ_BACK_SELECT = '$select=isOnlineMeeting,onlineMeeting';

const HTML_VOID_ELEMENTS = new Set([
  'area',
  'base',
  'br',
  'col',
  'embed',
  'hr',
  'img',
  'input',
  'link',
  'meta',
  'source',
  'track',
  'wbr',
]);

// Matches a comment (no capture groups set) or a start/end tag. Quoted attribute
// values may contain ">". The alternatives start with disjoint characters, so
// there is no catastrophic backtracking on an unterminated tag.
function htmlTagPattern(): RegExp {
  return /<!--[\s\S]*?-->|<(\/?)([a-zA-Z][a-zA-Z0-9:-]*)((?:"[^"]*"|'[^']*'|[^'">])*)>/g;
}

interface HtmlElement {
  name: string;
  openStart: number;
  openEnd: number;
  closeStart?: number;
  closeEnd?: number;
}

/**
 * Minimal tolerant element scanner: enough to find where an element starts and
 * ends. Not an HTML parser. An element that is never explicitly closed keeps no
 * closeStart/closeEnd.
 */
function scanHtmlElements(html: string): HtmlElement[] {
  const elements: HtmlElement[] = [];
  const stack: HtmlElement[] = [];
  const pattern = htmlTagPattern();
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(html)) !== null) {
    if (match[2] === undefined) continue; // comment
    const name = match[2].toLowerCase();
    if (match[1] === '/') {
      for (let i = stack.length - 1; i >= 0; i--) {
        if (stack[i].name === name) {
          stack[i].closeStart = match.index;
          stack[i].closeEnd = match.index + match[0].length;
          stack.length = i;
          break;
        }
      }
      continue;
    }
    const element: HtmlElement = {
      name,
      openStart: match.index,
      openEnd: match.index + match[0].length,
    };
    elements.push(element);
    if (!HTML_VOID_ELEMENTS.has(name) && !match[3].trimEnd().endsWith('/')) {
      stack.push(element);
    }
  }
  return elements;
}

/** True when every start tag in the fragment has a matching end tag, properly nested. */
function isBalancedHtml(fragment: string): boolean {
  const stack: string[] = [];
  const pattern = htmlTagPattern();
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(fragment)) !== null) {
    if (match[2] === undefined) continue;
    const name = match[2].toLowerCase();
    if (match[1] === '/') {
      if (stack.pop() !== name) return false;
    } else if (!HTML_VOID_ELEMENTS.has(name) && !match[3].trimEnd().endsWith('/')) {
      stack.push(name);
    }
  }
  return stack.length === 0;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Every place the Teams join link appears in an HTML body: the full joinUrl
 * (also in its `&amp;`-escaped form, since a body is HTML) and its meetup-join
 * path. Case-insensitive because Exchange does not keep the hex case of the
 * percent-encoding stable.
 */
function findTeamsLinkOccurrences(
  html: string,
  joinUrl: string
): Array<{ start: number; end: number }> {
  const needles = new Set<string>([joinUrl, joinUrl.replace(/&/g, '&amp;')]);
  try {
    const { pathname } = new URL(joinUrl);
    if (pathname.startsWith('/l/meetup-join/') || pathname.startsWith('/meet/')) {
      needles.add(pathname);
    }
  } catch {
    // Not a parseable URL: the full-string needles are all there is.
  }

  const occurrences: Array<{ start: number; end: number }> = [];
  for (const needle of needles) {
    const pattern = new RegExp(escapeRegExp(needle), 'gi');
    let match: RegExpExecArray | null;
    while ((match = pattern.exec(html)) !== null) {
      occurrences.push({ start: match.index, end: match.index + match[0].length });
    }
  }
  return occurrences;
}

export function bodyContainsTeamsLink(html: string, joinUrl: string): boolean {
  return findTeamsLinkOccurrences(html, joinUrl).length > 0;
}

/**
 * The span of the separator line containing `separator`: the outermost element
 * whose text is nothing but underscores (Outlook draws the line as a div around
 * a span of underscores), or just the underscore run when it has no such
 * wrapper.
 */
function separatorLineBounds(
  html: string,
  elements: HtmlElement[],
  separator: { start: number; end: number }
): { start: number; end: number } {
  let best: { start: number; end: number } | undefined;
  for (const el of elements) {
    if (el.closeStart === undefined || el.closeEnd === undefined) continue;
    if (el.openEnd > separator.start || el.closeStart < separator.end) continue;
    const text = html
      .slice(el.openEnd, el.closeStart)
      .replace(/<[^>]*>/g, '')
      .replace(/&nbsp;|\s/gi, '');
    if (!/^_+$/.test(text)) continue;
    if (!best || el.openStart < best.start) {
      best = { start: el.openStart, end: el.closeEnd };
    }
  }
  return best ?? separator;
}

/**
 * Cut the Teams block out of an event's old HTML body, verbatim.
 *
 * Outlook writes the block between two lines of underscores, with the join text
 * and a `System reference` anchor (href = the meetup-join URL) in between. The
 * block runs from the separator line before the first occurrence of the join
 * link to the separator line after the last one. Returns undefined, never a
 * guess, when either separator is missing or when the cut would not be
 * well-formed HTML, so the caller falls back instead of appending a mangled
 * block.
 *
 * The shape is built from the description of real invites and constructed
 * fixtures; it has not been checked against a live mailbox.
 */
export function extractTeamsBlock(html: string, joinUrl: string): string | undefined {
  const occurrences = findTeamsLinkOccurrences(html, joinUrl);
  if (occurrences.length === 0) return undefined;
  const first = Math.min(...occurrences.map((o) => o.start));
  const last = Math.max(...occurrences.map((o) => o.end));

  const separators = [...html.matchAll(/_{20,}/g)].map((m) => ({
    start: m.index as number,
    end: (m.index as number) + m[0].length,
  }));
  const opening = [...separators].reverse().find((s) => s.end <= first);
  const closing = separators.find((s) => s.start >= last);
  if (!opening || !closing) return undefined;

  const elements = scanHtmlElements(html);
  const start = separatorLineBounds(html, elements, opening).start;
  const end = separatorLineBounds(html, elements, closing).end;
  const block = html.slice(start, end);
  return isBalancedHtml(block) ? block : undefined;
}

function insertBeforeBodyClose(html: string, block: string): string {
  const closeIndex = html.search(/<\/body\s*>(?![\s\S]*<\/body\s*>)/i);
  if (closeIndex === -1) {
    return `${html}\n${block}`;
  }
  return `${html.slice(0, closeIndex)}\n${block}${html.slice(closeIndex)}`;
}

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

/** Parse a Graph tool response: JSON, or TOON when the server runs with --toon. */
function parseGraphPayload(
  response: McpResponseLike | undefined
): Record<string, unknown> | undefined {
  const text = response?.content?.[0]?.text;
  if (!text || response?.isError) return undefined;
  try {
    const parsed: unknown = JSON.parse(text);
    return isPlainRecord(parsed) ? parsed : undefined;
  } catch {
    // Not JSON: fall through to TOON.
  }
  try {
    const parsed: unknown = toonDecode(text);
    return isPlainRecord(parsed) ? parsed : undefined;
  } catch {
    return undefined;
  }
}

interface McpResponseLike {
  content?: Array<{ text?: string }>;
  isError?: boolean;
}

interface EventGraphReader {
  graphRequest: (
    path: string,
    options: { method: string; headers?: Record<string, string>; accessToken?: string }
  ) => Promise<McpResponseLike>;
}

interface TeamsPreservation {
  body: unknown;
  /** Set when the existing event is a Teams meeting: the joinUrl to compare after the PATCH. */
  originalJoinUrl?: string;
  action?: 'kept-existing-block' | 'link-already-in-body' | 'recreated';
  warnings: string[];
}

function existingTeamsJoinUrl(existing: Record<string, unknown>): string | undefined {
  if (existing.isOnlineMeeting !== true) return undefined;
  const onlineMeeting = existing.onlineMeeting;
  const joinUrl = isPlainRecord(onlineMeeting) ? onlineMeeting.joinUrl : undefined;
  if (typeof joinUrl !== 'string' || joinUrl === '') return undefined;
  const isTeams =
    existing.onlineMeetingProvider === 'teamsForBusiness' ||
    /^https:\/\/teams\.(microsoft|live)\.com\//i.test(joinUrl);
  return isTeams ? joinUrl : undefined;
}

/**
 * Keep a Teams meeting attached when the caller patches an event's `body`.
 *
 * Runs only when the PATCH carries `body`, the caller did not set
 * `isOnlineMeeting: false` (they want Teams dropped) and did not pass
 * `preserveTeams: 'none'`. It reads the event first. If the event is a Teams
 * meeting and the new body does not already carry its join link, the existing
 * Teams block is appended to the caller's HTML body unchanged, which keeps the
 * same joinUrl. A text body is converted to escaped HTML so the block fits. If
 * the block cannot be extracted, the PATCH asks for a fresh Teams meeting
 * (`isOnlineMeeting: true` + `teamsForBusiness`) and a warning says the link
 * changes. Either way the caller still sends a single PATCH: every body or
 * subject PATCH on an event with attendees mails them an update.
 *
 * Never throws and never blocks the PATCH: a failed pre-read leaves the body as
 * the caller wrote it and adds a warning.
 */
async function preserveTeamsOnEventUpdate(opts: {
  toolName: string;
  body: unknown;
  params: Record<string, unknown>;
  eventPath: string;
  graphClient: EventGraphReader;
  accessToken?: string;
}): Promise<TeamsPreservation> {
  const { toolName, params, eventPath, graphClient, accessToken } = opts;
  const unchanged: TeamsPreservation = { body: opts.body, warnings: [] };

  if (!UPDATE_EVENT_TOOLS.has(toolName) || params.preserveTeams === 'none') {
    return unchanged;
  }
  if (!isPlainRecord(opts.body) || !isPlainRecord(opts.body.body)) {
    return unchanged;
  }
  if (opts.body.isOnlineMeeting === false) {
    return unchanged;
  }
  const callerItemBody = opts.body.body;
  if (typeof callerItemBody.content !== 'string') {
    return unchanged;
  }

  let existing: Record<string, unknown> | undefined;
  try {
    existing = parseGraphPayload(
      await graphClient.graphRequest(`${eventPath}?${EVENT_PRE_READ_SELECT}`, {
        method: 'GET',
        headers: { Prefer: 'outlook.body-content-type="html"' },
        accessToken,
      })
    );
  } catch (err) {
    logger.warn(`Teams preservation pre-read threw for ${toolName}: ${(err as Error).message}`);
  }
  if (!existing) {
    return {
      ...unchanged,
      warnings: [
        'Could not read the existing event before patching its body, so Teams meeting ' +
          'preservation was skipped. If this event is a Teams meeting, the body change may have ' +
          'detached it. Check isOnlineMeeting and onlineMeeting.joinUrl on the event.',
      ],
    };
  }

  const joinUrl = existingTeamsJoinUrl(existing);
  if (!joinUrl) {
    return unchanged;
  }

  const callerContent = callerItemBody.content;
  if (bodyContainsTeamsLink(callerContent, joinUrl)) {
    logger.info(`New body for ${toolName} already carries the Teams join link; leaving it alone`);
    return { ...unchanged, originalJoinUrl: joinUrl, action: 'link-already-in-body' };
  }

  const oldItemBody = existing.body;
  const oldHtml =
    isPlainRecord(oldItemBody) &&
    typeof oldItemBody.content === 'string' &&
    String(oldItemBody.contentType).toLowerCase() === 'html'
      ? oldItemBody.content
      : undefined;
  const block = oldHtml === undefined ? undefined : extractTeamsBlock(oldHtml, joinUrl);

  const event: Record<string, unknown> = { ...opts.body };
  if (block !== undefined) {
    const callerIsHtml = String(callerItemBody.contentType).toLowerCase() === 'html';
    const callerHtml = callerIsHtml ? callerContent : plainTextToHtml(callerContent);
    event.body = {
      ...callerItemBody,
      contentType: 'html',
      content: insertBeforeBodyClose(callerHtml, block),
    };
    logger.info(`Appended the existing Teams block to the new body for ${toolName}`);
    return { body: event, originalJoinUrl: joinUrl, action: 'kept-existing-block', warnings: [] };
  }

  event.isOnlineMeeting = true;
  if (event.onlineMeetingProvider === undefined) {
    event.onlineMeetingProvider = 'teamsForBusiness';
  }
  logger.warn(`Could not extract the Teams block for ${toolName}; requesting a new Teams meeting`);
  return {
    body: event,
    originalJoinUrl: joinUrl,
    action: 'recreated',
    warnings: [
      'Teams link changed: the existing Teams block could not be extracted from the old body, ' +
        "so this update sets isOnlineMeeting: true with onlineMeetingProvider 'teamsForBusiness', " +
        'which makes Exchange create a NEW Teams meeting. Attendees who already have the old ' +
        'link must be sent the new one.',
    ],
  };
}

/**
 * After the PATCH, read the event back and report whether the Teams meeting is
 * still attached and whether its joinUrl is unchanged. Detached is reported
 * loudly: the attendees already received an update without a working meeting.
 */
async function verifyTeamsAfterEventUpdate(opts: {
  eventPath: string;
  graphClient: EventGraphReader;
  accessToken?: string;
  preservation: TeamsPreservation;
}): Promise<{ status?: Record<string, unknown>; warnings: string[] }> {
  const { eventPath, graphClient, accessToken, preservation } = opts;

  let state: Record<string, unknown> | undefined;
  try {
    state = parseGraphPayload(
      await graphClient.graphRequest(`${eventPath}?${EVENT_READ_BACK_SELECT}`, {
        method: 'GET',
        accessToken,
      })
    );
  } catch (err) {
    logger.warn(`Teams read-back threw: ${(err as Error).message}`);
  }
  if (!state) {
    return {
      warnings: [
        'Could not verify the Teams meeting after the update. Read the event back with ' +
          '$select=isOnlineMeeting,onlineMeeting and confirm onlineMeeting.joinUrl before ' +
          'reporting this as done.',
      ],
    };
  }

  const onlineMeeting = state.onlineMeeting;
  const joinUrl = isPlainRecord(onlineMeeting) ? onlineMeeting.joinUrl : undefined;
  const attached = state.isOnlineMeeting === true && typeof joinUrl === 'string' && joinUrl !== '';
  const joinUrlUnchanged = attached && joinUrl === preservation.originalJoinUrl;
  const status = { attached, joinUrlUnchanged, action: preservation.action };

  const warnings: string[] = [];
  if (!attached) {
    warnings.push(
      'TEAMS MEETING DETACHED: after this update the event is no longer a Teams meeting ' +
        '(isOnlineMeeting is not true or onlineMeeting has no joinUrl). Attendees received an ' +
        'update with no working Teams link. Re-attach it by patching isOnlineMeeting: true with ' +
        "onlineMeetingProvider 'teamsForBusiness' (this creates a NEW link), then tell the attendees."
    );
  } else if (!joinUrlUnchanged && preservation.action !== 'recreated') {
    warnings.push(
      'The Teams meeting is still attached but its joinUrl changed. Attendees who already have ' +
        'the old link must be sent the new one.'
    );
  }
  return { status, warnings };
}

/**
 * Tools whose `comment` field is inserted verbatim by Graph into an HTML
 * document (above the <hr> that precedes the quoted thread). On these,
 * plain-text newlines collapse to whitespace and the whole message renders as
 * a single paragraph — silently, with a healthy-looking API response.
 */
const COMMENT_IS_HTML_TOOLS = new Set([
  'create-reply-draft',
  'create-reply-all-draft',
  'create-forward-draft',
  'reply-mail-message',
  'reply-all-mail-message',
  'forward-mail-message',
  'reply-shared-mailbox-mail',
  'reply-all-shared-mailbox-mail',
  'forward-shared-mailbox-mail',
]);

// Deliberately strict: "a < b & c > d" is prose, not markup, so no whitespace
// is allowed between "<" and the tag name.
const HTML_TAG_PATTERN = /<\/?[a-z][a-z0-9-]*(\s[^<>]*)?\/?>/i;

function escapeHtmlText(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/**
 * Convert plain text with newlines into `<p>` paragraphs, `<br />` for
 * single line breaks within a paragraph, HTML-significant characters
 * escaped. Returns undefined when there's nothing to convert: no newlines,
 * or the text already contains an HTML tag (it's the caller's own markup).
 * Shared by normalizeCommentHtml (the `comment` field) and applySignature
 * (a plain-text Message.body that needs upgrading to hold a signature).
 */
function textToHtmlParagraphs(text: string): string | undefined {
  if (!/\r?\n/.test(text) || HTML_TAG_PATTERN.test(text)) {
    return undefined;
  }

  const html = plainTextToHtml(text);
  return html === '' ? undefined : html;
}

/**
 * Unconditional plain text to HTML: every character is treated as text, so
 * tag-like input such as "<v2>" is escaped rather than passed through. Use this
 * when the caller declared the content to be text; use textToHtmlParagraphs
 * when the content might already be the caller's own markup.
 */
function plainTextToHtml(text: string): string {
  return text
    .split(/(?:\r?\n){2,}/)
    .map((paragraph) => paragraph.trim())
    .filter((paragraph) => paragraph.length > 0)
    .map((paragraph) => `<p>${escapeHtmlText(paragraph).replace(/\r?\n/g, '<br />')}</p>`)
    .join('');
}

/**
 * Convert a plain-text `comment` into HTML paragraphs before it reaches Graph.
 *
 * Only applies when the comment contains newlines and no HTML tags — a comment
 * that already carries markup is the caller's own HTML and is left alone, and a
 * single-line comment needs no conversion. Blank lines become paragraph breaks,
 * single newlines become <br />.
 *
 * Rationale: the server is the layer that knows the comment lands inside an
 * HTML document, so the server guarantees the invariant. Documenting it in the
 * tool description is not enough — the failure is silent and depends on every
 * future caller reading carefully. Opt out with MS365_MCP_DISABLE_COMMENT_HTML=true.
 */
function normalizeCommentHtml(toolName: string, body: unknown): unknown {
  if (!COMMENT_IS_HTML_TOOLS.has(toolName)) {
    return body;
  }
  if (process.env.MS365_MCP_DISABLE_COMMENT_HTML === 'true') {
    return body;
  }
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    return body;
  }
  const payload = body as Record<string, unknown>;
  const comment = payload.comment;
  if (typeof comment !== 'string') {
    return payload;
  }

  const converted = textToHtmlParagraphs(comment);
  if (converted === undefined) {
    return payload;
  }

  payload.comment = converted;
  logger.info(`Normalized plain-text comment to HTML paragraphs for ${toolName}`);
  return payload;
}

/**
 * Tools that compose a NEW message. A new message carries no In-Reply-To or
 * References headers, so it starts its own conversation even when the subject
 * says "RE:". The recipient sees an orphan mail next to the thread it belongs to.
 *
 * 'send' is irreversible once called, so the guard refuses. 'draft' is
 * reversible, so the guard lets the call through and attaches a warning.
 */
const NEW_MESSAGE_TOOLS = new Map<string, { severity: 'send' | 'draft'; shared: boolean }>([
  ['send-mail', { severity: 'send', shared: false }],
  ['create-draft-email', { severity: 'draft', shared: false }],
  ['send-shared-mailbox-mail', { severity: 'send', shared: true }],
  ['create-shared-mailbox-draft', { severity: 'draft', shared: true }],
]);

// Swedish and English reply prefixes. Anchored: "Fråga RE: nya priser" is a
// legitimate new subject, "RE: Fråga" is a lost reply.
const REPLY_SUBJECT_PATTERN = /^\s*(re|sv|aw|antw|vs)\s*:/i;

function newMessageSubject(body: unknown): string | undefined {
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    return undefined;
  }
  const payload = body as Record<string, unknown>;
  // sendMail nests the message; the draft endpoints take a bare Message.
  const nested = payload.message;
  const container =
    nested && typeof nested === 'object' && !Array.isArray(nested)
      ? (nested as Record<string, unknown>)
      : payload;
  const subject = container.subject;
  return typeof subject === 'string' ? subject : undefined;
}

/**
 * Returns a warning when a new-message tool is being used to compose what is
 * plainly a reply, or undefined when there is nothing to flag. Opt out with
 * MS365_MCP_DISABLE_REPLY_SUBJECT_GUARD=true.
 */
function replySubjectWarning(
  toolName: string,
  body: unknown
): { severity: 'send' | 'draft'; message: string } | undefined {
  const entry = NEW_MESSAGE_TOOLS.get(toolName);
  if (!entry) {
    return undefined;
  }
  if (process.env.MS365_MCP_DISABLE_REPLY_SUBJECT_GUARD === 'true') {
    return undefined;
  }
  const subject = newMessageSubject(body);
  if (!subject || !REPLY_SUBJECT_PATTERN.test(subject)) {
    return undefined;
  }

  const alternatives = entry.shared
    ? "reply-shared-mailbox-mail or reply-all-shared-mailbox-mail, called with the source message's id"
    : "create-reply-draft (review first) or reply-mail-message (sends immediately), called with the source message's id";
  const verb = entry.severity === 'send' ? 'Refusing to send' : 'Draft created, but';

  return {
    severity: entry.severity,
    message:
      `${verb}: subject ${JSON.stringify(subject)} looks like a reply, but ${toolName} composes a ` +
      'NEW message. It gets no In-Reply-To or References headers, so it will not appear in the ' +
      `original conversation and breaks threading for the recipient. Use ${alternatives}. ` +
      'If this really is a new message, set MS365_MCP_DISABLE_REPLY_SUBJECT_GUARD=true.',
  };
}

/**
 * Which mailbox address's signature applies to this call.
 *
 * A shared-mailbox tool's own userId path parameter is the mailbox
 * actually being sent from — params.account and
 * MS365_MCP_EXPECTED_USERNAME describe the caller's identity, not the
 * mailbox, and are irrelevant there. For /me/* tools, params.account
 * (multi-account mode) wins over the single-account identity pin, which in
 * turn wins over `fallbackAddress` — the mailbox the caller is actually
 * authenticated as, passed in by executeGraphTool. That fallback exists
 * because neither params.account nor MS365_MCP_EXPECTED_USERNAME is set on a
 * normal single-account stdio call, which used to resolve to undefined and
 * skip the signature silently, advisory included.
 * Undefined means "don't guess" — no signature, no advisory.
 */
export function resolveSignatureAddress(
  toolName: string,
  params: Record<string, unknown>,
  fallbackAddress?: string
): string | undefined {
  const sharedEntry = NEW_MESSAGE_TOOLS.get(toolName);
  if (sharedEntry?.shared || COMMENT_IS_HTML_TOOLS.has(toolName)) {
    const userId = params.userId;
    if (typeof userId === 'string' && userId.length > 0) {
      return userId;
    }
  }
  const account = params.account;
  if (typeof account === 'string' && account.length > 0) {
    return account;
  }
  const expectedUsername = process.env.MS365_MCP_EXPECTED_USERNAME;
  if (expectedUsername && expectedUsername.length > 0) {
    return expectedUsername;
  }
  return fallbackAddress && fallbackAddress.length > 0 ? fallbackAddress : undefined;
}

type SignatureVariant = 'new' | 'reply';
type SignatureConfig = { new?: string; reply?: string };

/**
 * Resolved from this module's own location, never from process.cwd(): a
 * stdio MCP server inherits its working directory from whichever client
 * spawned it, so the cwd-relative path used to point at whatever repo the
 * operator happened to be sitting in, find no directory, and turn every
 * signature into a silent no-op. __dirname is <package>/src under tsx and
 * <package>/dist in the build, so one level up is the package root in both.
 * MS365_MCP_SIGNATURES_DIR still overrides, e.g. in tests.
 */
export function signaturesDir(): string {
  return process.env.MS365_MCP_SIGNATURES_DIR || path.join(__dirname, '..', 'config', 'signatures');
}

// Permissive-but-safe: rejects path separators and `..` segments while
// still matching every realistic address this codebase uses (verified
// against daniel@enabi.io and the other addresses used in this file's own
// tests).
const PLAUSIBLE_EMAIL_PATTERN = /^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+$/;

/**
 * Reads config/signatures/<address>.json. fileExists is reported
 * separately from config because a malformed file still counts as
 * "this address has been configured" for the first-time-setup advisory
 * (Task 6) — the operator has already engaged with the mechanism, so
 * nudging them toward the generator again would be noise, not help.
 * Never throws: a missing directory, missing file, or parse failure all
 * resolve to a normal return value.
 *
 * `address` can originate from caller-influenced input (e.g. a shared-
 * mailbox tool's `userId` param, which is an unconstrained `z.string()` in
 * the generated client). An address that doesn't look like a plausible
 * email is rejected before it ever reaches the filesystem, so a crafted
 * value like `../../../etc/passwd` can't be used for path traversal — it's
 * treated the same as "no file", since an implausible address was never
 * going to have a legitimate signature file anyway.
 */
export function loadSignatureConfig(address: string): {
  config: SignatureConfig | undefined;
  fileExists: boolean;
} {
  if (!PLAUSIBLE_EMAIL_PATTERN.test(address)) {
    return { config: undefined, fileExists: false };
  }
  const filePath = path.join(signaturesDir(), `${address}.json`);
  let raw: string;
  try {
    raw = readFileSync(filePath, 'utf8');
  } catch {
    return { config: undefined, fileExists: false };
  }
  try {
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      return { config: undefined, fileExists: true };
    }
    const record = parsed as Record<string, unknown>;
    const config: SignatureConfig = {};
    if (typeof record.new === 'string' && record.new.length > 0) {
      config.new = record.new;
    }
    if (typeof record.reply === 'string' && record.reply.length > 0) {
      config.reply = record.reply;
    }
    return { config, fileExists: true };
  } catch (error) {
    logger.warn(`Malformed signature file ${filePath}: ${(error as Error).message}`);
    return { config: undefined, fileExists: true };
  }
}

const SIGNATURE_MARKER_PATTERN = /<!--ms365-signature-->[\s\S]*?<!--\/ms365-signature-->/g;

/**
 * Idempotent signature insertion: strips any prior marker-wrapped block
 * before appending the current one, so a retried call or a second edit of
 * the same draft never stacks duplicates.
 */
export function insertSignatureBlock(html: string, signatureHtml: string): string {
  const withoutOldSignature = html.replace(SIGNATURE_MARKER_PATTERN, '');
  return `${withoutOldSignature}<!--ms365-signature-->${signatureHtml}<!--/ms365-signature-->`;
}

const SIGNATURE_HTML_TOOLS = new Set<string>([
  ...NEW_MESSAGE_TOOLS.keys(),
  ...COMMENT_IS_HTML_TOOLS,
]);

const FONT_MARKER_OPEN = '<!--ms365-font-->';
const FONT_MARKER_CLOSE = '<!--/ms365-font-->';

// Outlook's native compose font. A Graph-created draft carries no font, so raw
// HTML renders in the browser default (Times New Roman) next to a signature
// that has its own styling.
const DEFAULT_DRAFT_FONT_FAMILY = "Aptos, 'Aptos Display', Calibri, Helvetica, Arial, sans-serif";
const DEFAULT_DRAFT_FONT_SIZE = '12pt';

// Both overrides are written into a double-quoted style attribute, so they are
// restricted to characters that cannot close the attribute or start markup.
const SAFE_FONT_FAMILY_PATTERN = /^[A-Za-z0-9 ,'\-_.]+$/;
const SAFE_FONT_SIZE_PATTERN = /^\d+(\.\d+)?(pt|px|em|rem|%)$/;

function fontSetting(envName: string, safePattern: RegExp, fallback: string): string {
  const raw = process.env[envName]?.trim();
  if (!raw) {
    return fallback;
  }
  if (!safePattern.test(raw)) {
    logger.warn(`Ignoring ${envName}: value contains characters not allowed in a font style.`);
    return fallback;
  }
  return raw;
}

function draftFontStyle(): string {
  const family = fontSetting(
    'MS365_MCP_DRAFT_FONT_FAMILY',
    SAFE_FONT_FAMILY_PATTERN,
    DEFAULT_DRAFT_FONT_FAMILY
  );
  const size = fontSetting(
    'MS365_MCP_DRAFT_FONT_SIZE',
    SAFE_FONT_SIZE_PATTERN,
    DEFAULT_DRAFT_FONT_SIZE
  );
  return `font-family: ${family}; font-size: ${size};`;
}

// Where the caller's own text ends: our signature block, or the quoted history
// Outlook appends below a reply or forward (the appendonsend anchor, the
// divRplyFwdMsg header, or the tabindex=-1 horizontal rule).
const WRAP_BOUNDARY_PATTERN =
  /<!--ms365-signature-->|<div\s+id=["']?(?:appendonsend|divRplyFwdMsg)["']?|<hr\b[^>]*\btabindex=["']?-1/i;

// The first element of the body, skipping leading whitespace and comments.
const FIRST_OPENING_TAG_PATTERN = /^\s*(?:<!--[\s\S]*?-->\s*)*<[a-z][a-z0-9-]*\b([^>]*)>/i;
const STYLE_ATTRIBUTE_PATTERN = /\bstyle\s*=\s*(?:"([^"]*)"|'([^']*)')/i;

function setsOutermostFontFamily(html: string): boolean {
  const tag = FIRST_OPENING_TAG_PATTERN.exec(html);
  if (!tag) {
    return false;
  }
  const style = STYLE_ATTRIBUTE_PATTERN.exec(tag[1]);
  const declarations = style?.[1] ?? style?.[2] ?? '';
  return /(^|;)\s*font-family\s*:/i.test(declarations);
}

/**
 * Idempotent native-font wrapping for an HTML message body.
 *
 * Wraps only the caller's own text: anything from a signature block or from
 * quoted history onward is left verbatim, outside the wrapper. Returns the
 * input unchanged when it already carries the font marker (a retry or second
 * pass), when its first element already sets font-family (the caller chose a
 * font), or when there is no caller text above the boundary.
 */
export function wrapHtmlInDraftFont(html: string): string {
  if (html.includes(FONT_MARKER_OPEN)) {
    return html;
  }
  const boundary = html.search(WRAP_BOUNDARY_PATTERN);
  const head = boundary === -1 ? html : html.slice(0, boundary);
  const tail = boundary === -1 ? '' : html.slice(boundary);
  if (head.trim().length === 0 || setsOutermostFontFamily(head)) {
    return html;
  }
  return `${FONT_MARKER_OPEN}<div style="${draftFontStyle()}">${head}</div>${FONT_MARKER_CLOSE}${tail}`;
}

function messageBodyContainer(body: unknown): Record<string, unknown> | undefined {
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    return undefined;
  }
  const payload = body as Record<string, unknown>;
  const nested = payload.message;
  return nested && typeof nested === 'object' && !Array.isArray(nested)
    ? (nested as Record<string, unknown>)
    : payload;
}

/**
 * The mailbox address the caller is actually authenticated as, used as the
 * last resort by resolveSignatureAddress. In OAuth/HTTP mode that is the upn
 * already parsed off the request token; in stdio mode it comes from the MSAL
 * account the request will run as. Only resolved for tools that can carry a
 * signature at all, so no other tool call pays for a token-cache read, and
 * never throws: a failure here just means no fallback address.
 */
async function resolveActiveMailboxAddress(
  toolName: string,
  params: Record<string, unknown>,
  upn: string | undefined,
  authManager?: AuthManager
): Promise<string | undefined> {
  if (!SIGNATURE_HTML_TOOLS.has(toolName)) {
    return undefined;
  }
  if (process.env.MS365_MCP_DISABLE_SIGNATURES === 'true' || params.signature === 'none') {
    return undefined;
  }
  if (upn) {
    return upn;
  }
  if (!authManager) {
    return undefined;
  }
  try {
    const account = await authManager.getCurrentAccount();
    return account?.username || undefined;
  } catch (err) {
    logger.warn(`Could not resolve the active account for a signature lookup: ${err}`);
    return undefined;
  }
}

/**
 * Injects the resolved address's `new` or `reply` signature into the
 * outgoing body, and reports a first-time-setup advisory when the
 * address has no signature file at all. Never mutates in a way that
 * fails the call: every branch that can't safely apply a signature
 * returns the body unchanged.
 *
 * Must run after normalizeCommentHtml — a signature is HTML, and
 * inserting it into a comment that later got paragraph-wrapped would
 * mangle the signature markup.
 */
function applySignature(
  toolName: string,
  body: unknown,
  params: Record<string, unknown>,
  fallbackAddress?: string
): { body: unknown; advisory?: string } {
  if (!SIGNATURE_HTML_TOOLS.has(toolName)) {
    return { body };
  }
  if (process.env.MS365_MCP_DISABLE_SIGNATURES === 'true') {
    return { body };
  }
  const requestedSignature = params.signature;
  if (requestedSignature === 'none') {
    return { body };
  }

  const address = resolveSignatureAddress(toolName, params, fallbackAddress);
  if (!address) {
    logger.warn(
      `No signature applied to ${toolName}: could not resolve which mailbox address is sending. ` +
        'Pass an `account` param, or set MS365_MCP_EXPECTED_USERNAME.'
    );
    return { body };
  }

  const { config, fileExists } = loadSignatureConfig(address);
  const variant: SignatureVariant = COMMENT_IS_HTML_TOOLS.has(toolName) ? 'reply' : 'new';
  const signatureHtml = config?.[variant];

  if (!signatureHtml) {
    // resolveSignatureAddress resolves a shared-mailbox call's address from
    // its own `userId` path param (step 1 of its priority order), never from
    // an operator identity anyone has actually set up a signature for —
    // personal-mailbox tools don't define a userId param at all, so this is
    // a reliable "was this a shared-mailbox call" signal, not a new
    // per-address exclusion list. That guarantee holds on the normal
    // server.tool() registration path, where the MCP SDK wraps the
    // parameter schema in z.object() and strips unrecognized keys by
    // default. It does NOT hold under registerDiscoveryTools's
    // `execute-tool`, whose `parameters: z.record(z.string(), z.any())` passes
    // parameters through to executeGraphTool unvalidated — a caller there
    // could attach a `userId` to a personal-mailbox tool and trip this
    // signal on a call that isn't really shared-mailbox. loadSignatureConfig
    // bounds the practical impact: even a crafted userId under discovery
    // mode can only ever load a real, validly-named signature file, never
    // read an arbitrary path. Missing config here is the expected default,
    // not "first time", so it gets no advisory either.
    const isSharedMailboxAddress = typeof params.userId === 'string' && params.userId.length > 0;
    const advisory =
      fileExists || isSharedMailboxAddress
        ? undefined
        : `No signature configured for ${address}. Create one at ` +
          'https://email-signature.internal.enabi.io/ and save the HTML to ' +
          `config/signatures/${address}.json (see config/signatures/README.md).`;
    // Logged as well as returned: the advisory rides back as its own content
    // item, but a caller reading only the first item (or passing
    // excludeResponse) can still miss it, and a silently unsigned draft is
    // exactly the failure this whole path exists to make visible.
    logger.warn(
      `No ${variant} signature applied to ${toolName} for ${address}` +
        ` (looked in ${signaturesDir()}).`
    );
    return { body, advisory };
  }

  if (variant === 'reply') {
    if (!body || typeof body !== 'object' || Array.isArray(body)) {
      return { body };
    }
    const payload = body as Record<string, unknown>;
    const comment = payload.comment;
    if (typeof comment !== 'string') {
      return { body };
    }
    payload.comment = insertSignatureBlock(comment, signatureHtml);
    return { body: payload };
  }

  const container = messageBodyContainer(body);
  if (!container) {
    return { body };
  }
  const existingBody = container.body;
  const bodyContainer =
    existingBody && typeof existingBody === 'object' && !Array.isArray(existingBody)
      ? (existingBody as Record<string, unknown>)
      : {};
  const currentContent = typeof bodyContainer.content === 'string' ? bodyContainer.content : '';
  // Graph treats contentType case-insensitively and callers write both 'html'
  // and 'HTML'. Comparing the raw value sent an already-HTML body down the
  // text branch and escaped the caller's own markup into visible tags.
  const currentContentType =
    typeof bodyContainer.contentType === 'string'
      ? bodyContainer.contentType.toLowerCase()
      : bodyContainer.contentType;

  let htmlContent: string;
  if (currentContentType === 'html') {
    htmlContent = currentContent;
  } else {
    htmlContent = textToHtmlParagraphs(currentContent) ?? escapeHtmlText(currentContent);
    bodyContainer.contentType = 'html';
  }
  bodyContainer.content = insertSignatureBlock(htmlContent, signatureHtml);
  container.body = bodyContainer;
  return { body };
}

/**
 * Wraps the caller's HTML in Outlook's native compose font, so a draft does not
 * render in Times New Roman beside a styled signature.
 *
 * Runs after applySignature and is independent of it: the wrapper is applied
 * whether or not a signature exists, and wrapHtmlInDraftFont stops at the
 * signature marker, so the signature always stays outside the wrapper with its
 * own styling. A plain-text body is left alone, except that one applySignature
 * already upgraded to HTML is HTML by now and gets wrapped like any other.
 *
 * On reply and forward tools the `comment` is the caller's text only (Graph
 * adds the quoted original below it, after this runs). A body that already
 * carries quoted history is split at it, and the history is never wrapped.
 *
 * Opt out per call with `font: 'none'`, or globally with
 * MS365_MCP_DISABLE_DRAFT_FONT=true.
 */
function applyDraftFont(toolName: string, body: unknown, params: Record<string, unknown>): unknown {
  if (!SIGNATURE_HTML_TOOLS.has(toolName)) {
    return body;
  }
  if (process.env.MS365_MCP_DISABLE_DRAFT_FONT === 'true' || params.font === 'none') {
    return body;
  }
  if (!body || typeof body !== 'object' || Array.isArray(body)) {
    return body;
  }
  const payload = body as Record<string, unknown>;
  let changed = false;

  if (COMMENT_IS_HTML_TOOLS.has(toolName) && typeof payload.comment === 'string') {
    const wrappedComment = wrapHtmlInDraftFont(payload.comment);
    changed = changed || wrappedComment !== payload.comment;
    payload.comment = wrappedComment;
  }

  const messageBody = messageBodyContainer(payload)?.body;
  if (messageBody && typeof messageBody === 'object' && !Array.isArray(messageBody)) {
    const messageBodyRecord = messageBody as Record<string, unknown>;
    if (
      typeof messageBodyRecord.contentType === 'string' &&
      messageBodyRecord.contentType.toLowerCase() === 'html' &&
      typeof messageBodyRecord.content === 'string'
    ) {
      const wrappedContent = wrapHtmlInDraftFont(messageBodyRecord.content);
      changed = changed || wrappedContent !== messageBodyRecord.content;
      messageBodyRecord.content = wrappedContent;
    }
  }

  if (changed) {
    logger.info(`Applied native draft font wrapper to ${toolName} body`);
  }
  return payload;
}

type TextContent = {
  type: 'text';
  text: string;
  [key: string]: unknown;
};

type ImageContent = {
  type: 'image';
  data: string;
  mimeType: string;
  [key: string]: unknown;
};

type AudioContent = {
  type: 'audio';
  data: string;
  mimeType: string;
  [key: string]: unknown;
};

type ResourceTextContent = {
  type: 'resource';
  resource: {
    text: string;
    uri: string;
    mimeType?: string;
    [key: string]: unknown;
  };
  [key: string]: unknown;
};

type ResourceBlobContent = {
  type: 'resource';
  resource: {
    blob: string;
    uri: string;
    mimeType?: string;
    [key: string]: unknown;
  };
  [key: string]: unknown;
};

type ResourceContent = ResourceTextContent | ResourceBlobContent;

type ContentItem = TextContent | ImageContent | AudioContent | ResourceContent;

interface CallToolResult {
  content: ContentItem[];
  _meta?: Record<string, unknown>;
  isError?: boolean;

  [key: string]: unknown;
}

interface UtilityToolContext {
  graphClient: GraphClient;
  authManager?: AuthManager;
  multiAccount: boolean;
  accountNames: string[];
}

interface UtilityTool {
  name: string;
  // Synthetic for display in search-tools / get-tool-schema. The `tool:` prefix
  // marks these as non-Graph so an LLM doesn't try to construct a Graph URL from them.
  method: string;
  path: string;
  description: string;
  buildSchema: (ctx: UtilityToolContext) => Record<string, z.ZodTypeAny>;
  execute: (params: Record<string, unknown>, ctx: UtilityToolContext) => Promise<CallToolResult>;
  readOnlyHint?: boolean;
  openWorldHint?: boolean;
}

interface DisabledToolScope {
  toolName: string;
  missingScopes: string[];
}

function formatDisabledToolsForLog(disabledTools: DisabledToolScope[]): string {
  const shown = disabledTools
    .slice(0, 20)
    .map((tool) => `${tool.toolName} (missing: ${tool.missingScopes.join(', ')})`);
  const suffix =
    disabledTools.length > shown.length ? `, ... +${disabledTools.length - shown.length} more` : '';
  return `${shown.join('; ')}${suffix}`;
}

export const UTILITY_TOOLS: readonly UtilityTool[] = [
  // Enabi: parse-teams-url was removed in commit f1c0c73 — Teams is out of
  // scope and src/lib/teams-url-parser.ts no longer exists. Re-add the entry
  // here only if the file is restored and the tool is allowlisted.
  {
    name: 'download-bytes',
    method: 'GET',
    path: 'tool:download-bytes',
    description:
      'Download binary content from Microsoft Graph and return it as base64. Single tool for any binary read: drive file content, mail attachment, profile photo, Teams hosted content, meeting recording. Returns { contentType, encoding: "base64", contentLength, contentBytes }.',
    readOnlyHint: true,
    openWorldHint: true,
    buildSchema: (ctx) => {
      const schema: Record<string, z.ZodTypeAny> = {
        target: z
          .string()
          .describe(
            'Relative Microsoft Graph path starting with "/". Common paths: ' +
              '/drives/{drive-id}/items/{driveItem-id}/content (drive file content); ' +
              '/me/messages/{message-id}/attachments/{attachment-id}/$value (mail attachment, list-mail-attachments returns the IDs); ' +
              '/me/photo/$value or /users/{user-id}/photo/$value (profile photo); ' +
              '/chats/{chat-id}/messages/{chatMessage-id}/hostedContents/{chatMessageHostedContent-id}/$value (Teams chat hosted content, list-chat-message-hosted-contents returns the IDs); ' +
              '/teams/{team-id}/channels/{channel-id}/messages/{chatMessage-id}/hostedContents/{chatMessageHostedContent-id}/$value (Teams channel hosted content). ' +
              'For meeting recordings (often large), use get-meeting-recording-content which returns a URL for out-of-band download by the client.'
          ),
      };
      if (ctx.multiAccount) {
        schema['account'] = z
          .string()
          .optional()
          .describe(
            'Account to use when multiple Microsoft accounts are configured. Required when multiple accounts exist (see list-accounts).'
          );
      }
      return schema;
    },
    execute: async (params, { graphClient, authManager }) => {
      const target = params.target;
      const accountParam = params.account as string | undefined;
      if (typeof target !== 'string' || target.length === 0) {
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify({ error: 'target is required and must be a non-empty string.' }),
            },
          ],
          isError: true,
        };
      }
      if (!target.startsWith('/')) {
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify({
                error:
                  'target must be a relative Microsoft Graph path starting with "/", e.g. /me/photo/$value or /drives/{drive-id}/items/{driveItem-id}/content. Absolute URLs are not accepted; if you have an @microsoft.graph.downloadUrl, use the equivalent /content or /$value path instead (Graph 302-redirects to the same bytes).',
              }),
            },
          ],
          isError: true,
        };
      }
      try {
        let accountAccessToken: string | undefined;
        if (authManager && !authManager.isOAuthModeEnabled() && !getRequestTokens()) {
          accountAccessToken = await authManager.getTokenForAccount(accountParam);
        }
        return await graphClient.graphRequest(target, { accessToken: accountAccessToken });
      } catch (error) {
        return {
          content: [{ type: 'text', text: JSON.stringify({ error: (error as Error).message }) }],
          isError: true,
        };
      }
    },
  },
];

function registerUtilityToolWithMcp(
  server: McpServer,
  utility: UtilityTool,
  ctx: UtilityToolContext
): void {
  server.tool(
    utility.name,
    utility.description,
    utility.buildSchema(ctx),
    {
      title: utility.name,
      readOnlyHint: utility.readOnlyHint ?? true,
      openWorldHint: utility.openWorldHint ?? true,
    },
    async (params) => utility.execute(params, ctx)
  );
}

async function executeGraphTool(
  tool: (typeof api.endpoints)[0],
  config: EndpointConfig | undefined,
  graphClient: GraphClient,
  params: Record<string, unknown>,
  authManager?: AuthManager
): Promise<CallToolResult> {
  logger.info(`Tool ${tool.alias} called with params: ${JSON.stringify(params)}`);

  const requestId = randomUUID();
  const startTime = Date.now();
  const upn = getUserIdentityForAudit(getRequestTokens()?.accessToken);
  const httpMethod = tool.method.toUpperCase();
  const auditAccount = (params.account as string | undefined) ?? undefined;
  const sanitizedArgs = sanitizeArgs(params) as Record<string, unknown>;

  try {
    // Resolve account-specific token if `account` parameter is provided (or auto-resolve for single account).
    // Skip in OAuth/HTTP mode — let the request context drive token selection via GraphClient.
    // Also skip when a request-context token exists (HTTP/OAuth flow where token comes from middleware).
    let accountAccessToken: string | undefined;
    if (authManager && !authManager.isOAuthModeEnabled() && !getRequestTokens()) {
      const accountParam = params.account as string | undefined;
      try {
        accountAccessToken = await authManager.getTokenForAccount(accountParam);
      } catch (err) {
        return {
          content: [
            {
              type: 'text',
              text: JSON.stringify({ error: (err as Error).message }),
            },
          ],
          isError: true,
        };
      }
    }

    const parameterDefinitions = tool.parameters || [];

    let path = tool.path;
    const queryParams: Record<string, string> = {};
    const headers: Record<string, string> = {};
    let body: unknown = null;

    for (const [paramName, paramValue] of Object.entries(params)) {
      // Skip control parameters - not part of the Microsoft Graph API
      if (
        [
          'account',
          'fetchAllPages',
          'includeHeaders',
          'excludeResponse',
          'timezone',
          'expandExtendedProperties',
          'signature',
          'font',
          'preserveTeams',
        ].includes(paramName)
      ) {
        continue;
      }

      // Ok, so, MCP clients (such as claude code) doesn't support $ in parameter names,
      // and others might not support __, so we strip them in hack.ts and restore them here
      const odataParams = [
        'filter',
        'select',
        'expand',
        'orderby',
        'skip',
        'top',
        'count',
        'search',
        'format',
      ];
      // Handle both "top" and "$top" formats - strip $ if present, then re-add it
      const normalizedParamName = paramName.startsWith('$') ? paramName.slice(1) : paramName;
      const isOdataParam = odataParams.includes(normalizedParamName.toLowerCase());
      const fixedParamName = isOdataParam ? `$${normalizedParamName.toLowerCase()}` : paramName;
      // Convert kebab-case param names to camelCase for path param matching.
      // endpoints.json uses {message-id} but hack.ts extracts :messageId (camelCase) from the path.
      // LLMs may pass "message-id" (kebab) — we normalize so both forms work.
      const camelCaseParamName = paramName.replace(/-([a-z])/g, (_, c: string) => c.toUpperCase());

      // Look up param definition using normalized name (without $) for OData params,
      // or camelCase equivalent for kebab-case path params
      const paramDef = parameterDefinitions.find(
        (p) =>
          p.name === paramName ||
          p.name === camelCaseParamName ||
          (isOdataParam && p.name === normalizedParamName)
      );

      if (paramDef) {
        switch (paramDef.type) {
          case 'Path': {
            // Check if this parameter should skip URL encoding (for function-style API calls)
            const shouldSkipEncoding = config?.skipEncoding?.includes(paramName) ?? false;
            // Use encodeURIComponent but preserve '=' which is valid in path segments (RFC 3986)
            // and commonly appears in Microsoft Graph base64-encoded resource IDs.
            // Without this, IDs like "AAMk...AAA=" become "AAMk...AAA%3D" causing 404 errors.
            // First we encode, then unencode. Crazy, check out https://github.com/Softeria/ms-365-mcp-server/issues/245
            const encodedValue = shouldSkipEncoding
              ? (paramValue as string)
              : encodeURIComponent(paramValue as string).replace(/%3D/g, '=');

            // Replace both the original param name and the camelCase variant
            // to handle {message-id} (endpoints.json) and :messageId (generated client) formats
            path = path
              .replace(`{${paramName}}`, encodedValue)
              .replace(`:${paramName}`, encodedValue)
              .replace(`{${camelCaseParamName}}`, encodedValue)
              .replace(`:${camelCaseParamName}`, encodedValue);
            break;
          }

          case 'Query':
            if (paramValue !== '' && paramValue != null) {
              queryParams[fixedParamName] = `${paramValue}`;
            }
            break;

          case 'Body':
            if (paramDef.schema) {
              const parseResult = paramDef.schema.safeParse(paramValue);
              if (!parseResult.success) {
                const wrapped = { [paramName]: paramValue };
                const wrappedResult = paramDef.schema.safeParse(wrapped);
                if (wrappedResult.success) {
                  logger.info(
                    `Auto-corrected parameter '${paramName}': AI passed nested field directly, wrapped it as {${paramName}: ...}`
                  );
                  body = wrapped;
                } else {
                  body = paramValue;
                }
              } else {
                body = paramValue;
              }
            } else {
              body = paramValue;
            }
            break;

          case 'Header':
            headers[fixedParamName] = `${paramValue}`;
            break;
        }
      } else if (paramName === 'body') {
        body = paramValue;
        logger.info(`Set body param: ${JSON.stringify(body)}`);
      } else if (
        path.includes(`:${paramName}`) ||
        path.includes(`{${paramName}}`) ||
        path.includes(`:${camelCaseParamName}`) ||
        path.includes(`{${camelCaseParamName}}`)
      ) {
        // Fallback: path param not declared in tool.parameters (generated client omits them).
        // Replace placeholder directly so the URL is valid.
        const encodedValue = encodeURIComponent(paramValue as string).replace(/%3D/g, '=');
        path = path
          .replace(`{${paramName}}`, encodedValue)
          .replace(`:${paramName}`, encodedValue)
          .replace(`{${camelCaseParamName}}`, encodedValue)
          .replace(`:${camelCaseParamName}`, encodedValue);
        logger.info(`Path param fallback: replaced :${camelCaseParamName} with encoded value`);
      }
    }

    clampTopQueryParam(queryParams);

    body = applyCreateEventDefaults(tool.alias, body);
    body = normalizeCommentHtml(tool.alias, body);

    const signatureResult = applySignature(
      tool.alias,
      body,
      params,
      await resolveActiveMailboxAddress(tool.alias, params, upn, authManager)
    );
    body = signatureResult.body;
    body = applyDraftFont(tool.alias, body, params);

    // Keep a Teams meeting attached when an event body is patched. `path` holds
    // the resolved event path here; the query string is appended further down.
    const teamsPreservation = await preserveTeamsOnEventUpdate({
      toolName: tool.alias,
      body,
      params,
      eventPath: path,
      graphClient,
      accessToken: accountAccessToken,
    });
    body = teamsPreservation.body;

    const threadingWarning = replySubjectWarning(tool.alias, body);
    if (threadingWarning?.severity === 'send') {
      logger.warn(`Reply-subject guard blocked ${tool.alias}: ${threadingWarning.message}`);
      auditLog({
        event: 'tool.call',
        request_id: requestId,
        user_principal_name: upn,
        tool: tool.alias,
        http_method: httpMethod,
        status: 'error',
        duration_ms: Date.now() - startTime,
        error_type: 'ReplySubjectGuard',
        args: sanitizedArgs,
        account: auditAccount,
      });
      return {
        content: [{ type: 'text', text: JSON.stringify({ error: threadingWarning.message }) }],
        isError: true,
      };
    }
    if (threadingWarning) {
      logger.warn(`Reply-subject guard warning on ${tool.alias}: ${threadingWarning.message}`);
    }

    const preferValues: string[] = [];

    // Handle timezone parameter for calendar endpoints
    if (config?.supportsTimezone && params.timezone) {
      preferValues.push(`outlook.timezone="${params.timezone}"`);
      logger.info(`Setting timezone preference: outlook.timezone="${params.timezone}"`);
    }

    const bodyFormat = process.env.MS365_MCP_BODY_FORMAT || 'text';
    if (bodyFormat !== 'html' && tool.method.toUpperCase() === 'GET') {
      preferValues.push(`outlook.body-content-type="${bodyFormat}"`);
    }

    if (preferValues.length > 0) {
      headers['Prefer'] = preferValues.join(', ');
    }

    // Handle expandExtendedProperties parameter for calendar endpoints
    if (config?.supportsExpandExtendedProperties && params.expandExtendedProperties === true) {
      const expandValue = 'singleValueExtendedProperties';
      if (queryParams['$expand']) {
        queryParams['$expand'] += `,${expandValue}`;
      } else {
        queryParams['$expand'] = expandValue;
      }
      logger.info(`Adding $expand=${expandValue} for extended properties`);
    }

    if (config?.contentType) {
      headers['Content-Type'] = config.contentType;
      logger.info(`Setting custom Content-Type: ${config.contentType}`);
    }

    if (config?.acceptType) {
      headers['Accept'] = config.acceptType;
      logger.info(`Setting custom Accept: ${config.acceptType}`);
    }

    if (Object.keys(queryParams).length > 0) {
      const queryString = Object.entries(queryParams)
        .map(([key, value]) => `${key}=${encodeURIComponent(value).replace(/%2C/gi, ',')}`)
        .join('&');
      path = `${path}${path.includes('?') ? '&' : '?'}${queryString}`;
    }

    const options: {
      method: string;
      headers: Record<string, string>;
      body?: string | Buffer | Uint8Array;
      rawResponse?: boolean;
      includeHeaders?: boolean;
      excludeResponse?: boolean;
      queryParams?: Record<string, string>;
      accessToken?: string;
    } = {
      method: tool.method.toUpperCase(),
      headers,
    };

    if (options.method !== 'GET' && body) {
      if (tool.requestFormat === 'binary' && typeof body === 'string') {
        options.body = Buffer.from(body, 'base64');
        if (!config?.contentType) {
          headers['Content-Type'] = 'application/octet-stream';
        }
      } else if (config?.contentType === 'text/html') {
        if (typeof body === 'string') {
          options.body = body;
        } else if (typeof body === 'object' && 'content' in body) {
          options.body = (body as { content: string }).content;
        } else {
          options.body = String(body);
        }
      } else {
        options.body = typeof body === 'string' ? body : JSON.stringify(body);
      }
    }

    const isProbablyMediaContent =
      tool.errors?.some((error) => error.description === 'Retrieved media content') ||
      path.endsWith('/content');

    if (config?.returnDownloadUrl && path.endsWith('/content')) {
      path = path.replace(/\/content$/, '');
      logger.info(
        `Auto-returning download URL for ${tool.alias} (returnDownloadUrl=true in endpoints.json)`
      );
    } else if (isProbablyMediaContent) {
      options.rawResponse = true;
    }

    // Set includeHeaders if requested
    if (params.includeHeaders === true) {
      options.includeHeaders = true;
    }

    // Set excludeResponse if requested
    if (params.excludeResponse === true) {
      options.excludeResponse = true;
    }

    // Pass account-resolved token if available
    if (accountAccessToken) {
      options.accessToken = accountAccessToken;
    }

    // Redact accessToken from log output to prevent credential leakage
    const { accessToken: _redacted, ...safeOptions } = options;
    logger.info(
      `Making graph request to ${path} with options: ${JSON.stringify(safeOptions)}${_redacted ? ' [accessToken=REDACTED]' : ''}`
    );

    let response = await graphClient.graphRequest(path, options);

    const fetchAllPages = params.fetchAllPages === true;
    if (fetchAllPages && response?.content?.[0]?.text) {
      try {
        let combinedResponse = JSON.parse(response.content[0].text);
        let allItems = combinedResponse.value || [];
        let nextLink = combinedResponse['@odata.nextLink'];
        let pageCount = 1;
        const maxPages = 100;
        const maxItems = 10_000;

        while (nextLink && pageCount < maxPages && allItems.length < maxItems) {
          logger.info(`Fetching page ${pageCount + 1} from: ${nextLink}`);

          // Extract path + query string from the nextLink URL.
          // Pass the full path (with query string) as the endpoint so that
          // $skiptoken and other pagination params are preserved.
          // Previously, query params were extracted into nextOptions.queryParams
          // but graphRequest/performRequest never read that field — they were lost.
          const url = new URL(nextLink);
          const nextPath = url.pathname.replace('/v1.0', '') + url.search;
          const nextOptions = { ...options };

          const nextResponse = await graphClient.graphRequest(nextPath, nextOptions);
          if (nextResponse?.content?.[0]?.text) {
            const nextJsonResponse = JSON.parse(nextResponse.content[0].text);
            if (nextJsonResponse.value && Array.isArray(nextJsonResponse.value)) {
              allItems = allItems.concat(nextJsonResponse.value);
            }
            nextLink = nextJsonResponse['@odata.nextLink'];
            pageCount++;
          } else {
            break;
          }
        }

        if (pageCount >= maxPages) {
          logger.warn(`Reached maximum page limit (${maxPages}) for pagination`);
        }
        if (allItems.length >= maxItems) {
          logger.warn(
            `Reached maximum item limit (${maxItems}) for pagination — truncated at ${allItems.length} items`
          );
        }

        combinedResponse.value = allItems;
        if (combinedResponse['@odata.count']) {
          combinedResponse['@odata.count'] = allItems.length;
        }
        delete combinedResponse['@odata.nextLink'];

        response.content[0].text = JSON.stringify(combinedResponse);

        logger.info(
          `Pagination complete: collected ${allItems.length} items across ${pageCount} pages`
        );
      } catch (e) {
        logger.error(`Error during pagination: ${e}`);
      }
    }

    if (response?.content?.[0]?.text) {
      const responseText = response.content[0].text;
      logger.info(`Response size: ${responseText.length} characters`);

      try {
        const jsonResponse = JSON.parse(responseText);
        if (jsonResponse.value && Array.isArray(jsonResponse.value)) {
          logger.info(`Response contains ${jsonResponse.value.length} items`);
        }
        if (jsonResponse['@odata.nextLink']) {
          logger.info(`Response has pagination nextLink: ${jsonResponse['@odata.nextLink']}`);
        }
      } catch {
        // Non-JSON response
      }
    }

    // Convert McpResponse to CallToolResult with the correct structure
    const content: ContentItem[] = response.content.map((item) => ({
      type: 'text' as const,
      text: item.text,
    }));

    if (teamsPreservation.originalJoinUrl !== undefined || teamsPreservation.warnings.length > 0) {
      const teamsWarnings = [...teamsPreservation.warnings];
      if (!response.isError && teamsPreservation.originalJoinUrl !== undefined) {
        const verification = await verifyTeamsAfterEventUpdate({
          eventPath: path,
          graphClient,
          accessToken: accountAccessToken,
          preservation: teamsPreservation,
        });
        if (verification.status) {
          content.push({
            type: 'text' as const,
            text: JSON.stringify({ teamsMeeting: verification.status }),
          });
        }
        teamsWarnings.push(...verification.warnings);
      }
      if (!response.isError) {
        for (const message of teamsWarnings) {
          content.push({ type: 'text' as const, text: JSON.stringify({ warning: message }) });
        }
      }
    }

    if (threadingWarning) {
      content.push({
        type: 'text' as const,
        text: JSON.stringify({ warning: threadingWarning.message }),
      });
    }

    if (signatureResult.advisory) {
      content.push({
        type: 'text' as const,
        text: JSON.stringify({ signatureSuggestion: signatureResult.advisory }),
      });
    }

    auditLog({
      event: 'tool.call',
      request_id: requestId,
      user_principal_name: upn,
      tool: tool.alias,
      http_method: httpMethod,
      status: response.isError ? 'error' : 'success',
      duration_ms: Date.now() - startTime,
      args: sanitizedArgs,
      account: auditAccount,
    });

    return {
      content,
      _meta: response._meta,
      isError: response.isError,
    };
  } catch (error) {
    const err = error as { name?: string; code?: string | number; status?: string | number };
    logger.error(`Error in tool ${tool.alias}: ${(error as Error).message}`);
    auditLog({
      event: 'tool.call',
      request_id: requestId,
      user_principal_name: upn,
      tool: tool.alias,
      http_method: httpMethod,
      status: 'error',
      duration_ms: Date.now() - startTime,
      error_type: err?.name || 'Error',
      error_code: err?.status ?? err?.code,
      args: sanitizedArgs,
      account: auditAccount,
    });
    return {
      content: [
        {
          type: 'text',
          text: JSON.stringify({
            error: `Error in tool ${tool.alias}: ${(error as Error).message}`,
          }),
        },
      ],
      isError: true,
    };
  }
}

/**
 * zod 3 treated an object key declared `z.any()` / `z.unknown()` as optional.
 * zod 4 makes it required, so a call that omits `body` (every DELETE, and any
 * POST without a payload) would be rejected by the MCP SDK's input validation
 * and advertised as required in `tools/list`. The generated client declares
 * every Body param as a bare `z.any()`, so restore the optional-key contract
 * here, where all endpoint params are registered.
 */
function keepAnyKeyOptional(schema: z.ZodTypeAny): z.ZodTypeAny {
  const type = (schema as { def?: { type?: string } }).def?.type;
  return type === 'any' || type === 'unknown' ? schema.optional() : schema;
}

export function registerGraphTools(
  server: McpServer,
  graphClient: GraphClient,
  readOnly: boolean = false,
  enabledToolsPattern?: string,
  orgMode: boolean = false,
  authManager?: AuthManager,
  multiAccount: boolean = false,
  accountNames: string[] = [],
  allowedScopesValue?: string
): number {
  let enabledToolsRegex: RegExp | undefined;
  if (enabledToolsPattern) {
    try {
      enabledToolsRegex = new RegExp(enabledToolsPattern, 'i');
      logger.info(`Tool filtering enabled with pattern: ${enabledToolsPattern}`);
    } catch {
      logger.error(`Invalid tool filter regex pattern: ${enabledToolsPattern}. Ignoring filter.`);
    }
  }

  let registeredCount = 0;
  let skippedCount = 0;
  let failedCount = 0;
  const allowedScopes = parseAllowedScopes(allowedScopesValue);
  const disabledByAllowedScopes: DisabledToolScope[] = [];

  for (const tool of api.endpoints) {
    // Enabi allowlist: refuse to register any tool not on the explicit list.
    // Belt-and-suspenders defense against upstream-sync drift.
    if (!isAllowed(tool.alias)) {
      logger.error(
        `Enabi allowlist rejected tool "${tool.alias}" — not registered. ` +
          `If this should be exposed, add it to src/enabi-allowlist.ts and update CAPABILITY_BASELINE.json.`
      );
      skippedCount++;
      continue;
    }

    const endpointConfig = endpointsData.find((e) => e.toolName === tool.alias);
    if (!orgMode && endpointConfig && !endpointConfig.scopes && endpointConfig.workScopes) {
      logger.info(`Skipping work account tool ${tool.alias} - not in org mode`);
      skippedCount++;
      continue;
    }

    const method = tool.method.toUpperCase();
    if (readOnly && method !== 'GET') {
      // Allow POST endpoints that are explicitly marked as readOnly in endpoints.json
      // (e.g. get-schedule, find-meeting-times which are read-only queries via POST).
      // PATCH/DELETE are always blocked in read-only mode.
      if (!(method === 'POST' && endpointConfig?.readOnly)) {
        logger.info(`Skipping write operation ${tool.alias} in read-only mode`);
        skippedCount++;
        continue;
      }
    }

    if (enabledToolsRegex && !enabledToolsRegex.test(tool.alias)) {
      logger.info(`Skipping tool ${tool.alias} - doesn't match filter pattern`);
      skippedCount++;
      continue;
    }

    const requiredScopes = getEndpointRequiredScopes(endpointConfig, orgMode);
    const missingScopes =
      allowedScopes !== undefined && !endpointConfig
        ? ['endpoint scope metadata']
        : getMissingAllowedScopes(requiredScopes, allowedScopes);
    if (missingScopes.length > 0) {
      disabledByAllowedScopes.push({ toolName: tool.alias, missingScopes });
      skippedCount++;
      continue;
    }

    const paramSchema: Record<string, z.ZodTypeAny> = {};
    if (tool.parameters && tool.parameters.length > 0) {
      for (const param of tool.parameters) {
        paramSchema[param.name] = keepAnyKeyOptional(param.schema || z.any());
      }
    }

    // Extract path parameters from the path pattern (e.g., :todoTaskListId from /me/todo/lists/:todoTaskListId/tasks)
    // The generated client omits these from tool.parameters, so we add them manually.
    const pathParamMatches = tool.path.matchAll(/:([a-zA-Z]+)/g);
    for (const match of pathParamMatches) {
      const pathParamName = match[1];
      if (!(pathParamName in paramSchema)) {
        paramSchema[pathParamName] = z.string().describe(`Path parameter: ${pathParamName}`);
      }
    }

    if (tool.method.toUpperCase() === 'GET' && tool.path.includes('/')) {
      paramSchema['fetchAllPages'] = z
        .boolean()
        .describe(
          'Follow @odata.nextLink and merge up to 100 pages into one response. ' +
            'Can return enormous payloads—only when the user explicitly needs a full export. ' +
            'Prefer a small $top first, then paginate or narrow with $filter/$search.'
        )
        .optional();
    }

    if (SIGNATURE_HTML_TOOLS.has(tool.alias)) {
      paramSchema['signature'] = z
        .enum(['auto', 'none'])
        .optional()
        .describe(
          "Whether to append a configured email signature. 'auto' (default) appends one if " +
            "config/signatures/<address>.json has a matching variant; 'none' skips it entirely, " +
            'even if one is configured.'
        );
      paramSchema['font'] = z
        .enum(['auto', 'none'])
        .optional()
        .describe(
          "Whether to wrap an HTML body in Outlook's native compose font (Aptos 12pt by default). " +
            "'auto' (default) wraps your body in a font-family/font-size div so the draft does not " +
            'render in Times New Roman; the signature stays outside it and keeps its own styling. ' +
            "Skipped for plain-text bodies and when your body's outermost element already sets " +
            "font-family. 'none' skips it. Defaults can be changed server-side with " +
            'MS365_MCP_DRAFT_FONT_FAMILY and MS365_MCP_DRAFT_FONT_SIZE.'
        );
    }

    if (UPDATE_EVENT_TOOLS.has(tool.alias)) {
      paramSchema['preserveTeams'] = z
        .enum(['auto', 'none'])
        .optional()
        .describe(
          'Whether to keep an existing Teams meeting attached when you patch the event body. ' +
            "'auto' (default) first reads the event; if it is a Teams meeting and your body does " +
            'not already contain its join link, the existing Teams block is appended to your body ' +
            'unchanged so the meeting and its joinUrl survive (a text body is converted to HTML). ' +
            'If the block cannot be extracted, the update sets isOnlineMeeting: true with ' +
            "onlineMeetingProvider 'teamsForBusiness', which creates a NEW Teams link, and the " +
            "response says so. 'none' sends your body exactly as given: patching the body of a " +
            'Teams event then detaches the meeting. Ignored when body.isOnlineMeeting is false.'
        );
    }

    // Override OData parameter descriptions with spec-gap guidance
    if (paramSchema['filter'] !== undefined || paramSchema['$filter'] !== undefined) {
      const key = paramSchema['$filter'] !== undefined ? '$filter' : 'filter';
      paramSchema[key] = z
        .string()
        .describe(
          'OData filter expression. Add $count=true for advanced filters (flag/flagStatus, contains()). Cannot combine with $search.'
        )
        .optional();
    }
    if (paramSchema['search'] !== undefined || paramSchema['$search'] !== undefined) {
      const key = paramSchema['$search'] !== undefined ? '$search' : 'search';
      paramSchema[key] = z
        .string()
        .describe('KQL search query — wrap value in double quotes. Cannot combine with $filter.')
        .optional();
    }
    if (paramSchema['select'] !== undefined || paramSchema['$select'] !== undefined) {
      const key = paramSchema['$select'] !== undefined ? '$select' : 'select';
      paramSchema[key] = z
        .string()
        .describe('Comma-separated fields to return, e.g. id,subject,from,receivedDateTime')
        .optional();
    }
    if (paramSchema['orderby'] !== undefined || paramSchema['$orderby'] !== undefined) {
      const key = paramSchema['$orderby'] !== undefined ? '$orderby' : 'orderby';
      paramSchema[key] = z
        .string()
        .describe('Sort expression, e.g. receivedDateTime desc')
        .optional();
    }
    if (paramSchema['top'] !== undefined || paramSchema['$top'] !== undefined) {
      const key = paramSchema['$top'] !== undefined ? '$top' : 'top';
      paramSchema[key] = z
        .number()
        .describe(
          'Page size (Graph $top). Start small (e.g. 5–15) so responses fit the model context; ' +
            'raise only if needed. Use $select to return fewer fields per item. ' +
            'For more rows, use @odata.nextLink from the response instead of a very large $top.'
        )
        .optional();
    }
    if (paramSchema['skip'] !== undefined || paramSchema['$skip'] !== undefined) {
      const key = paramSchema['$skip'] !== undefined ? '$skip' : 'skip';
      paramSchema[key] = z
        .number()
        .describe('Items to skip for pagination. Not supported with $search.')
        .optional();
    }
    if (paramSchema['count'] !== undefined || paramSchema['$count'] !== undefined) {
      const countKey = paramSchema['$count'] !== undefined ? '$count' : 'count';
      paramSchema[countKey] = z
        .boolean()
        .describe(
          'Set true to enable advanced query mode (ConsistencyLevel: eventual). Required for complex $filter on flag/flagStatus or contains().'
        )
        .optional();
    }

    // Add account parameter for multi-account mode.
    // Layer 2: Account names are surfaced in the description (not as a strict enum) so the LLM
    // sees available accounts upfront without a round-trip, but accounts added mid-session via
    // --login are still accepted — getTokenForAccount() handles validation at runtime.
    if (multiAccount) {
      const accountHint =
        accountNames.length > 0 ? `Known accounts: ${accountNames.join(', ')}. ` : '';
      paramSchema['account'] = z
        .string()
        .describe(
          `${accountHint}Microsoft account email to use for this request. ` +
            `Required when multiple accounts are configured. ` +
            `Use the list-accounts tool to discover all currently available accounts.`
        )
        .optional();
    }

    // Add includeHeaders parameter for all tools to capture ETags and other headers
    paramSchema['includeHeaders'] = z
      .boolean()
      .describe('Include response headers (including ETag) in the response metadata')
      .optional();

    // Add excludeResponse parameter to only return success/failure indication
    paramSchema['excludeResponse'] = z
      .boolean()
      .describe('Exclude the full response body and only return success or failure indication')
      .optional();

    // Add timezone parameter for calendar endpoints that support it
    if (endpointConfig?.supportsTimezone) {
      paramSchema['timezone'] = z
        .string()
        .describe(
          'IANA timezone name (e.g., "America/New_York", "Europe/London", "Asia/Tokyo") for calendar event times. If not specified, times are returned in UTC.'
        )
        .optional();
    }

    // Add expandExtendedProperties parameter for calendar endpoints that support it
    if (endpointConfig?.supportsExpandExtendedProperties) {
      paramSchema['expandExtendedProperties'] = z
        .boolean()
        .describe(
          'When true, expands singleValueExtendedProperties on each event. Use this to retrieve custom extended properties (e.g., sync metadata) stored on calendar events.'
        )
        .optional();
    }

    // Build the tool description, optionally appending LLM tips
    let toolDescription =
      tool.description || `Execute ${tool.method.toUpperCase()} request to ${tool.path}`;
    if (endpointConfig?.llmTip) {
      toolDescription += `\n\n💡 TIP: ${endpointConfig.llmTip}`;
    }

    try {
      server.tool(
        tool.alias,
        toolDescription,
        paramSchema,
        {
          title: tool.alias,
          readOnlyHint: tool.method.toUpperCase() === 'GET',
          destructiveHint: ['POST', 'PATCH', 'DELETE'].includes(tool.method.toUpperCase()),
          openWorldHint: true, // All tools call Microsoft Graph API
        },
        async (params) => executeGraphTool(tool, endpointConfig, graphClient, params, authManager)
      );
      registeredCount++;
    } catch (error) {
      logger.error(`Failed to register tool ${tool.alias}: ${(error as Error).message}`);
      failedCount++;
    }
  }

  if (multiAccount) {
    logger.info('Multi-account mode: "account" parameter injected into all tool schemas');
  }

  if (disabledByAllowedScopes.length > 0) {
    logger.info(
      `Allowed scopes disabled ${disabledByAllowedScopes.length} Graph tools: ${formatDisabledToolsForLog(disabledByAllowedScopes)}`
    );
  }

  const utilityCtx: UtilityToolContext = {
    graphClient,
    authManager,
    multiAccount,
    accountNames,
  };
  for (const utility of UTILITY_TOOLS) {
    // Enabi: utility tools (download-bytes) are out of scope.
    // They register only if added to the allowlist.
    if (!isAllowed(utility.name)) continue;
    if (readOnly && !utility.readOnlyHint) continue;
    if (enabledToolsRegex && !enabledToolsRegex.test(utility.name)) continue;
    try {
      registerUtilityToolWithMcp(server, utility, utilityCtx);
      registeredCount++;
    } catch (error) {
      logger.error(`Failed to register tool ${utility.name}: ${(error as Error).message}`);
      failedCount++;
    }
  }

  // Layer 3 (list-accounts tool) is registered by registerAuthTools in auth-tools.ts.
  // It is the canonical owner of account discovery — no duplicate registration here.

  logger.info(
    `Tool registration complete: ${registeredCount} registered, ${skippedCount} skipped, ${failedCount} failed`
  );
  return registeredCount;
}

export function buildToolsRegistry(
  readOnly: boolean,
  orgMode: boolean,
  enabledToolsRegex?: RegExp,
  allowedScopesValue?: string,
  disabledByAllowedScopes: Array<{ toolName: string; missingScopes: string[] }> = []
): Map<string, { tool: (typeof api.endpoints)[0]; config: EndpointConfig | undefined }> {
  const toolsMap = new Map<
    string,
    { tool: (typeof api.endpoints)[0]; config: EndpointConfig | undefined }
  >();
  const allowedScopes = parseAllowedScopes(allowedScopesValue);

  for (const tool of api.endpoints) {
    // Enabi allowlist: same gate as registerGraphTools.
    if (!isAllowed(tool.alias)) {
      continue;
    }

    const endpointConfig = endpointsData.find((e) => e.toolName === tool.alias);

    if (!orgMode && endpointConfig && !endpointConfig.scopes && endpointConfig.workScopes) {
      continue;
    }

    const method = tool.method.toUpperCase();
    if (readOnly && method !== 'GET') {
      if (!(method === 'POST' && endpointConfig?.readOnly)) {
        continue;
      }
    }

    if (enabledToolsRegex && !enabledToolsRegex.test(tool.alias)) {
      continue;
    }

    const missingScopes =
      allowedScopes !== undefined && !endpointConfig
        ? ['endpoint scope metadata']
        : getMissingAllowedScopes(
            getEndpointRequiredScopes(endpointConfig, orgMode),
            allowedScopes
          );
    if (missingScopes.length > 0) {
      disabledByAllowedScopes.push({ toolName: tool.alias, missingScopes });
      continue;
    }

    toolsMap.set(tool.alias, { tool, config: endpointConfig });
  }

  return toolsMap;
}

/**
 * Builds a BM25 index over the tool registry. Name tokens are weighted 3x and llmTip
 * tokens 2x via repetition, so a tool whose name matches the query outranks one that
 * merely mentions the query term in its Microsoft-supplied description.
 */
export function buildDiscoverySearchIndex(
  toolsRegistry: ReturnType<typeof buildToolsRegistry>,
  utilityTools: readonly UtilityTool[] = []
): DiscoverySearchIndex {
  // Cap contribution from the `description` and `llmTip` fields so a verbose llmTip
  // (e.g. the KQL search-syntax guide on list-mail-messages, ~300 tokens) doesn't
  // inflate a tool's doc length and crush BM25's length normalization. Names and
  // paths are short and reliable, so they stay uncapped and are repeated to carry
  // the bulk of the ranking signal. Tip excerpt (12 tokens) is enough to capture
  // the first "what this tool does" phrase without swamping the doc.
  const TIP_EXCERPT_TOKENS = 12;
  const DESC_CAP_TOKENS = 40;
  const docs: Array<{ id: string; tokens: string[] }> = [];
  const nameTokens = new Map<string, Set<string>>();
  for (const [name, { tool, config }] of toolsRegistry) {
    const nt = tokenize(name);
    nameTokens.set(name, new Set(nt));
    const pathTokens = tokenize(tool.path);
    const descTokens = tokenize(tool.description).slice(0, DESC_CAP_TOKENS);
    const tipTokens = tokenize(config?.llmTip).slice(0, TIP_EXCERPT_TOKENS);
    const tokens = [
      ...nt,
      ...nt,
      ...nt,
      ...nt,
      ...nt,
      ...pathTokens,
      ...pathTokens,
      ...tipTokens,
      ...descTokens,
    ];
    docs.push({ id: name, tokens });
  }
  for (const utility of utilityTools) {
    const nt = tokenize(utility.name);
    nameTokens.set(utility.name, new Set(nt));
    const pathTokens = tokenize(utility.path);
    const descTokens = tokenize(utility.description).slice(0, DESC_CAP_TOKENS);
    const tokens = [...nt, ...nt, ...nt, ...nt, ...nt, ...pathTokens, ...pathTokens, ...descTokens];
    docs.push({ id: utility.name, tokens });
  }
  return { bm25: buildBM25Index(docs), nameTokens };
}

/**
 * BM25 + a "name precision" bonus: reward tools whose names contain a high fraction
 * of the query tokens (and consist mostly of query-matching tokens). This counteracts
 * cases where a tool with a longer or more off-topic description outranks a tool
 * whose name directly matches — a common problem because many endpoint descriptions
 * are the wrong Graph prose pasted in.
 */
export function scoreDiscoveryQuery(
  query: string,
  index: DiscoverySearchIndex
): Array<{ id: string; score: number }> {
  const queryTokenSet = new Set(tokenize(query));
  if (queryTokenSet.size === 0) return [];
  const ranked = scoreQuery(query, index.bm25);
  const NAME_BONUS_WEIGHT = 2;
  for (const r of ranked) {
    const nt = index.nameTokens.get(r.id);
    if (!nt || nt.size === 0) continue;
    let matchedIdf = 0;
    let matchedCount = 0;
    for (const qt of queryTokenSet) {
      if (nt.has(qt)) {
        matchedCount++;
        matchedIdf += index.bm25.idf.get(qt) ?? 0;
      }
    }
    if (matchedCount === 0) continue;
    const precision = matchedCount / nt.size;
    r.score += precision * matchedIdf * NAME_BONUS_WEIGHT;
  }
  ranked.sort((a, b) => b.score - a.score);
  return ranked;
}

export function registerDiscoveryTools(
  server: McpServer,
  graphClient: GraphClient,
  readOnly: boolean = false,
  orgMode: boolean = false,
  authManager?: AuthManager,
  multiAccount: boolean = false,
  accountNames: string[] = [],
  enabledTools?: string,
  allowedScopesValue?: string
): void {
  let enabledToolsRegex: RegExp | undefined;
  if (enabledTools) {
    try {
      enabledToolsRegex = new RegExp(enabledTools, 'i');
      logger.info(`Discovery mode: filtering tools with pattern ${enabledTools}`);
    } catch (error) {
      logger.error(
        `Invalid --enabled-tools regex ${JSON.stringify(enabledTools)} — ignoring filter: ${(error as Error).message}`
      );
    }
  }

  const disabledByAllowedScopes: Array<{ toolName: string; missingScopes: string[] }> = [];
  const toolsRegistry = buildToolsRegistry(
    readOnly,
    orgMode,
    enabledToolsRegex,
    allowedScopesValue,
    disabledByAllowedScopes
  );
  if (disabledByAllowedScopes.length > 0) {
    logger.info(
      `Discovery mode: allowed scopes disabled ${disabledByAllowedScopes.length} Graph tools: ${formatDisabledToolsForLog(disabledByAllowedScopes)}`
    );
  }
  const utilityTools = UTILITY_TOOLS.filter((u) => {
    if (!isAllowed(u.name)) return false;
    if (readOnly && !u.readOnlyHint) return false;
    if (enabledToolsRegex && !enabledToolsRegex.test(u.name)) return false;
    return true;
  });
  const searchIndex = buildDiscoverySearchIndex(toolsRegistry, utilityTools);
  const totalCount = toolsRegistry.size + utilityTools.length;
  logger.info(
    `Discovery mode: ${totalCount} tools (${toolsRegistry.size} Graph + ${utilityTools.length} utility)`
  );

  const utilityCtx: UtilityToolContext = {
    graphClient,
    authManager,
    multiAccount,
    accountNames,
  };
  const utilityByName = new Map(utilityTools.map((u) => [u.name, u]));

  const categoryNames = Object.keys(TOOL_CATEGORIES).join(', ');

  const toResultEntry = (name: string) => {
    const entry = toolsRegistry.get(name);
    if (entry) {
      const { tool, config } = entry;
      return {
        name,
        method: tool.method.toUpperCase(),
        path: tool.path,
        description: tool.description || `${tool.method.toUpperCase()} ${tool.path}`,
        ...(config?.llmTip ? { llmTip: config.llmTip } : {}),
      };
    }
    const utility = utilityByName.get(name);
    if (utility) {
      return {
        name: utility.name,
        method: utility.method,
        path: utility.path,
        description: utility.description,
      };
    }
    return null;
  };

  server.tool(
    'search-tools',
    `Search through ${totalCount} tools (${toolsRegistry.size} Microsoft Graph API operations + ${utilityTools.length} server utilities like download-bytes). Ranks results by BM25 over tool name, llmTip, description, and path. After picking a tool, call get-tool-schema for parameters, then execute-tool.`,
    {
      query: z
        .string()
        .describe(
          'Natural-language query. Tokenized and BM25-ranked. E.g. "send email", "download photo", "list unread messages".'
        )
        .optional(),
      category: z.string().describe(`Optional pre-filter by category: ${categoryNames}`).optional(),
      limit: z.number().describe('Maximum results (default: 10, max: 50)').optional(),
    },
    {
      title: 'search-tools',
      readOnlyHint: true,
      openWorldHint: true,
    },
    async ({ query, category, limit = 10 }) => {
      const maxLimit = Math.min(Math.max(limit, 1), 50);
      const categoryDef = category ? TOOL_CATEGORIES[category] : undefined;
      const categoryFilter = (name: string) => !categoryDef || categoryDef.pattern.test(name);

      let orderedNames: string[];
      if (query && query.trim().length > 0) {
        const ranked = scoreDiscoveryQuery(query, searchIndex);
        orderedNames = ranked.map((r) => r.id).filter(categoryFilter);
      } else {
        orderedNames = [...toolsRegistry.keys(), ...utilityTools.map((u) => u.name)].filter(
          categoryFilter
        );
      }

      const tools = orderedNames.slice(0, maxLimit).map(toResultEntry).filter(Boolean);

      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify(
              {
                found: tools.length,
                total: totalCount,
                tools,
                tip: 'Call get-tool-schema(tool_name) to see parameters before invoking execute-tool.',
              },
              null,
              2
            ),
          },
        ],
      };
    }
  );

  server.tool(
    'get-tool-schema',
    'Returns the full parameter schema (name, placement, required, JSON Schema) for a tool discovered via search-tools. Call this before execute-tool so you know what parameters to pass and what enum values are valid.',
    {
      tool_name: z.string().describe('Exact tool name from search-tools (e.g. "send-mail")'),
    },
    {
      title: 'get-tool-schema',
      readOnlyHint: true,
      openWorldHint: false,
    },
    async ({ tool_name }) => {
      const entry = toolsRegistry.get(tool_name);
      if (entry) {
        const schema = describeToolSchema(entry.tool, entry.config?.llmTip);
        return {
          content: [{ type: 'text', text: JSON.stringify(schema, null, 2) }],
        };
      }
      const utility = utilityByName.get(tool_name);
      if (utility) {
        const schema = describeUtilityToolSchema(utility, utilityCtx);
        return {
          content: [{ type: 'text', text: JSON.stringify(schema, null, 2) }],
        };
      }
      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify({
              error: `Tool not found: ${tool_name}`,
              tip: 'Use search-tools to find available tools.',
            }),
          },
        ],
        isError: true,
      };
    }
  );

  server.tool(
    'execute-tool',
    'Execute a Microsoft Graph API tool by name. Workflow: search-tools → get-tool-schema → execute-tool. Call get-tool-schema first for any tool you have not seen before — passing the wrong shape to parameters will fail validation or return a Graph 400. For list endpoints, prefer modest $top plus $select.',
    {
      tool_name: z.string().describe('Name of the tool to execute (e.g., "list-mail-messages")'),
      parameters: z
        .record(z.string(), z.any())
        .describe(
          'Parameters shaped per get-tool-schema. Path/query/header params go at the top level; request bodies go under "body".'
        )
        .optional(),
    },
    {
      title: 'execute-tool',
      readOnlyHint: false,
      destructiveHint: true,
      openWorldHint: true,
    },
    async ({ tool_name, parameters = {} }) => {
      const toolData = toolsRegistry.get(tool_name);
      if (toolData) {
        return executeGraphTool(
          toolData.tool,
          toolData.config,
          graphClient,
          parameters,
          authManager
        );
      }
      const utility = utilityByName.get(tool_name);
      if (utility) {
        return utility.execute(parameters, utilityCtx);
      }
      return {
        content: [
          {
            type: 'text',
            text: JSON.stringify({
              error: `Tool not found: ${tool_name}`,
              tip: 'Use search-tools to find available tools.',
            }),
          },
        ],
        isError: true,
      };
    }
  );

  // Layer 3 (list-accounts) is registered by registerAuthTools — no duplicate here.
}
