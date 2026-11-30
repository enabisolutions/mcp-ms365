# Enabi local patches

This file lists every change Enabi has made on top of `softeria/ms-365-mcp-server`. When reviewing an upstream-sync PR, expect these diffs to **persist** — they should never be reverted by a merge.

## Files Enabi added

| File                                  | Purpose                                                                                                                                              |
| ------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------- |
| `src/enabi-allowlist.ts`              | Hardcoded allowlist of registered tools. Anything not on the list fails to register.                                                                 |
| `bin/enabi-build-client.mjs`          | Builds `src/generated/client.ts` from our trimmed `endpoints.json`. Replaces upstream's `npm run generate`.                                          |
| `bin/enabi-audit-capabilities.mjs`    | CI script comparing registered tools and scopes against `docs/CAPABILITY_BASELINE.json`.                                                             |
| `docs/CAPABILITY_BASELINE.json`       | The frozen list of tools and scopes. CI fails if anything diverges.                                                                                  |
| `docs/INVESTIGATION.md`               | Phase 1 audit report.                                                                                                                                |
| `docs/SCOPES.md`                      | Scope justifications.                                                                                                                                |
| `docs/ENABI_PATCHES.md`               | This file.                                                                                                                                           |
| `docs/UPSTREAM_SYNC.md`               | Runbook for the weekly upstream-sync PR review.                                                                                                      |
| `docs/INSTALL.md`                     | Install guide for Enabi employees.                                                                                                                   |
| `docs/AZURE_APP_SETUP.md`             | One-time Azure AD app registration procedure for the Enabi tenant.                                                                                   |
| `docs/MIGRATION.md`                   | Runbook for moving employees off the upstream Softeria install onto the Enabi fork.                                                                  |
| `scripts/install.sh`                  | One-line `curl \| bash` installer that clones the Enabi fork, builds, writes `.env` with the Enabi Azure app IDs, and registers with Claude Desktop. |
| `.github/workflows/ci.yml`            | Lint, audit, secret-scan, dependency-scan on every PR. (Phase 3)                                                                                     |
| `.github/workflows/upstream-sync.yml` | Weekly automated PR fetching `upstream/main`. (Phase 4)                                                                                              |
| `renovate.json`                       | Pinned-dependency updates with no auto-merge. (Phase 3)                                                                                              |

## Files Enabi modified

| File                  | What changed                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          | Conflict risk on upstream sync                                                                                                                                                                                                   |
| --------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `src/endpoints.json`  | Trimmed from 270 → 75 endpoints. `Mail.Read.Shared` moved from `workScopes` to `scopes` for the 3 shared-mailbox endpoints. `llmTip` rewritten for the whole reply/forward family and for the four new-message tools (see "Mail composition invariants" below). `llmTip` of the two update-event tools warns that a body PATCH detaches a Teams meeting (see "Calendar invariants" below).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            | **HIGH**: every upstream `npm run generate` run regenerates this file. The upstream-sync PR will likely show a huge diff. **Always discard upstream changes to this file** unless you're deliberately adding tools.              |
| `src/graph-tools.ts`  | Imports `ALLOWED_TOOLS`, refuses to register non-allowlisted tools (in both `registerGraphTools` and `buildToolsRegistry`). Removed `parse-teams-url` registration. Added `applyCreateEventDefaults` to inject Teams meeting defaults on `create-calendar-event` / `create-specific-calendar-event` (opt out via body `isOnlineMeeting: false` or env `MS365_MCP_DISABLE_TEAMS_DEFAULT=true`). Added `normalizeCommentHtml` and `replySubjectWarning` (see "Mail composition invariants" below). Added `applySignature`, `resolveSignatureAddress`, `loadSignatureConfig` and `insertSignatureBlock` (see "Mail composition invariants" below). Added `applyDraftFont` and `wrapHtmlInDraftFont` for the native compose font (opt out via `font: 'none'` or env `MS365_MCP_DISABLE_DRAFT_FONT=true`; see "Mail composition invariants" below). Added `preserveTeamsOnEventUpdate`, `verifyTeamsAfterEventUpdate`, `extractTeamsBlock` and `bodyContainsTeamsLink` so a body PATCH on a Teams event keeps the meeting attached (opt out via `preserveTeams: 'none'`; see "Calendar invariants" below). | Medium: upstream churn here will conflict with our allowlist enforcement. Re-apply the allowlist gate, the Teams-default and Teams-preservation helpers, and the mail-composition and signature-injection helpers after merging. |
| `src/auth.ts`         | `buildScopesFromEndpoints` skips non-allowlisted tools, so scopes never include rejected endpoints' permissions.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                      | Medium                                                                                                                                                                                                                           |
| `src/cloud-config.ts` | `getDefaultClientId()` throws instead of returning Softeria's default. Forces `MS365_MCP_CLIENT_ID` to be set.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        | Low                                                                                                                                                                                                                              |
| `package.json`        | Renamed to `@enabi/m365-mcp-server`, replaced `generate` script with `build:client`, added `audit:capabilities` script.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               | Low                                                                                                                                                                                                                              |
| `.gitignore`          | Removed `src/generated/client.ts` exclusion (we commit it now).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                       | Low                                                                                                                                                                                                                              |

## Files Enabi removed

| File         | Why                                                          |
| ------------ | ------------------------------------------------------------ |
| `glama.json` | Glama MCP-registry metadata, not relevant to a private fork. |

## Files Enabi neutralized but kept

| File                            | Status                                                                                                                                        |
| ------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------- |
| `bin/generate-graph-client.mjs` | **Never run.** Would re-download the full Graph OpenAPI spec and regenerate all 270 endpoints. Kept on disk only to minimize merge conflicts. |
| `bin/modules/*.mjs`             | Same — supporting modules for the disabled generator.                                                                                         |
| `src/lib/teams-url-parser.ts`   | Still on disk but no longer imported anywhere. Safe to delete in a future cleanup.                                                            |

## Mail composition invariants

Two silent-corruption bugs that bit us repeatedly in real customer threads. Both
are enforced in `src/graph-tools.ts` rather than only documented in `llmTip`,
because in both cases the Graph API returns a healthy-looking response and the
damage is only visible in the recipient's mailbox.

### 1. `comment` lands inside an HTML document

`createReply`, `createReplyAll`, `createForward` and their send-immediately and
shared-mailbox siblings accept either `comment` or `Message.body`, never both.
`Message.body` replaces the whole draft and discards the quoted history, so
`comment` is the correct field for a normal reply. Graph then inserts `comment`
verbatim into an HTML document, directly after `<body>` and before the `<hr>`
that precedes the quoted thread.

Consequence: plain-text newlines are whitespace. A multi-paragraph reply
collapses into a single paragraph, with no error and no sign of trouble in the
API response. HTML passed in `comment` is not escaped, so `<p>`, `<br />` and
`<a href>` all render.

`normalizeCommentHtml` converts a `comment` that contains newlines and no HTML
tags into `<p>` paragraphs, with single newlines becoming `<br />` and
HTML-significant characters escaped. A `comment` that already contains markup is
left untouched. Opt out with `MS365_MCP_DISABLE_COMMENT_HTML=true`.

Quick way to tell a correctly rendered draft from a collapsed one without
pulling the whole body: a good draft's `bodyPreview` contains real `\r\n\r\n`
breaks.

### 2. A reply composed as a new message loses the thread

`send-mail`, `create-draft-email`, `send-shared-mailbox-mail` and
`create-shared-mailbox-draft` compose a NEW message. It carries no `In-Reply-To`
or `References` headers, so it starts its own conversation even when the subject
says `RE:`. The recipient sees an orphan mail beside the thread it belongs to.

`replySubjectWarning` flags a subject matching `^(re|sv|aw|antw|vs):`. On the two
send tools the call is refused before it reaches Graph, because a send is
irreversible. On the two draft tools the call proceeds and a warning is appended
to the tool response, because a draft can be deleted. Opt out with
`MS365_MCP_DISABLE_REPLY_SUBJECT_GUARD=true`.

### 3. Graph never adds a signature

Only the Outlook client injects a signature, and only into mail it composes
itself — never into a draft or sent message that originated via Graph
(verified empirically 2026-09-07: a Graph-created draft, opened and then
sent, carried no signature at either point).

`applySignature` fills that gap: it reads `config/signatures/<address>.json`
(see that file's own README) and appends the `new` or `reply` variant —
whichever matches the tool being called — wrapped in a
`<!--ms365-signature--> ... <!--/ms365-signature-->` marker so a retried
call never stacks a second copy. Runs after
`normalizeCommentHtml`, since a signature is HTML and must not be
paragraph-wrapped as if it were more of the caller's text.

The address is resolved from the shared mailbox's own `userId`, else
`params.account`, else `MS365_MCP_EXPECTED_USERNAME`, else the mailbox the
server is authenticated as (`AuthManager.getCurrentAccount()`, or the upn on
the request token in OAuth mode). Without that last fallback a plain
single-account stdio call resolved to no address at all and skipped the
signature silently, advisory included (2026-09-13).

No file for the resolved address produces an advisory content item
pointing at the internal signature generator
(`https://email-signature.internal.enabi.io/`) rather than an error — this
is opt-in by nature, not a requirement to run the server. The advisory is
its own content item, so it survives `excludeResponse: true`; every skipped
signature is also logged at warn level, because a silently unsigned draft
looks identical to a successful one. Opt out per call
with `signature: 'none'`, or globally with
`MS365_MCP_DISABLE_SIGNATURES=true`. Relocate the config directory with
`MS365_MCP_SIGNATURES_DIR`; it defaults to `config/signatures` resolved from
the server's own module path, never from `process.cwd()`, which a stdio
server inherits from its client.

### 4. A Graph draft has no font, so it renders in Times New Roman

Outlook's own compose window stamps every message with its native font
(Aptos 12pt). A draft created through Graph carries none, so raw HTML falls
back to the browser default (Times New Roman) and looks wrong next to a
signature that has its own styling.

`applyDraftFont` wraps the caller's HTML body in
`<!--ms365-font--><div style="font-family: Aptos, 'Aptos Display', Calibri, Helvetica, Arial, sans-serif; font-size: 12pt;"> ... </div><!--/ms365-font-->`.
It runs on every tool that goes through `applySignature`, after it, and is
independent of it: the wrapper is applied whether or not a signature is
configured, and `signature: 'none'` does not affect it.

- **Signature stays outside.** `wrapHtmlInDraftFont` stops at the
  `<!--ms365-signature-->` marker, so the signature keeps its own styling and is
  never inside the wrapper.
- **Idempotent.** A body that already contains `<!--ms365-font-->` is returned
  unchanged, so a retry or a second pass never double-wraps.
- **Caller's font wins.** If the first element of the body sets `font-family` in
  its `style`, the body is left alone. Only the first element is checked; a nested
  element setting a font does not count.
- **HTML only.** Plain-text bodies are untouched. The one exception: a text body
  that `applySignature` upgraded to HTML (because a signature had to be appended)
  is HTML by then and gets wrapped like any other.
- **Reply and forward.** On the reply and forward tools the `comment` is the
  caller's text only; Graph adds the quoted original below it afterwards, so the
  original is never wrapped. If a body (or comment) already carries quoted
  history, it is split at the Outlook markers (`id="appendonsend"`,
  `id="divRplyFwdMsg"`, or an `<hr ... tabindex="-1">`) and only the part above
  is wrapped.

Opt out per call with `font: 'none'` (an enum shaped like `signature`, so
`'auto'` is the default), or globally with `MS365_MCP_DISABLE_DRAFT_FONT=true`.
Change the default font with `MS365_MCP_DRAFT_FONT_FAMILY` (default
`Aptos, 'Aptos Display', Calibri, Helvetica, Arial, sans-serif`) and
`MS365_MCP_DRAFT_FONT_SIZE` (default `12pt`). Both overrides are validated
because they are written into a `style` attribute: a family may contain only
letters, digits, spaces and `, ' - _ .`, and a size must be a number followed by
`pt`, `px`, `em`, `rem` or `%`. An invalid value is ignored with a warning and the
default is used. The consumer-side rule lives in
`agent-gtm-petter/docs/integrations/m365-outlook-drafts.md`.

## Calendar invariants

### 1. Patching an event's `body` detaches its Teams meeting

Verified live 2026-11-29: `PATCH /me/events/{id}` with a new `body` on an event
that is a Teams meeting leaves `isOnlineMeeting: false` and `onlineMeeting: null`.
Attendees receive an update with no working Teams meeting. It happens even when
the new body repeats the old Teams text (`Join:` URL, Meeting ID, Passcode),
because Exchange tracks the meeting through its own markup in the body, and that
markup includes the `System reference` anchor whose href is the
`https://teams.microsoft.com/l/meetup-join/...` URL (the same URL as
`onlineMeeting.joinUrl`). The Graph response is healthy either way, so the damage
is only visible in the attendees' calendars.

Two patterns were verified to work:

1. **Keeps the existing link.** Copy the event's existing Teams block verbatim
   into the new HTML body, including the `System reference` anchor. Exchange keeps
   the meeting attached with the same `joinUrl`.
2. **New link.** Send the body without any Teams text and set
   `isOnlineMeeting: true` and `onlineMeetingProvider: "teamsForBusiness"` in the
   same PATCH. Exchange creates a fresh Teams meeting and appends a new join block.
   The link changes for everyone.

`preserveTeamsOnEventUpdate` enforces pattern 1 on `update-calendar-event` and
`update-specific-calendar-event`, with pattern 2 as the fallback. It runs when the
PATCH body contains `body`, the caller did not set `isOnlineMeeting: false` (they
want Teams dropped), and `preserveTeams` is not `'none'`:

- **Pre-read.** One GET of the event with
  `$select=isOnlineMeeting,onlineMeeting,onlineMeetingProvider,body` and
  `Prefer: outlook.body-content-type="html"`. The event counts as a Teams meeting
  when `isOnlineMeeting` is true and `onlineMeeting.joinUrl` is set, and either the
  provider is `teamsForBusiness` or the URL is on `teams.microsoft.com` or
  `teams.live.com`. A non-Teams event is sent exactly as the caller wrote it.
- **Link already present.** If the caller's body already contains the existing
  `joinUrl` or its `/l/meetup-join/` path (case-insensitive, `&amp;`-aware), the
  body is left alone.
- **Append the block.** `extractTeamsBlock` cuts the block out of the old HTML
  verbatim and it is appended to the caller's body (before `</body>` when the
  caller sent a full document). The block runs from the line of underscores before
  the first occurrence of the join link to the line of underscores after the last
  one, widened to the element that draws each line. The cut is refused, not
  guessed, if either separator is missing or the cut is not well-formed HTML.
- **Text bodies.** A body with `contentType: 'text'`, or no `contentType` (the Graph
  default is text), is converted to escaped HTML paragraphs first so the block can
  be appended. `contentType` becomes `html`.
- **Fallback.** If extraction fails, the same PATCH carries `isOnlineMeeting: true`
  and `onlineMeetingProvider: 'teamsForBusiness'` (a caller-supplied provider is
  kept), and the response carries a `Teams link changed` warning.
- **Read-back.** After a successful PATCH the tool reads `isOnlineMeeting,onlineMeeting`
  and adds a `{"teamsMeeting": {"attached", "joinUrlUnchanged", "action"}}` item to
  the response. A detached meeting produces a `TEAMS MEETING DETACHED` warning, a
  changed `joinUrl` produces its own warning, and a failed read-back says the state
  could not be verified.
- **One PATCH.** Every body or subject PATCH on an event with attendees mails them
  an update, so the tool sends exactly one PATCH. The pre-read and the read-back
  are GETs.
- **Never blocks the update.** If the pre-read fails, the PATCH goes out as the
  caller wrote it and the response warns that Teams preservation was skipped.

Opt out per call with `preserveTeams: 'none'` (an enum shaped like `signature` and
`font`, so `'auto'` is the default). It is a control parameter and is never sent to
Graph. With `'none'` there is no pre-read and no read-back. The tool description
and the MCP `initialize` instructions both carry a warning that patching the body of
a Teams event otherwise detaches the meeting, next to the creation default from
`applyCreateEventDefaults`. The consumer-side rule lives in
`agent-gtm-petter/docs/integrations/m365-outlook-drafts.md`.

The Teams block shape that `extractTeamsBlock` expects (underscore separator
lines around the join text) is built from the verified behavior above and from
constructed fixtures in `src/__tests__/calendar-teams-preserve.test.ts`. It has not
been run against a real mailbox, so the first live body PATCH after a change here
should be checked by reading the event back.

## Dependency majors Enabi carries ahead of upstream

Two security advisories (GHSA-mrhx-c7xc-m3w5 for zod, GHSA-xcx6-jx8p-x3h5 for
msal-node) have no fix inside the major lines upstream still uses, so the fork
runs newer majors. After an upstream sync, re-check the following; a merge that
restores the old form silently breaks something.

- **zod 4** (`zod ^4.6.7`; zod 3.25.76 is the last 3.x and is affected).
  - `src/lib/tool-schema.ts` reads `def.type` and calls `z.toJSONSchema`. The
    zod 3 form (`_def.typeName`, `zodToJsonSchema`) must not come back, and
    `zod-to-json-schema` is no longer a direct dependency (the MCP SDK still
    pulls it in for itself).
  - `src/graph-tools.ts` `keepAnyKeyOptional`: the generated client declares
    every Body param as a bare `z.any()`. zod 3 treated that key as optional;
    zod 4 requires it, so any call without `body` (every DELETE) was rejected
    by the SDK's input validation and `body` was advertised as required in
    `tools/list`. The wrapper restores the old contract. Covered by
    `test/tool-schema.test.ts`.
  - `execute-tool` declares `parameters` as `z.record(z.string(), z.any())`;
    zod 4 no longer accepts the single-argument form.
- **@azure/msal-node 7** (`^7.2.3`) and **@azure/identity** (`^4.14.1`, optional,
  Key Vault only). msal-node 7 needs Node 20 or newer, so `engines.node` is
  `>=20`. Enabi code uses none of the options removed in 6.x and 7.x
  (`loopbackClient`, `ILoopbackClient`, `responseMode`).

## Invariants the upstream-sync review must verify

1. `src/endpoints.json` contains **exactly** the 75 toolNames listed in `docs/CAPABILITY_BASELINE.json` under `tools` (minus the 6 auth tools).
2. `src/enabi-allowlist.ts` is unchanged unless the PR explicitly adds or removes tools with justification.
3. `npm run audit:capabilities` exits 0.
4. No new `dependencies` in `package.json` outside the allowlist documented in `docs/UPSTREAM_SYNC.md`.
5. No new `fetch(...)` or `http.request(...)` calls to non-Microsoft hosts.
6. No new external script imports (`<script src="https://...">`) in any HTML template.
