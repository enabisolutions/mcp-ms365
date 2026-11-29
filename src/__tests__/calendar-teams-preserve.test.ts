import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { z } from 'zod';
import { encode as toonEncode } from '@toon-format/toon';

/**
 * Patching the `body` of an event that is a Teams meeting detaches the meeting
 * (verified live 2026-11-29): Exchange tracks the meeting through its own markup
 * in the body, so a body without the `System reference` anchor drops it.
 *
 * The Teams block below is a CONSTRUCTED fixture that follows the shape Outlook
 * writes (an underscore separator line, the join text, a `System reference`
 * anchor pointing at the meetup-join URL, a closing separator line). It was not
 * captured from a live mailbox.
 */

vi.mock('../logger.js', () => ({
  default: { info: vi.fn(), warn: vi.fn(), error: vi.fn(), debug: vi.fn() },
}));

const mockEndpoints: any[] = [];
vi.mock('../generated/client.js', () => ({
  api: {
    get endpoints() {
      return mockEndpoints;
    },
  },
}));

let mockEndpointsJson: any[] = [];
vi.mock('fs', async (importOriginal) => {
  const actual = await importOriginal<typeof import('fs')>();
  return {
    ...actual,
    readFileSync: (filePath: string, encoding?: string) => {
      if (typeof filePath === 'string' && filePath.includes('endpoints.json')) {
        return JSON.stringify(mockEndpointsJson);
      }
      return actual.readFileSync(filePath, encoding as any);
    },
  };
});

vi.mock('../tool-categories.js', () => ({ TOOL_CATEGORIES: {} }));

// ---------- fixtures ----------

const JOIN_URL =
  'https://teams.microsoft.com/l/meetup-join/19%3ameeting_ZDQ4NTk2%40thread.v2/0?context=%7b%22Tid%22%3a%22tid-1%22%2c%22Oid%22%3a%22oid-1%22%7d';

const SEPARATOR_LINE =
  '<div style="width:100%; height:20px"><span style="white-space:nowrap; color:#5F5F5F; opacity:.36">________________________________________________________________________________</span></div>';

const TEAMS_BLOCK = [
  SEPARATOR_LINE,
  '<div class="me-email-text" style="margin-bottom:6px"><span style="font-size:24px">Microsoft Teams meeting</span></div>',
  `<div class="me-email-text">Join: <a href="${JOIN_URL}">${JOIN_URL}</a></div>`,
  '<div class="me-email-text">Meeting ID: 312 449 190 331 2</div>',
  '<div class="me-email-text">Passcode: Qx7Hd2</div>',
  `<div class="me-email-text"><a href="https://aka.ms/JoinTeamsMeeting?omkt=en-US">Need help?</a> | <a href="${JOIN_URL}">System reference</a></div>`,
  SEPARATOR_LINE,
].join('\n');

const OLD_HTML = `<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head><body><div>Agenda v1</div><div><br></div>${TEAMS_BLOCK}</body></html>`;

const TEAMS_EVENT = {
  isOnlineMeeting: true,
  onlineMeetingProvider: 'teamsForBusiness',
  onlineMeeting: { joinUrl: JOIN_URL },
  body: { contentType: 'html', content: OLD_HTML },
};

// ---------- harness ----------

function ok(data: unknown, format: 'json' | 'toon' = 'json') {
  return {
    content: [{ type: 'text', text: format === 'toon' ? toonEncode(data) : JSON.stringify(data) }],
  };
}

interface Call {
  path: string;
  options: any;
}

/**
 * Routes by HTTP method: the first GET is the pre-PATCH read of the existing
 * event, a second GET is the read-back after the PATCH.
 */
function createGraph(opts: { existing?: unknown; readback?: unknown; patchResponse?: unknown }) {
  const calls: Call[] = [];
  let gets = 0;
  const graphRequest = vi.fn(async (path: string, options: any) => {
    calls.push({ path, options });
    if (options?.method === 'PATCH') {
      return opts.patchResponse ?? ok({ id: 'EVT123' });
    }
    gets++;
    return (gets === 1 ? opts.existing : opts.readback) ?? ok({});
  });
  return {
    client: { graphRequest } as any,
    calls,
    gets: () => calls.filter((c) => c.options?.method === 'GET'),
    patches: () => calls.filter((c) => c.options?.method === 'PATCH'),
  };
}

function registerUpdateEventTool(
  alias: 'update-calendar-event' | 'update-specific-calendar-event'
) {
  const specific = alias === 'update-specific-calendar-event';
  mockEndpoints.push({
    method: 'patch' as const,
    path: specific ? '/me/calendars/:calendarId/events/:eventId' : '/me/events/:eventId',
    alias,
    description: 'PATCH event',
    requestFormat: 'json' as const,
    parameters: [
      ...(specific ? [{ name: 'calendarId', type: 'Path' as const, schema: z.string() }] : []),
      { name: 'eventId', type: 'Path' as const, schema: z.string() },
      { name: 'body', type: 'Body' as const, schema: z.any() },
    ],
    response: z.any(),
  });
  mockEndpointsJson = [
    {
      pathPattern: specific
        ? '/me/calendars/{calendar-id}/events/{event-id}'
        : '/me/events/{event-id}',
      method: 'patch',
      toolName: alias,
      scopes: ['Calendars.ReadWrite'],
    },
  ];
}

async function setup(
  graph: ReturnType<typeof createGraph>,
  alias: 'update-calendar-event' | 'update-specific-calendar-event' = 'update-calendar-event'
) {
  registerUpdateEventTool(alias);
  vi.resetModules();
  const mod = await import('../graph-tools.js');
  const tools = new Map<string, { description: string; schema: any; handler: any }>();
  const server = {
    tool: vi.fn((name: string, description: string, schema: any, _a: any, handler: any) => {
      tools.set(name, { description, schema, handler });
    }),
  };
  mod.registerGraphTools(server as any, graph.client);
  return { mod, tools, handler: tools.get(alias)!.handler as (p: any) => Promise<any> };
}

function sentBody(call: Call): any {
  return JSON.parse(call.options.body as string);
}

function responseItems(result: any): any[] {
  return result.content.map((c: any) => {
    try {
      return JSON.parse(c.text);
    } catch {
      return c.text;
    }
  });
}

function teamsStatus(result: any): any {
  return responseItems(result).find((i) => i && typeof i === 'object' && i.teamsMeeting)
    ?.teamsMeeting;
}

function warnings(result: any): string[] {
  return responseItems(result)
    .filter((i) => i && typeof i === 'object' && typeof i.warning === 'string')
    .map((i) => i.warning as string);
}

describe('Teams meeting preservation on event body PATCH', () => {
  beforeEach(() => {
    mockEndpoints.length = 0;
    mockEndpointsJson = [];
    vi.clearAllMocks();
  });
  afterEach(() => {
    delete process.env.MS365_MCP_DISABLE_TEAMS_DEFAULT;
  });

  describe('extractTeamsBlock', () => {
    it('returns the separator-delimited block verbatim, including the System reference anchor', async () => {
      const { mod } = await setup(createGraph({}));
      expect(mod.extractTeamsBlock(OLD_HTML, JOIN_URL)).toBe(TEAMS_BLOCK);
    });

    it('returns undefined when the old body has no separator lines around the join url', async () => {
      const { mod } = await setup(createGraph({}));
      const html = `<html><body><div>Join: <a href="${JOIN_URL}">link</a></div></body></html>`;
      expect(mod.extractTeamsBlock(html, JOIN_URL)).toBeUndefined();
    });

    it('returns undefined when the old body does not contain the join url at all', async () => {
      const { mod } = await setup(createGraph({}));
      expect(
        mod.extractTeamsBlock('<html><body>no meeting</body></html>', JOIN_URL)
      ).toBeUndefined();
    });

    it('returns undefined rather than malformed HTML when the cut would be unbalanced', async () => {
      const { mod } = await setup(createGraph({}));
      // The closing separator sits inside an element opened before the join url:
      // a verbatim cut would leave an unclosed <div>.
      const html = `<html><body>${SEPARATOR_LINE}<div><a href="${JOIN_URL}">System reference</a>${SEPARATOR_LINE}</div></body></html>`;
      expect(mod.extractTeamsBlock(html, JOIN_URL)).toBeUndefined();
    });
  });

  describe('bodyContainsTeamsLink', () => {
    it('matches the full join url, the meetup-join path, and an &amp;-escaped url', async () => {
      const { mod } = await setup(createGraph({}));
      const withQuery =
        'https://teams.microsoft.com/l/meetup-join/19%3ameeting_x%40thread.v2/0?a=1&b=2';
      expect(mod.bodyContainsTeamsLink(`<a href="${JOIN_URL}">x</a>`, JOIN_URL)).toBe(true);
      expect(
        mod.bodyContainsTeamsLink(
          '<a href="https://teams.microsoft.com/l/meetup-join/19%3ameeting_ZDQ4NTk2%40thread.v2/0">x</a>',
          JOIN_URL
        )
      ).toBe(true);
      expect(
        mod.bodyContainsTeamsLink(
          '<a href="https://teams.microsoft.com/l/meetup-join/19%3ameeting_x%40thread.v2/0?a=1&amp;b=2">x</a>',
          withQuery
        )
      ).toBe(true);
      expect(mod.bodyContainsTeamsLink('<p>Agenda v2</p>', JOIN_URL)).toBe(false);
    });
  });

  describe('Teams event, body patched', () => {
    it('reads the event as HTML, appends the existing Teams block, and sends exactly one PATCH', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>Agenda v2</p>' } },
      });

      const gets = graph.gets();
      expect(gets).toHaveLength(2);
      expect(gets[0].path).toContain('/me/events/EVT123');
      expect(gets[0].path).toContain(
        '$select=isOnlineMeeting,onlineMeeting,onlineMeetingProvider,body'
      );
      expect(gets[0].options.headers.Prefer).toBe('outlook.body-content-type="html"');

      const patches = graph.patches();
      expect(patches).toHaveLength(1);
      const sent = sentBody(patches[0]);
      expect(sent.body.contentType).toBe('html');
      expect(sent.body.content.startsWith('<p>Agenda v2</p>')).toBe(true);
      expect(sent.body.content).toContain(TEAMS_BLOCK);
      expect(sent.body.content).toContain(`<a href="${JOIN_URL}">System reference</a>`);
      expect(sent.isOnlineMeeting).toBeUndefined();
      expect(sent.onlineMeetingProvider).toBeUndefined();

      expect(warnings(result)).toEqual([]);
      expect(teamsStatus(result)).toMatchObject({ attached: true, joinUrlUnchanged: true });
    });

    it('does the pre-read before the PATCH and the read-back after it', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);
      await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>x</p>' } },
      });
      expect(graph.calls.map((c) => c.options.method)).toEqual(['GET', 'PATCH', 'GET']);
      expect(graph.calls[2].path).toContain('$select=isOnlineMeeting,onlineMeeting');
    });

    it('inserts the block before </body> when the caller sends a full HTML document', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);
      await handler({
        eventId: 'EVT123',
        body: {
          body: {
            contentType: 'html',
            content: '<html><body><p>Agenda v2</p></body></html>',
          },
        },
      });
      const content = sentBody(graph.patches()[0]).body.content as string;
      expect(content.indexOf(TEAMS_BLOCK)).toBeGreaterThan(content.indexOf('Agenda v2'));
      expect(content.indexOf(TEAMS_BLOCK)).toBeLessThan(content.indexOf('</body>'));
      expect(content.endsWith('</body></html>')).toBe(true);
    });

    it('leaves the caller body alone when it already contains the existing joinUrl', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);
      const callerContent = `<p>Agenda v2</p>${TEAMS_BLOCK}`;

      await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: callerContent } },
      });

      const sent = sentBody(graph.patches()[0]);
      expect(sent.body.content).toBe(callerContent);
      expect(sent.isOnlineMeeting).toBeUndefined();
    });

    it('converts a text body to escaped HTML so the block can be appended', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);

      await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'text', content: 'Agenda <v2> & more\nsecond line' } },
      });

      const sent = sentBody(graph.patches()[0]);
      expect(sent.body.contentType).toBe('html');
      expect(sent.body.content).toContain('Agenda &lt;v2&gt; &amp; more');
      expect(sent.body.content).toContain('<br');
      expect(sent.body.content).not.toContain('Agenda <v2>');
      expect(sent.body.content).toContain(TEAMS_BLOCK);
    });

    it('treats a body with no contentType as text (Graph default) and converts it', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);

      await handler({ eventId: 'EVT123', body: { body: { content: 'a < b' } } });

      const sent = sentBody(graph.patches()[0]);
      expect(sent.body.contentType).toBe('html');
      expect(sent.body.content).toContain('a &lt; b');
      expect(sent.body.content).toContain(TEAMS_BLOCK);
    });

    it('works through the TOON output format used by --toon', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT, 'toon'),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }, 'toon'),
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>Agenda v2</p>' } },
      });

      expect(sentBody(graph.patches()[0]).body.content).toContain(TEAMS_BLOCK);
      expect(teamsStatus(result)).toMatchObject({ attached: true, joinUrlUnchanged: true });
    });

    it('applies to update-specific-calendar-event on the calendar-scoped path', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph, 'update-specific-calendar-event');

      await handler({
        calendarId: 'CAL1',
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>Agenda v2</p>' } },
      });

      expect(graph.gets()[0].path).toContain('/me/calendars/CAL1/events/EVT123');
      expect(graph.patches()).toHaveLength(1);
      expect(sentBody(graph.patches()[0]).body.content).toContain(TEAMS_BLOCK);
    });
  });

  describe('fallback when the block cannot be extracted', () => {
    const NO_SEPARATOR_EVENT = {
      isOnlineMeeting: true,
      onlineMeetingProvider: 'teamsForBusiness',
      onlineMeeting: { joinUrl: JOIN_URL },
      body: {
        contentType: 'html',
        content: `<html><body><div>Agenda</div><div>Join: <a href="${JOIN_URL}">link</a></div></body></html>`,
      },
    };

    it('sets isOnlineMeeting + teamsForBusiness in the same single PATCH and warns that the link changed', async () => {
      const graph = createGraph({
        existing: ok(NO_SEPARATOR_EVENT),
        readback: ok({
          isOnlineMeeting: true,
          onlineMeeting: { joinUrl: 'https://teams.microsoft.com/l/meetup-join/NEW' },
        }),
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>Agenda v2</p>' } },
      });

      expect(graph.patches()).toHaveLength(1);
      const sent = sentBody(graph.patches()[0]);
      expect(sent.isOnlineMeeting).toBe(true);
      expect(sent.onlineMeetingProvider).toBe('teamsForBusiness');
      expect(sent.body.content).toBe('<p>Agenda v2</p>');

      const w = warnings(result).join(' ');
      expect(w).toMatch(/Teams link/i);
      expect(w).toMatch(/chang/i);
      expect(teamsStatus(result)).toMatchObject({ attached: true, joinUrlUnchanged: false });
    });

    it('does not override a caller-supplied onlineMeetingProvider', async () => {
      const graph = createGraph({
        existing: ok(NO_SEPARATOR_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: 'https://x/NEW' } }),
      });
      const { handler } = await setup(graph);

      await handler({
        eventId: 'EVT123',
        body: {
          onlineMeetingProvider: 'teamsForBusiness',
          body: { contentType: 'html', content: '<p>x</p>' },
        },
      });

      expect(sentBody(graph.patches()[0]).onlineMeetingProvider).toBe('teamsForBusiness');
    });
  });

  describe('no preservation needed or wanted', () => {
    it('leaves a non-Teams event untouched: GET then PATCH, body exactly as sent, no read-back', async () => {
      const graph = createGraph({
        existing: ok({
          isOnlineMeeting: false,
          onlineMeeting: null,
          onlineMeetingProvider: 'unknown',
          body: { contentType: 'html', content: '<html><body>lunch</body></html>' },
        }),
      });
      const { handler } = await setup(graph);
      const callerBody = { body: { contentType: 'html', content: '<p>Agenda v2</p>' } };

      const result = await handler({ eventId: 'EVT123', body: structuredClone(callerBody) });

      expect(graph.calls.map((c) => c.options.method)).toEqual(['GET', 'PATCH']);
      expect(sentBody(graph.patches()[0])).toEqual(callerBody);
      expect(teamsStatus(result)).toBeUndefined();
      expect(warnings(result)).toEqual([]);
    });

    it('respects an explicit isOnlineMeeting:false: no GET, one PATCH, body untouched', async () => {
      const graph = createGraph({ existing: ok(TEAMS_EVENT) });
      const { handler } = await setup(graph);
      const callerBody = {
        isOnlineMeeting: false,
        body: { contentType: 'html', content: '<p>On-site only</p>' },
      };

      const result = await handler({ eventId: 'EVT123', body: structuredClone(callerBody) });

      expect(graph.calls.map((c) => c.options.method)).toEqual(['PATCH']);
      expect(sentBody(graph.patches()[0])).toEqual(callerBody);
      expect(teamsStatus(result)).toBeUndefined();
    });

    it("preserveTeams:'none' opts out entirely and is not sent to Graph", async () => {
      const graph = createGraph({ existing: ok(TEAMS_EVENT) });
      const { handler } = await setup(graph);
      const callerBody = { body: { contentType: 'html', content: '<p>Agenda v2</p>' } };

      const result = await handler({
        eventId: 'EVT123',
        preserveTeams: 'none',
        body: structuredClone(callerBody),
      });

      expect(graph.calls.map((c) => c.options.method)).toEqual(['PATCH']);
      const sent = sentBody(graph.patches()[0]);
      expect(sent).toEqual(callerBody);
      expect(JSON.stringify(sent)).not.toContain('preserveTeams');
      expect(graph.patches()[0].path).not.toContain('preserveTeams');
      expect(teamsStatus(result)).toBeUndefined();
    });

    it("preserveTeams:'auto' is a control param and never reaches Graph", async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: true, onlineMeeting: { joinUrl: JOIN_URL } }),
      });
      const { handler } = await setup(graph);

      await handler({
        eventId: 'EVT123',
        preserveTeams: 'auto',
        body: { body: { contentType: 'html', content: '<p>x</p>' } },
      });

      expect(JSON.stringify(sentBody(graph.patches()[0]))).not.toContain('preserveTeams');
      expect(graph.patches()[0].path).not.toContain('preserveTeams');
    });

    it('does not read the event when the PATCH has no body field (subject only)', async () => {
      const graph = createGraph({ existing: ok(TEAMS_EVENT) });
      const { handler } = await setup(graph);

      const result = await handler({ eventId: 'EVT123', body: { subject: 'Renamed' } });

      expect(graph.calls.map((c) => c.options.method)).toEqual(['PATCH']);
      expect(sentBody(graph.patches()[0])).toEqual({ subject: 'Renamed' });
      expect(teamsStatus(result)).toBeUndefined();
    });
  });

  describe('read-back after the PATCH', () => {
    it('says so loudly when the meeting ended up detached', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({ isOnlineMeeting: false, onlineMeeting: null }),
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>x</p>' } },
      });

      expect(teamsStatus(result)).toMatchObject({ attached: false, joinUrlUnchanged: false });
      const w = warnings(result).join(' ');
      expect(w).toMatch(/DETACHED/);
      expect(w).toMatch(/attendees/i);
    });

    it('warns when the meeting is attached but the joinUrl changed', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: ok({
          isOnlineMeeting: true,
          onlineMeeting: { joinUrl: 'https://teams.microsoft.com/l/meetup-join/OTHER' },
        }),
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>x</p>' } },
      });

      expect(teamsStatus(result)).toMatchObject({ attached: true, joinUrlUnchanged: false });
      expect(warnings(result).join(' ')).toMatch(/joinUrl changed|link changed/i);
    });

    it('warns that attachment could not be verified when the read-back fails', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        readback: {
          content: [{ type: 'text', text: JSON.stringify({ error: 'boom' }) }],
          isError: true,
        },
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>x</p>' } },
      });

      expect(warnings(result).join(' ')).toMatch(/could not verify/i);
    });

    it('skips the read-back when the PATCH itself failed', async () => {
      const graph = createGraph({
        existing: ok(TEAMS_EVENT),
        patchResponse: {
          content: [{ type: 'text', text: JSON.stringify({ error: 'nope' }) }],
          isError: true,
        },
      });
      const { handler } = await setup(graph);

      const result = await handler({
        eventId: 'EVT123',
        body: { body: { contentType: 'html', content: '<p>x</p>' } },
      });

      expect(graph.calls.map((c) => c.options.method)).toEqual(['GET', 'PATCH']);
      expect(result.isError).toBe(true);
      expect(teamsStatus(result)).toBeUndefined();
    });
  });

  describe('pre-read failure', () => {
    it('still sends the PATCH untouched and warns that Teams state could not be checked', async () => {
      const graph = createGraph({
        existing: {
          content: [{ type: 'text', text: JSON.stringify({ error: 'Graph 503' }) }],
          isError: true,
        },
      });
      const { handler } = await setup(graph);
      const callerBody = { body: { contentType: 'html', content: '<p>x</p>' } };

      const result = await handler({ eventId: 'EVT123', body: structuredClone(callerBody) });

      expect(graph.patches()).toHaveLength(1);
      expect(sentBody(graph.patches()[0])).toEqual(callerBody);
      expect(warnings(result).join(' ')).toMatch(/could not (read|check|verify)/i);
    });
  });

  describe('registration', () => {
    it.each(['update-calendar-event', 'update-specific-calendar-event'] as const)(
      'registers preserveTeams as an auto|none enum on %s and warns in the description',
      async (alias) => {
        const { tools } = await setup(createGraph({}), alias);
        const registered = tools.get(alias)!;
        expect(registered.schema.preserveTeams).toBeDefined();
        expect(registered.schema.preserveTeams.safeParse('auto').success).toBe(true);
        expect(registered.schema.preserveTeams.safeParse('none').success).toBe(true);
        expect(registered.schema.preserveTeams.safeParse('maybe').success).toBe(false);
        expect(registered.schema.preserveTeams.safeParse(undefined).success).toBe(true);
        expect(registered.schema.preserveTeams.description).toMatch(/Teams/);
        expect(registered.schema.preserveTeams.description).toMatch(/detach/i);
      }
    );

    it('does not register preserveTeams on other tools', async () => {
      mockEndpoints.push({
        method: 'get' as const,
        path: '/me/events/:eventId',
        alias: 'get-calendar-event',
        description: 'GET event',
        requestFormat: 'json' as const,
        parameters: [{ name: 'eventId', type: 'Path' as const, schema: z.string() }],
        response: z.any(),
      });
      mockEndpointsJson = [
        {
          pathPattern: '/me/events/{event-id}',
          method: 'get',
          toolName: 'get-calendar-event',
          scopes: ['Calendars.Read'],
        },
      ];
      vi.resetModules();
      const mod = await import('../graph-tools.js');
      const tools = new Map<string, any>();
      mod.registerGraphTools(
        { tool: (n: string, _d: string, s: any) => tools.set(n, s) } as any,
        createGraph({}).client
      );
      expect(tools.get('get-calendar-event').preserveTeams).toBeUndefined();
    });
  });
});
