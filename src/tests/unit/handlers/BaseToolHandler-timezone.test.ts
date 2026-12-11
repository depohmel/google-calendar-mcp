import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { GaxiosError } from 'gaxios';
import { OAuth2Client } from 'google-auth-library';
import { McpError } from '@modelcontextprotocol/sdk/types.js';
import { BaseToolHandler } from '../../../handlers/core/BaseToolHandler.js';

class TestHandler extends BaseToolHandler<Record<string, never>> {
  async runTool() {
    return { content: [] };
  }
  timezone(operation?: 'read' | 'write') {
    return this.getCalendarTimezone(new OAuth2Client(), 'cal-id', operation);
  }
  strictTimezone(client: OAuth2Client, calendarId: string) {
    return this.tryGetCalendarTimezoneStrict(client, calendarId);
  }
  resolveOnce(clients: OAuth2Client[]) {
    return this.resolveDefaultCalendarTimezoneOnce(clients);
  }
}

type ClientCalendarMocks = {
  listTzByCalendar?: Record<string, string>;
  metaTzByCalendar?: Record<string, string>;
};

function handlerWith(perClient: Map<OAuth2Client, ClientCalendarMocks>): TestHandler {
  const handler = new TestHandler();
  vi.spyOn(handler as any, 'getCalendar').mockImplementation((client: OAuth2Client) => {
    const cfg = perClient.get(client) ?? {};
    return {
      calendarList: {
        get: vi.fn().mockImplementation(({ calendarId }: { calendarId: string }) =>
          cfg.listTzByCalendar?.[calendarId]
            ? Promise.resolve({ data: { timeZone: cfg.listTzByCalendar[calendarId] } })
            : Promise.reject(apiError(404))
        )
      },
      calendars: {
        get: vi.fn().mockImplementation(({ calendarId }: { calendarId: string }) =>
          cfg.metaTzByCalendar?.[calendarId]
            ? Promise.resolve({ data: { timeZone: cfg.metaTzByCalendar[calendarId] } })
            : Promise.reject(apiError(404))
        )
      }
    };
  });
  return handler;
}

function apiError(status: number): GaxiosError {
  const error = new GaxiosError(`HTTP ${status}`, {} as any, { status, data: {} } as any);
  error.response = { status, data: {} } as any;
  return error;
}

describe('BaseToolHandler.getCalendarTimezone', () => {
  let handler: TestHandler;
  let get: ReturnType<typeof vi.fn>;
  let stderr: ReturnType<typeof vi.spyOn>;

  let metadataGet: ReturnType<typeof vi.fn>;

  beforeEach(() => {
    handler = new TestHandler();
    get = vi.fn();
    // Default: calendar metadata lookup also fails (404), matching a calendar
    // that is simply inaccessible. Individual tests override as needed.
    metadataGet = vi.fn().mockRejectedValue(apiError(404));
    vi.spyOn(handler as any, 'getCalendar').mockReturnValue({
      calendarList: { get },
      calendars: { get: metadataGet }
    });
    stderr = vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("returns the calendar's time zone", async () => {
    get.mockResolvedValue({ data: { timeZone: 'Europe/Paris' } });
    await expect(handler.timezone('write')).resolves.toBe('Europe/Paris');
  });

  it('uses UTC when the calendar has no time zone', async () => {
    get.mockResolvedValue({ data: {} });
    await expect(handler.timezone('write')).resolves.toBe('UTC');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('falls back to UTC with a warning on read paths', async () => {
    get.mockRejectedValue(new Error('timeout of 3000ms exceeded'));
    await expect(handler.timezone('read')).resolves.toBe('UTC');
    expect(stderr).toHaveBeenCalledWith(expect.stringContaining('Could not read time zone for calendar "cal-id" (timeout of 3000ms exceeded)'));
  });

  it('throws on write paths for transient failures', async () => {
    get.mockRejectedValue(apiError(500));
    await expect(handler.timezone('write')).rejects.toBeInstanceOf(McpError);
  });

  it.each([403, 404])('falls back to UTC on write paths when the calendar is not in the list (%i)', async (status) => {
    get.mockRejectedValue(apiError(status));
    await expect(handler.timezone('write')).resolves.toBe('UTC');
    expect(stderr).toHaveBeenCalled();
  });

  it('reads the time zone from calendar metadata when the list lookup misses (read)', async () => {
    get.mockRejectedValue(apiError(404));
    metadataGet.mockResolvedValue({ data: { timeZone: 'Asia/Tokyo' } });
    await expect(handler.timezone('read')).resolves.toBe('Asia/Tokyo');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('reads the time zone from calendar metadata when the list lookup misses (write)', async () => {
    // Shared-by-ID calendar absent from the account's calendar list (e.g. with a
    // service account): still readable via the calendar metadata endpoint.
    get.mockRejectedValue(apiError(404));
    metadataGet.mockResolvedValue({ data: { timeZone: 'Asia/Tokyo' } });
    await expect(handler.timezone('write')).resolves.toBe('Asia/Tokyo');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('still throws on write paths for transient failures when metadata also fails', async () => {
    get.mockRejectedValue(apiError(500));
    metadataGet.mockRejectedValue(new Error('timeout of 3000ms exceeded'));
    await expect(handler.timezone('write')).rejects.toBeInstanceOf(McpError);
  });
});

describe('BaseToolHandler.tryGetCalendarTimezoneStrict', () => {
  let stderr: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    stderr = vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('returns the time zone from the calendar list when readable', async () => {
    const client = new OAuth2Client();
    const handler = handlerWith(new Map([[client, { listTzByCalendar: { 'cal-id': 'Europe/Paris' } }]]));
    await expect(handler.strictTimezone(client, 'cal-id')).resolves.toBe('Europe/Paris');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('falls back to the metadata endpoint when the list lookup fails', async () => {
    const client = new OAuth2Client();
    const handler = handlerWith(new Map([[client, { metaTzByCalendar: { 'cal-id': 'Asia/Tokyo' } }]]));
    await expect(handler.strictTimezone(client, 'cal-id')).resolves.toBe('Asia/Tokyo');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('returns null silently when neither endpoint exposes a time zone', async () => {
    const client = new OAuth2Client();
    const handler = handlerWith(new Map([[client, {}]]));
    await expect(handler.strictTimezone(client, 'cal-id')).resolves.toBeNull();
    expect(stderr).not.toHaveBeenCalled();
  });
});

describe('BaseToolHandler.resolveDefaultCalendarTimezoneOnce', () => {
  let stderr: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    stderr = vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllEnvs();
  });

  it('resolves the configured default calendar zone from the first account that can read it', async () => {
    vi.stubEnv('GOOGLE_CALENDAR_MCP_DEFAULT_CALENDAR_ID', 'shared@example.com');
    const clientA = new OAuth2Client();
    const clientB = new OAuth2Client();
    const handler = handlerWith(new Map([
      [clientA, { listTzByCalendar: { 'shared@example.com': 'Europe/Berlin' } }],
      [clientB, { listTzByCalendar: { 'shared@example.com': 'America/Chicago' } }]
    ]));
    await expect(handler.resolveOnce([clientA, clientB])).resolves.toBe('Europe/Berlin');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('falls back to the first readable primary calendar zone when no account can read the default', async () => {
    vi.stubEnv('GOOGLE_CALENDAR_MCP_DEFAULT_CALENDAR_ID', 'shared@example.com');
    const clientA = new OAuth2Client();
    const clientB = new OAuth2Client();
    const handler = handlerWith(new Map([
      [clientA, {}],
      [clientB, { listTzByCalendar: { primary: 'America/Los_Angeles' } }]
    ]));
    await expect(handler.resolveOnce([clientA, clientB])).resolves.toBe('America/Los_Angeles');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('returns undefined when nothing is readable, leaving callers to their historical fallback', async () => {
    vi.stubEnv('GOOGLE_CALENDAR_MCP_DEFAULT_CALENDAR_ID', 'shared@example.com');
    const clientA = new OAuth2Client();
    const handler = handlerWith(new Map([[clientA, {}]]));
    await expect(handler.resolveOnce([clientA])).resolves.toBeUndefined();
    expect(stderr).not.toHaveBeenCalled();
  });

  it('reads the historical primary zone once when no default is configured', async () => {
    vi.stubEnv('GOOGLE_CALENDAR_MCP_DEFAULT_CALENDAR_ID', '');
    const client = new OAuth2Client();
    const handler = handlerWith(new Map([[client, { listTzByCalendar: { primary: 'Europe/Paris' } }]]));
    await expect(handler.resolveOnce([client])).resolves.toBe('Europe/Paris');
  });
});
