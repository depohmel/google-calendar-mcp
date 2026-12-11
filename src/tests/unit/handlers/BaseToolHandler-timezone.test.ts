import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { GaxiosError } from 'gaxios';
import { OAuth2Client } from 'google-auth-library';
import { BaseToolHandler } from '../../../handlers/core/BaseToolHandler.js';

class TestHandler extends BaseToolHandler<Record<string, never>> {
  async runTool() {
    return { content: [] };
  }
  timezone() {
    return this.getCalendarTimezone(new OAuth2Client(), 'cal-id');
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
  let listGet: ReturnType<typeof vi.fn>;
  let metadataGet: ReturnType<typeof vi.fn>;
  let stderr: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    handler = new TestHandler();
    listGet = vi.fn();
    metadataGet = vi.fn();
    vi.spyOn(handler as any, 'getCalendar').mockReturnValue({
      calendarList: { get: listGet },
      calendars: { get: metadataGet }
    });
    stderr = vi.spyOn(process.stderr, 'write').mockImplementation(() => true);
    delete process.env.GOOGLE_CALENDAR_MCP_DEFAULT_TIMEZONE;
  });

  afterEach(() => {
    vi.restoreAllMocks();
    delete process.env.GOOGLE_CALENDAR_MCP_DEFAULT_TIMEZONE;
  });

  it("returns the calendar list entry's time zone without consulting metadata", async () => {
    listGet.mockResolvedValue({ data: { timeZone: 'Europe/Paris' } });
    await expect(handler.timezone()).resolves.toBe('Europe/Paris');
    expect(metadataGet).not.toHaveBeenCalled();
    expect(stderr).not.toHaveBeenCalled();
  });

  it('uses calendar metadata when the list entry has no time zone', async () => {
    listGet.mockResolvedValue({ data: {} });
    metadataGet.mockResolvedValue({ data: { timeZone: 'America/New_York' } });
    await expect(handler.timezone()).resolves.toBe('America/New_York');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('uses calendar metadata when the list lookup fails (calendar not in list)', async () => {
    listGet.mockRejectedValue(apiError(404));
    metadataGet.mockResolvedValue({ data: { timeZone: 'Europe/Paris' } });
    await expect(handler.timezone()).resolves.toBe('Europe/Paris');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('accepts an explicit UTC time zone from the calendar', async () => {
    listGet.mockResolvedValue({ data: { timeZone: 'UTC' } });
    metadataGet.mockResolvedValue({ data: { timeZone: 'UTC' } });
    vi.spyOn(handler as any, 'getSystemTimeZone').mockReturnValue('America/Denver');
    await expect(handler.timezone()).resolves.toBe('America/Denver');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('uses GOOGLE_CALENDAR_MCP_DEFAULT_TIMEZONE when both lookups fail', async () => {
    process.env.GOOGLE_CALENDAR_MCP_DEFAULT_TIMEZONE = 'America/Chicago';
    listGet.mockRejectedValue(apiError(403));
    metadataGet.mockRejectedValue(apiError(404));
    await expect(handler.timezone()).resolves.toBe('America/Chicago');
    expect(stderr).toHaveBeenCalledWith(expect.stringContaining('Could not read time zone for calendar "cal-id"'));
  });

  it('ignores an invalid GOOGLE_CALENDAR_MCP_DEFAULT_TIMEZONE and uses the system time zone', async () => {
    process.env.GOOGLE_CALENDAR_MCP_DEFAULT_TIMEZONE = 'Mars/Olympus_Mons';
    listGet.mockRejectedValue(apiError(403));
    metadataGet.mockRejectedValue(apiError(404));
    vi.spyOn(handler as any, 'getSystemTimeZone').mockReturnValue('America/Denver');
    await expect(handler.timezone()).resolves.toBe('America/Denver');
  });

  it('falls back to the system time zone with a warning when nothing provides one', async () => {
    listGet.mockRejectedValue(new Error('timeout of 3000ms exceeded'));
    metadataGet.mockRejectedValue(new Error('timeout of 3000ms exceeded'));
    vi.spyOn(handler as any, 'getSystemTimeZone').mockReturnValue('UTC');
    await expect(handler.timezone()).resolves.toBe('UTC');
    expect(stderr).toHaveBeenCalledWith(expect.stringContaining('Could not read time zone for calendar "cal-id" (timeout of 3000ms exceeded; timeout of 3000ms exceeded)'));
  });

  it('does not warn when the calendar simply has no time zone', async () => {
    listGet.mockResolvedValue({ data: {} });
    metadataGet.mockResolvedValue({ data: {} });
    vi.spyOn(handler as any, 'getSystemTimeZone').mockReturnValue('America/Denver');
    await expect(handler.timezone()).resolves.toBe('America/Denver');
    expect(stderr).not.toHaveBeenCalled();
  });

  it('skips the metadata lookup when the API surface has no calendars.get', async () => {
    vi.spyOn(handler as any, 'getCalendar').mockReturnValue({ calendarList: { get: listGet } });
    listGet.mockResolvedValue({ data: {} });
    vi.spyOn(handler as any, 'getSystemTimeZone').mockReturnValue('UTC');
    await expect(handler.timezone()).resolves.toBe('UTC');
    expect(stderr).not.toHaveBeenCalled();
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

