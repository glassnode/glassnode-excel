import {cached, cachePrefixFor, clientSettings, fetchWithSource, rateLimitSettings, resetApi} from './api';
import {METRIC as METRIC_IMPL} from './metrics';
import {mockFetch} from './testFetch';

describe('cachePrefixFor', () => {
  it('keeps the prefix while the key stays the same', async () => {
    const first = cachePrefixFor('key-a');
    expect(cachePrefixFor('key-a')).toBe(first);
  });

  it('gives a new prefix when the key changes', async () => {
    const a = cachePrefixFor('key-a');
    const b = cachePrefixFor('key-b');
    expect(b).not.toBe(a);
  });

  it('never gives overlapping calls with different keys the same prefix', async () => {
    cachePrefixFor('key-a');

    const b = cachePrefixFor('key-b');
    const a = cachePrefixFor('key-a');

    expect(a).not.toBe(b);
  });
});

describe('client requests', () => {
  const path = '/api/glassnode/v1/metrics/addresses/active_count';
  let mock: ReturnType<typeof mockFetch>;

  beforeEach(() => {
    clientSettings.retryDelay = 1;
    mock = mockFetch();
    (global as any).OfficeRuntime.storage.getItem.mockReturnValue('secret-key-123');
    resetApi();
  });

  afterEach(() => {
    mock.restore();
  });

  it('adds source=excel-add-in and the api_key query parameter, and sends no headers', async () => {
    mock.onGet(path).reply(200, [{t: 1640995200, v: 1}]);

    await METRIC_IMPL('BTC', '/addresses/active_count', new Date('2022-01-01T00:00:00Z'), null, 'e=binance');

    const request = mock.history.get[0];
    expect(request.params.source).toBe('excel-add-in');
    expect(request.params.e).toBe('binance');
    expect(request.params.api_key).toBe('secret-key-123');
    // Windows desktop runs custom functions in a runtime that allows only simple CORS requests:
    // any header, X-Api-Key included, makes the request fail there with no status
    expect(request.init?.headers).toBeUndefined();
    expect(request.headers).toEqual({});
  });

  describe('keeps the key out of cells and logs', () => {
    const SECRET = 'secret-key-123';
    let logged: unknown[][];
    let spies: jest.SpyInstance[];

    beforeEach(() => {
      logged = [];
      spies = (['log', 'warn', 'error'] as const).map(level => jest.spyOn(console, level).mockImplementation((...args: unknown[]) => void logged.push(args)));
    });
    afterEach(() => spies.forEach(spy => spy.mockRestore()));

    /** Every string reachable from the logged arguments, error messages and causes included. */
    function loggedText(): string {
      const seen = new Set<unknown>();
      const walk = (value: unknown): string => {
        if (value === null || typeof value !== 'object') return String(value);
        if (seen.has(value)) return '';
        seen.add(value);
        const parts = Object.getOwnPropertyNames(value).map(key => walk((value as Record<string, unknown>)[key]));
        return parts.join(' ');
      };
      return logged.map(walk).join('\n');
    }

    it('on a network error whose message quotes the request URL', async () => {
      mock.fetch.mockImplementation((async (url: string) => {
        throw new TypeError(`Failed to fetch ${url}`);
      }) as any);

      const result = await METRIC_IMPL('BTC', '/addresses/active_count', new Date('2022-01-01T00:00:00Z'));

      expect(mock.fetch.mock.calls[0][0]).toContain(SECRET);
      expect(String(result[0][0])).toMatch(/^Error/);
      expect(JSON.stringify(result)).not.toContain(SECRET);
      expect(logged.length).toBeGreaterThan(0);
      expect(loggedText()).not.toContain(SECRET);
    });

    it('on an error body that echoes the request URL (body read without AbortController)', async () => {
      const original = global.AbortController;
      // Without AbortController, timedFetch hands the response straight to the client, which reads the body
      delete (global as any).AbortController;
      try {
        mock.onGet(path).reply(400, {message: `bad request: ${path}?api_key=${SECRET}`});

        const result = await METRIC_IMPL('BTC', '/addresses/active_count', new Date('2022-01-01T00:00:00Z'));

        expect(result).toEqual([['Error: HTTP error! status: 400']]);
        // The client read the body: its detail is logged, with the key masked
        expect(loggedText()).toContain('bad request');
        expect(loggedText()).not.toContain(SECRET);
      } finally {
        global.AbortController = original;
      }
    });
  });

  it('fetchWithSource passes headers and options through untouched', async () => {
    mock.onGet(path).reply(200, []);
    const init = {headers: {'X-Api-Key': 'k'}, redirect: 'manual' as const};

    await fetchWithSource('https://example.test' + path + '?a=BTC', init);
    await fetchWithSource('https://example.test' + path + '?', init);

    const [url, passed] = mock.fetch.mock.calls[0];
    expect(url).toBe('https://example.test' + path + '?a=BTC&source=excel-add-in');
    // Same headers and redirect mode; only a timeout signal is added
    expect(passed.headers).toBe(init.headers);
    expect(passed.redirect).toBe('manual');
    expect(passed.signal).toBeDefined();
    expect(mock.fetch.mock.calls[1][0]).toBe('https://example.test' + path + '?source=excel-add-in');
  });

  it('blocks "." and ".." in the metric path before any request', async () => {
    for (const metric of ['/addresses/../x', '/addresses/./x', '/addresses/active.count']) {
      expect(await METRIC_IMPL('BTC', metric, new Date('2022-01-01T00:00:00Z'))).toEqual([
        ['Error: Invalid path, make sure to use API endpoint notation like /addresses/active_count'],
      ]);
    }
    expect(mock.fetch).not.toHaveBeenCalled();
  });

  it('reports a rejected parameter such as f=xml as an error, without a request', async () => {
    const result = await METRIC_IMPL('BTC', '/addresses/active_count', new Date('2022-01-01T00:00:00Z'), null, 'f=xml');

    expect(result).toEqual([['Error: f must be json; the add-in only reads JSON']]);
    expect(mock.fetch).not.toHaveBeenCalled();
  });

  it('maps a network failure to the unknown-status error', async () => {
    mock.onGet(path).networkError();

    expect(await METRIC_IMPL('BTC', '/addresses/active_count', new Date('2022-01-01T00:00:00Z'))).toEqual([['Error: HTTP error! status: unknown']]);
  });

  it('keeps a failed request out of the cache and shares one request between identical calls', async () => {
    mock.onGet(path).replyOnce(async () => [500]);
    mock.onGet(path).replyOnce(async () => [500]);
    mock.onGet(path).replyOnce(async () => [500]);
    mock.onGet(path).reply(200, [{t: 1640995200, v: 7}]);
    const start = new Date('2022-01-01T00:00:00Z');

    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([['Error: HTTP error! status: 500']]);
    const [a, b] = await Promise.all([METRIC_IMPL('BTC', '/addresses/active_count', start), METRIC_IMPL('BTC', '/addresses/active_count', start)]);

    expect(a).toEqual([[7]]);
    expect(b).toEqual([[7]]);
    expect(mock.history.get).toHaveLength(4);
  });

  it('never runs more than 6 requests at once', async () => {
    let active = 0;
    let peak = 0;
    let started = 0;
    const releases: Array<() => void> = [];
    mock.fetch.mockImplementation((async () => {
      active += 1;
      started += 1;
      peak = Math.max(peak, active);
      await new Promise<void>(resolve => releases.push(resolve));
      active -= 1;
      return {ok: true, status: 200, statusText: 'OK', headers: {get: () => null}, json: async () => [{t: 1, v: 1}], text: async () => ''};
    }) as any);

    const calls = Array.from({length: 10}, (_, i) => METRIC_IMPL('BTC', '/addresses/active_count', new Date('2022-01-01T00:00:00Z'), null, `e=ex${i}`));
    await new Promise(resolve => setTimeout(resolve, 20));
    expect(peak).toBe(6);

    while (started < 10 || active > 0) {
      releases.splice(0).forEach(release => release());
      await new Promise(resolve => setTimeout(resolve, 5));
    }
    const results = await Promise.all(calls);
    expect(results).toHaveLength(10);
    expect(peak).toBe(6);
  });

  // --- review fixes ---
  const start = new Date('2022-01-01T00:00:00Z');
  const storage = () => (global as any).OfficeRuntime.storage.getItem;
  const okResponse = (body: () => Promise<unknown>) => ({
    ok: true,
    status: 200,
    statusText: 'OK',
    headers: {get: () => null},
    json: body,
    text: async () => '',
  });

  it('times out a stalled request, so it frees its slot and shows the network error', async () => {
    const timeout = clientSettings.requestTimeout;
    clientSettings.requestTimeout = 20;
    try {
      // Never answers; rejects only when its signal aborts
      mock.fetch.mockImplementation(
        ((_url: string, init: RequestInit) =>
          new Promise((_resolve, reject) => init.signal.addEventListener('abort', () => reject(init.signal.reason)))) as any,
      );
      const calls = Array.from({length: 7}, (_, i) => METRIC_IMPL('BTC', '/addresses/active_count', start, null, `e=ex${i}`));

      const results = await Promise.all(calls);

      expect(results.every(r => r[0][0] === 'Error: HTTP error! status: unknown')).toBe(true);
    } finally {
      clientSettings.requestTimeout = timeout;
    }
  });

  it('shows an invalid response, not "No data available", when the body is not JSON', async () => {
    mock.fetch.mockImplementation((async () =>
      okResponse(async () => {
        throw new SyntaxError('Unexpected token < in JSON');
      })) as any);

    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([['Error: Invalid response format']]);
  });

  it('does not cache a malformed response', async () => {
    mock.onGet(path).replyOnce(async () => [200, [null]]);
    mock.onGet(path).reply(200, [{t: 1640995200, v: 7}]);

    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([['Error: Invalid response format']]);
    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([[7]]);
  });

  it('never echoes a rejected f value or a parameter without "=" into the cell or the log', async () => {
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => {});
    const error = jest.spyOn(console, 'error').mockImplementation(() => {});
    const log = jest.spyOn(console, 'log').mockImplementation(() => {});
    mock.onGet(path).reply(200, [{t: 1640995200, v: 7}]);
    try {
      const cell = await METRIC_IMPL('BTC', '/addresses/active_count', start, null, 'f=SENTINEL-SECRET');
      await METRIC_IMPL('BTC', '/addresses/active_count', start, null, 'SENTINEL-SECRET');
      await METRIC_IMPL('BTC', '/addresses/active_count', start, null, 'SENTINEL-SECRET=');

      expect(JSON.stringify(cell)).not.toContain('SENTINEL');
      const logged = JSON.stringify([...warn.mock.calls, ...error.mock.calls, ...log.mock.calls]);
      expect(logged).not.toContain('SENTINEL');
    } finally {
      warn.mockRestore();
      error.mockRestore();
      log.mockRestore();
    }
  });

  it('treats the path with or without "/" and an explicit f=json as the same cached request', async () => {
    mock.onGet(path).reply(200, [{t: 1640995200, v: 7}]);

    await METRIC_IMPL('BTC', '/addresses/active_count', start);
    await METRIC_IMPL('BTC', 'addresses/active_count', start);
    await METRIC_IMPL('BTC', '/addresses/active_count', start, null, 'f=json');

    expect(mock.history.get).toHaveLength(1);
  });

  it('drops the cache when the key is removed, even if the same key is saved again', async () => {
    mock.onGet(path).reply(200, [{t: 1640995200, v: 7}]);

    await METRIC_IMPL('BTC', '/addresses/active_count', start);
    storage().mockReturnValue(null);
    expect((await METRIC_IMPL('BTC', '/addresses/active_count', start))[0][0]).toMatch(/API key not configured/);
    storage().mockReturnValue('secret-key-123');
    await METRIC_IMPL('BTC', '/addresses/active_count', start);

    expect(mock.history.get).toHaveLength(2);
  });

  it('does not show data from a key that was removed while the request ran', async () => {
    let release: () => void = () => {};
    mock.onGet(path).replyOnce(() => new Promise(resolve => (release = () => resolve([200, [{t: 1640995200, v: 7}]]))));

    const pending = METRIC_IMPL('BTC', '/addresses/active_count', start);
    await new Promise(resolve => setTimeout(resolve, 5));
    storage().mockReturnValue(null);
    await METRIC_IMPL('BTC', '/addresses/active_count', start);
    release();

    expect(await pending).toEqual([['Error: the API key changed while loading. Recalculate to load the data again.']]);
  });

  it('keeps at most 500 finished responses', async () => {
    const load = jest.fn(async () => 1);
    for (let i = 0; i < 501; i++) {
      await cached(`id-${i}`, 60_000, load);
    }
    await cached('id-0', 60_000, load);

    // id-0 was the oldest and was dropped, so it loads again
    expect(load).toHaveBeenCalledTimes(502);
  });

  it('retries a request whose body stalls after the headers, and shows the network error', async () => {
    const timeout = clientSettings.requestTimeout;
    clientSettings.requestTimeout = 20;
    try {
      mock.fetch.mockImplementation((async () => ({
        ok: true,
        status: 200,
        statusText: 'OK',
        headers: {get: () => null},
        text: () => new Promise(() => {}),
      })) as any);

      expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([['Error: HTTP error! status: unknown']]);
      // First attempt and two retries
      expect(mock.fetch).toHaveBeenCalledTimes(3);
    } finally {
      clientSettings.requestTimeout = timeout;
    }
  });

  it('does not cache rows of mixed shape or with an impossible timestamp', async () => {
    mock.onGet(path).replyOnce(async () => [
      200,
      [
        {t: 1640995200, v: 1},
        {t: 1641081600, o: {a: 1}},
      ],
    ]);
    mock.onGet(path).replyOnce(async () => [200, [{t: 1e20, v: 1}]]);
    mock.onGet(path).reply(200, [{t: 1640995200, v: 7}]);
    const end = new Date('2022-01-03T00:00:00Z');

    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start, end)).toEqual([['Error: Invalid response format']]);
    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start, end)).toEqual([['Error: Invalid response format']]);
    expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([[7]]);
  });

  it('keeps at most 500 responses after a burst of requests that all finish later', async () => {
    const releases: Array<() => void> = [];
    const load = jest.fn(() => new Promise<number>(resolve => releases.push(() => resolve(1))));
    const calls = Array.from({length: 501}, (_, i) => cached(`burst-${i}`, 60_000, load));
    while (releases.length > 0 || load.mock.calls.length < 501) {
      releases.splice(0).forEach(release => release());
      await new Promise(resolve => setTimeout(resolve, 0));
    }
    await Promise.all(calls);

    const again = cached('burst-0', 60_000, async () => 2);

    expect(await again).toBe(2);
  });

  it('does not send a queued request once the key has changed', async () => {
    const keysSent: string[] = [];
    const releases: Array<() => void> = [];
    mock.fetch.mockImplementation((async (url: string) => {
      keysSent.push(new URL(url, 'http://localhost').searchParams.get('api_key') ?? '');
      await new Promise<void>(resolve => releases.push(resolve));
      return {ok: true, status: 200, statusText: 'OK', headers: {get: () => null}, text: async () => '[{"t":1640995200,"v":7}]'};
    }) as any);
    storage().mockReturnValue('key-a');
    // Six requests fill every slot; the seventh waits in the queue
    const running = Array.from({length: 6}, (_, i) => METRIC_IMPL('BTC', '/addresses/active_count', start, null, `e=ex${i}`));
    const queued = METRIC_IMPL('BTC', '/addresses/active_count', start, null, 'e=queued');
    await new Promise(resolve => setTimeout(resolve, 10));

    // A call with another key starts a new generation; it also waits for a slot
    storage().mockReturnValue('key-b');
    const otherKey = METRIC_IMPL('BTC', '/addresses/active_count', start, null, 'e=other-key');
    await new Promise(resolve => setTimeout(resolve, 5));
    while (releases.length > 0) {
      releases.splice(0).forEach(release => release());
      await new Promise(resolve => setTimeout(resolve, 5));
    }

    expect(await queued).toEqual([['Error: the API key changed while loading. Recalculate to load the data again.']]);
    await Promise.all([...running, otherKey]);
    expect(keysSent.filter(key => key === 'key-a')).toHaveLength(6);
    expect(keysSent.filter(key => key === 'key-b')).toHaveLength(1);
  });

  it('keeps the status of a failed response whose body stalls, without retrying it', async () => {
    const timeout = clientSettings.requestTimeout;
    clientSettings.requestTimeout = 20;
    let signal: AbortSignal | undefined;
    try {
      mock.fetch.mockImplementation(
        (async (_url: string, init: RequestInit) => (
          (signal = init.signal),
          {
            ok: false,
            status: 401,
            statusText: 'Unauthorized',
            headers: {get: () => null},
            text: () => new Promise(() => {}),
          }
        )) as any,
      );

      expect(await METRIC_IMPL('BTC', '/addresses/active_count', start)).toEqual([['Error: HTTP error! status: 401']]);
      expect(mock.fetch).toHaveBeenCalledTimes(1);
      // Its download was stopped
      expect(signal?.aborted).toBe(true);
    } finally {
      clientSettings.requestTimeout = timeout;
    }
  });
});

describe('rate limit (429)', () => {
  const start = new Date('2022-01-01T00:00:00Z');
  const RATE_LIMITED = [['Error: 429 rate limit exceeded - too many requests to the Glassnode API']];
  const defaults = {...rateLimitSettings};
  let mock: ReturnType<typeof mockFetch>;
  /** Scripted replies in order; once used up, every request gets the last one. */
  let replies: Array<{status: number; headers?: Record<string, string>}>;
  /** When each request was sent, in ms of fake time since the test began. */
  let sentAt: number[];
  let keysSent: string[];
  let t0: number;

  const reply = (status: number, headers: Record<string, string> = {}) => ({
    ok: status >= 200 && status < 300,
    status,
    statusText: String(status),
    headers: {get: (name: string) => headers[name.toLowerCase()] ?? null},
    text: async () => (status === 200 ? '[{"t":1640995200,"v":7}]' : ''),
  });
  const metric = (n: number | string = 0) => METRIC_IMPL('BTC', '/addresses/active_count', start, null, `e=ex${n}`);

  beforeEach(() => {
    jest.useFakeTimers();
    t0 = Date.now();
    // Client retries wait ~0 ms; pause jitter at its minimum (half the backoff)
    clientSettings.retryDelay = 1;
    jest.spyOn(Math, 'random').mockReturnValue(0);
    Object.assign(rateLimitSettings, defaults);
    mock = mockFetch();
    (global as any).OfficeRuntime.storage.getItem.mockReturnValue('key-a');
    resetApi();
    replies = [];
    sentAt = [];
    keysSent = [];
    mock.fetch.mockImplementation((async (url: string) => {
      sentAt.push(Date.now() - t0);
      keysSent.push(new URL(url, 'http://localhost').searchParams.get('api_key') ?? '');
      const next = replies.length > 1 ? replies.shift()! : replies[0];
      return reply(next.status, next.headers);
    }) as any);
  });

  afterEach(() => {
    mock.restore();
    jest.restoreAllMocks();
    jest.useRealTimers();
    Object.assign(rateLimitSettings, defaults);
  });

  it('waits out a pause with backoff before retrying a 429, and shows the data', async () => {
    replies = [{status: 429}, {status: 200}];
    const call = metric();

    await jest.advanceTimersByTimeAsync(7_499);
    expect(sentAt).toEqual([0]);
    await jest.advanceTimersByTimeAsync(10);

    expect(await call).toEqual([[7]]);
    // First pause: half to all of 15 s; Math.random() = 0 gives 7.5 s
    expect(sentAt[1]).toBeGreaterThanOrEqual(7_500);
    expect(sentAt[1]).toBeLessThan(7_510);
  });

  it('doubles the pause while 429s continue, and shows the error once the pauses run out', async () => {
    replies = [{status: 429}];
    const call = metric();

    await jest.advanceTimersByTimeAsync(100_000);

    expect(await call).toEqual(RATE_LIMITED);
    // The first send and one after each of the six pauses
    expect(sentAt).toHaveLength(7);
    // 7.5 s, then 15 s (half of 30 s, the cap)
    expect(sentAt[1] - sentAt[0]).toBeGreaterThanOrEqual(7_500);
    expect(sentAt[2] - sentAt[1]).toBeGreaterThanOrEqual(15_000);
    expect(sentAt[2] - sentAt[1]).toBeLessThan(15_010);
  });

  it.each([
    ['Retry-After in seconds', {'retry-after': '4'}, 4_000],
    ['x-rate-limit-reset', {'x-rate-limit-reset': '9'}, 9_000],
    ['a Retry-After beyond the cap', {'retry-after': '600'}, 30_000],
  ])('honours %s when the response lets it be read', async (_label, headers, wait) => {
    replies = [{status: 429, headers}, {status: 200}];
    const call = metric();

    await jest.advanceTimersByTimeAsync(wait - 1);
    expect(sentAt).toHaveLength(1);
    await jest.advanceTimersByTimeAsync(10);

    expect(await call).toEqual([[7]]);
    expect(sentAt[1]).toBeGreaterThanOrEqual(wait);
  });

  it('pauses every request: six 429s at once start one pause, and queued calls wait for it too', async () => {
    replies = [...Array.from({length: 6}, () => ({status: 429})), {status: 200}];
    const calls = Array.from({length: 8}, (_, i) => metric(i));

    await jest.advanceTimersByTimeAsync(7_000);
    // The six that went first got a 429; nothing else is sent during the pause
    expect(sentAt).toEqual([0, 0, 0, 0, 0, 0]);
    await jest.advanceTimersByTimeAsync(1_000);

    expect(await Promise.all(calls)).toEqual(Array.from({length: 8}, () => [[7]]));
    // One pause of 7.5 s, not six growing ones
    expect(sentAt.slice(6).every(at => at >= 7_500 && at < 7_510)).toBe(true);
  });

  // The pauses are at their shortest here (Math.random() = 0), so calls use up their attempts soonest
  it.each([0, 20_000, 45_000])('fills 1,500 cells against a limit of 600 per 60 s, starting %i ms into a window', async offset => {
    let currentWindow = -1;
    let used = 0;
    let refused = 0;
    mock.fetch.mockImplementation((async () => {
      await new Promise(resolve => setTimeout(resolve, 200));
      const window = Math.floor((Date.now() - t0 + offset) / 60_000);
      if (window !== currentWindow) {
        currentWindow = window;
        used = 0;
      }
      used += 1;
      if (used <= 600) return reply(200);
      refused += 1;
      return reply(429);
    }) as any);
    const calls = Array.from({length: 1_500}, (_, i) => metric(i));

    await jest.advanceTimersByTimeAsync(300_000);

    const cells = await Promise.all(calls);
    expect(cells.filter(cell => String(cell[0][0]) !== '7')).toEqual([]);
    expect(refused).toBeGreaterThan(0);
  });

  it('gives up on a request that always gets a 429 while others succeed', async () => {
    let refused = 0;
    mock.fetch.mockImplementation((async (url: string) => {
      if (!url.includes('e=exbad')) return reply(200);
      refused += 1;
      return reply(429);
    }) as any);
    const bad = metric('bad');
    const others: Array<Promise<unknown>> = [];
    // A success after each pause resets the count of pauses in a row, so maxPauses never applies
    for (let i = 0; i < 300; i += 1) {
      others.push(metric(i));
      await jest.advanceTimersByTimeAsync(1_000);
    }

    expect(await bad).toEqual(RATE_LIMITED);
    // Three client attempts, each sent once and again after up to two pauses
    expect(refused).toBe(9);
    expect(await Promise.all(others)).toEqual(others.map(() => [[7]]));
  });

  it('starts the backoff again after a successful response', async () => {
    replies = [{status: 429}, {status: 200}, {status: 429}, {status: 200}];
    const first = metric(1);
    await jest.advanceTimersByTimeAsync(8_000);
    expect(await first).toEqual([[7]]);

    const second = metric(2);
    await jest.advanceTimersByTimeAsync(8_000);

    expect(await second).toEqual([[7]]);
    expect(sentAt[3] - sentAt[2]).toBeLessThan(7_510);
  });

  it('stops pausing once the limit has not lifted after several pauses, until a request succeeds', async () => {
    rateLimitSettings.maxPauses = 2;
    replies = [{status: 429}];
    const call = metric(1);
    await jest.advanceTimersByTimeAsync(60_000);
    expect(await call).toEqual(RATE_LIMITED);

    // Two pauses in a row and no success: the next call fails at once instead of waiting again
    const before = sentAt.length;
    const next = metric(2);
    await jest.advanceTimersByTimeAsync(10);
    expect(await next).toEqual(RATE_LIMITED);
    expect(sentAt.slice(before).every(at => at - sentAt[before] < 10)).toBe(true);
  });

  it('ends a pause when the key changes: waiting calls show the key-changed error and send nothing more', async () => {
    replies = [{status: 429}, {status: 200}];
    const waiting = metric(1);
    await jest.advanceTimersByTimeAsync(10);
    expect(keysSent).toEqual(['key-a']);

    (global as any).OfficeRuntime.storage.getItem.mockReturnValue('key-b');
    const otherKey = metric(2);
    await jest.advanceTimersByTimeAsync(10);

    expect(await waiting).toEqual([['Error: the API key changed while loading. Recalculate to load the data again.']]);
    // The new key doesn't wait for the old key's pause
    expect(await otherKey).toEqual([[7]]);
    expect(keysSent).toEqual(['key-a', 'key-b']);
  });

  it.each([
    ['removed', null, 'the API key changed'],
    ['replaced', 'key-b', 'the API key changed'],
  ])('sends nothing more with a key that was %s during a pause, with no other formula running', async (_label, saved, message) => {
    replies = [{status: 429}];
    // Six wait in the pause, four are queued behind them
    const calls = Array.from({length: 10}, (_, i) => metric(i));
    await jest.advanceTimersByTimeAsync(1_000);
    const before = keysSent.length;

    (global as any).OfficeRuntime.storage.getItem.mockReturnValue(saved);
    await jest.advanceTimersByTimeAsync(60_000);

    const cells = await Promise.all(calls);
    expect(keysSent).toHaveLength(before);
    expect(cells).toEqual(calls.map(() => [[expect.stringContaining(message)]]));
  });

  it('does not send queued calls with a removed key, with no pause and no other formula running', async () => {
    mock.fetch.mockImplementation((async (url: string) => {
      keysSent.push(new URL(url, 'http://localhost').searchParams.get('api_key') ?? '');
      await new Promise(resolve => setTimeout(resolve, 5_000));
      return reply(200);
    }) as any);
    const calls = Array.from({length: 10}, (_, i) => metric(i));
    await jest.advanceTimersByTimeAsync(1_000);
    expect(keysSent).toHaveLength(6);

    (global as any).OfficeRuntime.storage.getItem.mockReturnValue(null);
    await jest.advanceTimersByTimeAsync(20_000);

    await Promise.all(calls);
    expect(keysSent).toHaveLength(6);
  });

  // 500 ms: while the check that saw key-b is still recent; 3 s: after it
  it.each([500, 3_000])('drops a stale key that a storage read of %i ms brought back', async delay => {
    mock.fetch.mockImplementation((async (url: string) => {
      sentAt.push(Date.now() - t0);
      keysSent.push(new URL(url, 'http://localhost').searchParams.get('api_key') ?? '');
      return reply(429);
    }) as any);
    const getItem = (global as any).OfficeRuntime.storage.getItem;
    // This formula reads key-a before the change, but gets it only after key-b is in use
    getItem.mockImplementationOnce(() => new Promise(resolve => setTimeout(() => resolve('key-a'), delay)));
    const stale = metric('stale');
    getItem.mockReturnValue('key-b');
    metric('new');
    await jest.advanceTimersByTimeAsync(20_000);

    expect(await stale).toEqual([[expect.stringContaining('the API key changed')]]);
    expect(keysSent).not.toContain('key-a');
  });

  it('counts the age of a key check from its start, so a slow read does not extend it', async () => {
    mock.fetch.mockImplementation((async (url: string) => {
      keysSent.push(new URL(url, 'http://localhost').searchParams.get('api_key') ?? '');
      await new Promise(resolve => setTimeout(resolve, 500));
      return reply(200);
    }) as any);
    const getItem = (global as any).OfficeRuntime.storage.getItem;
    const calls = Array.from({length: 7}, (_, i) => metric(i));
    // The formulas have read key-a; the check before the first send reads it slowly
    getItem.mockImplementationOnce(() => new Promise(resolve => setTimeout(() => resolve('key-a'), 1_900)));
    await jest.advanceTimersByTimeAsync(1_000);
    getItem.mockReturnValue('key-b');
    await jest.advanceTimersByTimeAsync(5_000);

    expect(await calls[6]).toEqual([[expect.stringContaining('the API key changed')]]);
    // The seventh was queued until 2.4 s: 0.5 s after the slow read ended, but 2.4 s after it began
    expect(keysSent).toHaveLength(6);
  });

  it('gives up on a storage read that never answers, so calls keep going', async () => {
    replies = [{status: 429}, {status: 200}];
    const call = metric();
    await jest.advanceTimersByTimeAsync(1_000);

    (global as any).OfficeRuntime.storage.getItem.mockReturnValue(new Promise(() => {}));
    await jest.advanceTimersByTimeAsync(7_500 + 2_100);

    expect(await call).toEqual([[7]]);
  });

  it('keeps waiting requests going when the saved key cannot be read after a pause', async () => {
    replies = [{status: 429}, {status: 200}];
    const call = metric();
    await jest.advanceTimersByTimeAsync(1_000);

    (global as any).OfficeRuntime.storage.getItem.mockRejectedValue(new Error('storage'));
    await jest.advanceTimersByTimeAsync(10_000);

    expect(await call).toEqual([[7]]);
  });

  it('stops waiting when the request is aborted', async () => {
    replies = [{status: 429}];
    mock.fetch.mockImplementation((async (_url: string, init?: RequestInit) => {
      if (init?.signal?.aborted) throw new Error('aborted');
      sentAt.push(Date.now() - t0);
      return reply(429);
    }) as any);
    const controller = new AbortController();
    const settled = jest.fn();
    fetchWithSource('/x?', {signal: controller.signal}).catch(settled);
    await jest.advanceTimersByTimeAsync(1_000);

    controller.abort();
    await jest.advanceTimersByTimeAsync(10);

    expect(settled).toHaveBeenCalledTimes(1);
    expect(sentAt).toEqual([0]);
  });

  it('does not let a 429 to a request sent before the pause extend it', async () => {
    // The second request's 429 arrives 5 s later, during the pause the first one started
    let n = 0;
    mock.fetch.mockImplementation((async () => {
      sentAt.push(Date.now() - t0);
      n += 1;
      if (n === 2) await new Promise(resolve => setTimeout(resolve, 5_000));
      return reply(n <= 2 ? 429 : 200);
    }) as any);
    const calls = [metric(1), metric(2)];

    await jest.advanceTimersByTimeAsync(8_000);

    expect(await Promise.all(calls)).toEqual([[[7]], [[7]]]);
    expect(sentAt.slice(2).every(at => at >= 7_500 && at < 7_510)).toBe(true);
  });

  it('fails fast after the last pause even when Retry-After is readable', async () => {
    rateLimitSettings.maxPauses = 1;
    replies = [{status: 429, headers: {'retry-after': '30'}}];
    const first = metric(1);
    await jest.advanceTimersByTimeAsync(60_000);
    expect(await first).toEqual(RATE_LIMITED);

    const before = sentAt.length;
    const next = metric(2);
    // The client doesn't see Retry-After on a 429: its own waits before retrying stay under 3 s
    await jest.advanceTimersByTimeAsync(3_100);

    expect(await next).toEqual(RATE_LIMITED);
    expect(sentAt.length - before).toBe(3);
  });

  it("sends no retry with the old key when the key changes during the client's retry wait", async () => {
    clientSettings.retryDelay = 1_000;
    (Math.random as jest.Mock).mockReturnValue(0.99);
    replies = [{status: 500}, {status: 200}];
    const old = metric(1);
    await jest.advanceTimersByTimeAsync(500);

    (global as any).OfficeRuntime.storage.getItem.mockReturnValue('key-b');
    const otherKey = metric(2);
    await jest.advanceTimersByTimeAsync(1_000);

    expect(await old).toEqual([['Error: the API key changed while loading. Recalculate to load the data again.']]);
    expect(await otherKey).toEqual([[7]]);
    expect(keysSent).toEqual(['key-a', 'key-b']);
  });

  it("does not let a late success for an old key reset the new key's backoff", async () => {
    mock.fetch.mockImplementation((async (url: string) => {
      const key = new URL(url, 'http://localhost').searchParams.get('api_key');
      sentAt.push(Date.now() - t0);
      keysSent.push(key ?? '');
      if (key === 'key-a') {
        await new Promise(resolve => setTimeout(resolve, 5_000));
        return reply(200);
      }
      return reply(429);
    }) as any);
    const old = metric(1);
    await jest.advanceTimersByTimeAsync(1_000);
    (global as any).OfficeRuntime.storage.getItem.mockReturnValue('key-b');
    const call = metric(2);

    await jest.advanceTimersByTimeAsync(100_000);

    await old;
    expect(await call).toEqual(RATE_LIMITED);
    const sentB = sentAt.filter((_, i) => keysSent[i] === 'key-b');
    // 7.5 s, then 15 s: key A's success at 5 s didn't restart the backoff
    expect(sentB[2] - sentB[1]).toBeGreaterThanOrEqual(15_000);
  });

  it('still lets the client honour Retry-After on a 5xx', async () => {
    replies = [{status: 503, headers: {'retry-after': '10'}}, {status: 200}];
    const call = metric();

    await jest.advanceTimersByTimeAsync(9_990);
    expect(sentAt).toHaveLength(1);
    await jest.advanceTimersByTimeAsync(20);

    expect(await call).toEqual([[7]]);
    expect(sentAt[1]).toBeGreaterThanOrEqual(10_000);
  });

  it('sends a request once it has waited maxDelay, even if the pause runs longer', async () => {
    replies = [{status: 429, headers: {'retry-after': '30'}}, {status: 200}];
    const first = metric(1);
    await jest.advanceTimersByTimeAsync(10);
    // A request that starts waiting now may wait at most 5 s, though the pause has 30 s to go
    rateLimitSettings.maxDelay = 5_000;
    const second = metric(2);

    await jest.advanceTimersByTimeAsync(5_000);

    expect(await second).toEqual([[7]]);
    expect(sentAt[sentAt.length - 1]).toBeLessThan(5_100);
    await jest.advanceTimersByTimeAsync(30_000);
    expect(await first).toEqual([[7]]);
  });

  it('logs nothing while it waits', async () => {
    const spies = (['log', 'warn', 'error'] as const).map(level => jest.spyOn(console, level).mockImplementation(() => {}));
    replies = [{status: 429}, {status: 200}];
    const call = metric();
    await jest.advanceTimersByTimeAsync(8_000);

    expect(await call).toEqual([[7]]);
    spies.forEach(spy => expect(spy).not.toHaveBeenCalled());
  });
});
