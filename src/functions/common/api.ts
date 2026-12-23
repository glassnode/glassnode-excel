import {GlassnodeAbortError, GlassnodeAPI} from 'glassnode-api';
import {getApiKey, getApiUrl} from './utils';

/** Query parameter that tells the API this request comes from the add-in. */
const SOURCE_PARAM = 'source=excel-add-in';

/**
 * Client settings. Tests lower the delays; the add-in never changes these. `requestTimeout` is per
 * send (each retry, and each resend after a 429, gets its own), in ms.
 */
export const clientSettings = {maxRetries: 2, retryDelay: 1000, requestTimeout: 30_000};

/** At most this many responses stay cached; the oldest finished ones are dropped first. */
const MAX_CACHE_ENTRIES = 500;

/** At most this many API requests (retries included) run at the same time. */
const MAX_CONCURRENT_CALLS = 6;

/** The rejection a timed-out attempt ends with. The client recognises a TimeoutError by its name. */
function timeoutError(): Error {
  return Object.assign(new Error('The request timed out'), {name: 'TimeoutError'});
}

/**
 * fetch with a per-send time limit that also covers reading a successful response's body. The body is read here,
 * inside the limit, so a server that sends headers and then stalls ends as a TimeoutError: the
 * client reports a network error and retries it, instead of reading it as malformed JSON. A
 * malformed body still fails later, in json(), and isn't retried. Built on AbortController and
 * setTimeout rather than AbortSignal.timeout(), which older Mac webviews lack. Without
 * AbortController the request runs without a time limit, as every request did with axios: racing
 * a fetch that can't be cancelled would let retries exceed the 6-request limit. An abort from the
 * client's own signal is passed on.
 */
async function timedFetch(input: string | URL | Request, init?: RequestInit): Promise<Response> {
  if (typeof AbortController === 'undefined') {
    return globalThis.fetch(input, init);
  }
  const controller = new AbortController();
  const outer = init?.signal;
  if (outer) {
    if (outer.aborted) controller.abort(outer.reason);
    else outer.addEventListener('abort', () => controller.abort(outer.reason), {once: true});
  }
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timedOut = new Promise<never>((_resolve, reject) => {
    timer = setTimeout(() => {
      const error = timeoutError();
      controller.abort(error);
      reject(error);
    }, clientSettings.requestTimeout);
  });
  try {
    const response = await Promise.race([globalThis.fetch(input, {...init, signal: controller.signal}), timedOut]);
    // A failed response keeps its status even if its body stalls: the cell message needs only
    // the status, so its body isn't read, and its download is stopped so it can't run on
    // alongside a retry
    if (!response.ok) controller.abort();
    const text = response.ok ? await Promise.race([response.text(), timedOut]) : '';
    // Only the fields the client reads: status, ok, statusText, headers and json()
    return {
      ok: response.ok,
      status: response.status,
      statusText: response.statusText,
      headers: response.headers,
      url: response.url,
      json: async () => JSON.parse(text),
      text: async () => text,
    } as unknown as Response;
  } finally {
    clearTimeout(timer);
  }
}

/**
 * After a 429 every request waits until the pause ends, so the whole workbook backs off together
 * instead of each call retrying on its own within a few seconds. The pause is the server's
 * Retry-After (or x-rate-limit-reset), when the response lets the add-in read it, between 1 s and
 * `maxDelay`. Otherwise it is exponential backoff with jitter: half to all of `baseDelay`, doubling
 * with each pause in a row, up to `maxDelay`. After `maxPauses` pauses in a row with no successful
 * response the limit isn't lifting (for example a used-up quota): requests stop waiting and fail as
 * before, until a request succeeds or the key changes. Tests lower the delays.
 *
 * A request that gets a 429 during a pause is sent again when the pause ends, up to `maxResends`
 * times per client attempt. Without server timing, the client's three attempts alone can end before
 * a 60 s limit window does. The bound stops one request that always gets a 429 from pausing the others forever.
 */
export const rateLimitSettings = {baseDelay: 15_000, maxDelay: 30_000, maxPauses: 6, maxResends: 2};

let pausedUntil = 0;
/** Pauses in a row with no successful response in between. */
let pauseCount = 0;
/** Bumped by each new pause, so a 429 to a request sent before it doesn't start another. */
let pauseEpoch = 0;
const wakeups = new Set<() => void>();

/** Seconds from a header, or undefined when it is absent or not a number. */
function headerSeconds(headers: Headers | undefined, name: string): number | undefined {
  const raw = headers?.get?.(name);
  if (!raw) return undefined;
  const seconds = Number(raw);
  if (Number.isFinite(seconds) && seconds >= 0) return seconds * 1000;
  if (name === 'retry-after') {
    const date = Date.parse(raw);
    if (!Number.isNaN(date)) return Math.max(0, date - Date.now());
  }
  return undefined;
}

function pauseLength(headers: Headers | undefined): number {
  const {baseDelay, maxDelay} = rateLimitSettings;
  const server = headerSeconds(headers, 'retry-after') ?? headerSeconds(headers, 'x-rate-limit-reset');
  if (server !== undefined) return Math.min(Math.max(server, 1000), maxDelay);
  const delay = Math.min(baseDelay * 2 ** (pauseCount - 1), maxDelay);
  return Math.round(delay / 2 + (Math.random() * delay) / 2);
}

/** Resolves at `until`, or earlier when a key change ends the pause or `signal` aborts. */
function sleepUntil(until: number, signal?: AbortSignal | null): Promise<void> {
  return new Promise<void>(resolve => {
    const wake = () => {
      clearTimeout(timer);
      wakeups.delete(wake);
      signal?.removeEventListener('abort', wake);
      resolve();
    };
    const timer = setTimeout(wake, Math.max(0, until - Date.now()));
    wakeups.add(wake);
    signal?.addEventListener('abort', wake);
  });
}

/**
 * Before a send, the saved key is read again if the last such read started more than `maxAge` ago or
 * was for an earlier key. A read that takes longer than `timeout` is given up. In ms.
 */
const KEY_CHECK = {maxAge: 1_000, timeout: 2_000};

/** When the last finished read started, and the key generation it was for. */
let keyCheckedAt = -Infinity;
let keyCheckedGeneration = -1;
/** The read in progress, shared by every request that needs one. */
let keyCheck: Promise<void> | null = null;

/**
 * Reads the saved key again. Saving or removing a key in the task pane doesn't reach the calls
 * already waiting, queued or retrying here, and those can take minutes. If the key is no longer the
 * current one, this starts a new generation, so none of them sends the old key. If storage fails or
 * doesn't answer in time, that says nothing about the key, and requests go on with the current one.
 */
function checkKey(): Promise<void> {
  if (keyCheck) return keyCheck;
  const startGeneration = generation;
  const startedAt = Date.now();
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timedOut = new Promise<undefined>(resolve => {
    timer = setTimeout(() => resolve(undefined), KEY_CHECK.timeout);
  });
  const check = (async () => {
    // undefined: not known
    const saved = await Promise.race([getApiKey().catch(() => undefined), timedOut]);
    clearTimeout(timer);
    if (keyCheck !== check) return; // resetApi() ran meanwhile
    keyCheck = null;
    keyCheckedAt = startedAt;
    keyCheckedGeneration = startGeneration;
    if (saved === undefined || startGeneration !== generation || currentKey === null || saved === currentKey) return;
    if (saved) cachePrefixFor(saved);
    else forgetApiKey();
  })();
  keyCheck = check;
  return check;
}

function noteResponse(response: Response, sentEpoch: number): void {
  if (response.status === 429) {
    // A pause that started after this request was sent already covers it
    if (sentEpoch !== pauseEpoch || pauseCount >= rateLimitSettings.maxPauses) return;
    pauseCount += 1;
    pauseEpoch += 1;
    pausedUntil = Math.max(pausedUntil, Date.now() + pauseLength(response.headers));
  } else if (response.ok) {
    pauseCount = 0;
  }
}

/** Ends any pause: the rate limit belongs to the key, so a new key starts afresh. */
function resetRateLimit(): void {
  pausedUntil = 0;
  pauseCount = 0;
  pauseEpoch += 1;
  Array.from(wakeups).forEach(wake => wake());
}

/**
 * The client has no option for a `source` parameter, so it goes in here: every request URL gets
 * `source=excel-add-in` appended. Only the URL and the abort signal change: any headers and
 * redirect mode go to fetch as the client built them (with the key in the query, it sets none).
 * `fetch` is looked up on each call so a replaced global fetch is picked up.
 *
 * Each send first waits out a rate-limit pause, if one is running, for at most `maxDelay`.
 * `owner` is the key generation of the client that sends it: once the key has changed, the
 * request isn't sent (a retry would carry the old key) and its response doesn't touch the pause.
 */
export async function fetchWithSource(url: string | URL | Request, init?: RequestInit, owner = generation): Promise<Response> {
  let target = url;
  if (typeof url === 'string') {
    // The client builds `endpoint?query`, with an empty query when there are no parameters
    const separator = url.endsWith('?') ? '' : url.includes('?') ? '&' : '?';
    target = url + separator + SOURCE_PARAM;
  }
  for (let resends = 0; ; resends += 1) {
    const deadline = Date.now() + rateLimitSettings.maxDelay;
    // Checked again after each wait, right before sending: another response may have started a
    // pause, or the key may have changed. An aborted request stops waiting; timedFetch rejects it.
    // A read this request has just waited for counts even if it was slow, so this can't loop on
    // slow storage; one that started under an earlier key doesn't count.
    let justChecked = false;
    while (owner === generation && !init?.signal?.aborted) {
      const until = Math.min(pausedUntil, deadline);
      const checked = keyCheckedGeneration === owner && (justChecked || Date.now() - keyCheckedAt < KEY_CHECK.maxAge);
      if (Date.now() < until) {
        await sleepUntil(until, init?.signal);
        justChecked = false;
      } else if (currentKey !== null && !checked) {
        await checkKey();
        justChecked = true;
      } else {
        break;
      }
    }
    // The client passes this error on without retrying it, so the call frees its slot
    if (owner !== generation) throw new ApiKeyChangedError();
    const sentEpoch = pauseEpoch;
    const response = await timedFetch(target, init);
    if (owner === generation) noteResponse(response, sentEpoch);
    if (response.status !== 429) return response;
    const pausing = owner === generation && Date.now() < pausedUntil;
    if (!pausing || resends >= rateLimitSettings.maxResends) return withoutRetryAfter(response);
  }
}

/**
 * The response without its Retry-After header. On a 429 the pause above does the waiting, so the
 * client's own wait before its retry stays short (at most 1-2 s) and a call fails fast once the
 * pauses stop. Other statuses keep the header: the client still honours it on a 5xx.
 */
function withoutRetryAfter(response: Response): Response {
  return {
    ok: response.ok,
    status: response.status,
    statusText: response.statusText,
    url: response.url,
    headers: {get: (name: string) => (name.toLowerCase() === 'retry-after' ? null : (response.headers?.get?.(name) ?? null))},
    json: () => response.json(),
    text: () => response.text(),
  } as unknown as Response;
}

let client: GlassnodeAPI | null = null;
let clientKey: string | null = null;
let clientGeneration = -1;

/**
 * The client for this API key. The key goes in the `api_key` query parameter, not the X-Api-Key
 * header: on Windows desktop, Excel runs custom functions in a JavaScript-only runtime that
 * supports only simple CORS requests, and a custom header makes the request fail there with no
 * status. So the request must carry no headers at all. The client masks the key in its logs and
 * error messages.
 */
export function getClient(apiKey: string): GlassnodeAPI {
  // A new generation gets a new client even for the same key (A, then B, then A again), since
  // the client's requests carry the generation they belong to. Called from a cached() load,
  // which runs only while its key's generation is current.
  if (client === null || clientKey !== apiKey || clientGeneration !== generation) {
    const owner = generation;
    client = new GlassnodeAPI({
      apiKey,
      apiKeyLocation: 'query',
      // Must be absolute: the dev proxy path is resolved against the page origin
      apiUrl: getApiUrl(),
      fetch: (url, init) => fetchWithSource(url, init, owner),
      maxRetries: clientSettings.maxRetries,
      retryDelay: clientSettings.retryDelay,
    });
    clientKey = apiKey;
    clientGeneration = owner;
  }
  return client;
}

// --- limiter: waits for a free slot, so retry waits inside a call keep their slot ---
let running = 0;
const waiting: Array<() => void> = [];

async function limited<T>(task: () => Promise<T>): Promise<T> {
  if (running >= MAX_CONCURRENT_CALLS) {
    await new Promise<void>(resolve => waiting.push(resolve));
  } else {
    running += 1;
  }
  try {
    return await task();
  } finally {
    // Hand the slot straight to the next waiter, or free it
    const next = waiting.shift();
    if (next) {
      next();
    } else {
      running -= 1;
    }
  }
}

// --- cache: in memory only (localStorage is unreliable in Excel for Windows) ---
// Requests in flight and finished responses are kept apart: concurrent calls share a pending
// request, and only finished responses count towards MAX_CACHE_ENTRIES and expire.
const pending = new Map<string, Promise<unknown>>();
const results = new Map<string, {value: unknown; expires: number}>();

/**
 * The key was changed or removed while this call waited or ran: its result is not shown. A
 * GlassnodeAbortError, so the client passes it on unchanged instead of retrying it.
 */
export class ApiKeyChangedError extends GlassnodeAbortError {
  constructor() {
    super('The API key changed while the request was running');
    this.name = 'ApiKeyChangedError';
  }
}

/** Drops expired responses, then the oldest ones beyond MAX_CACHE_ENTRIES. */
function prune(): void {
  const now = Date.now();
  // Map keeps insertion order, so the first entries are the oldest
  let excess = results.size - MAX_CACHE_ENTRIES;
  results.forEach((result, id) => {
    if (result.expires <= now || excess > 0) {
      results.delete(id);
      excess -= 1;
    }
  });
}

/**
 * Runs `load` through the limiter and keeps its result for `ttl` ms. Concurrent calls with the
 * same id share one request. A failed request is never kept. If the key changes while the call
 * waits for a slot, it fails with ApiKeyChangedError instead of starting. Call it in the same
 * synchronous step as cachePrefixFor, so the generation it checks is the one in `id`.
 */
export function cached<T>(id: string, ttl: number, load: () => Promise<T>): Promise<T> {
  const hit = results.get(id);
  if (hit && hit.expires > Date.now()) {
    return Promise.resolve(hit.value as T);
  }
  const shared = pending.get(id);
  if (shared) {
    return shared as Promise<T>;
  }
  const startGeneration = generation;
  const guarded = () => (generation === startGeneration ? load() : Promise.reject(new ApiKeyChangedError()));
  const promise: Promise<T> = limited(guarded).then(
    value => {
      // Not kept if the key changed meanwhile: the caches were cleared for the new key
      if (pending.get(id) === promise) {
        pending.delete(id);
        results.delete(id);
        results.set(id, {value, expires: Date.now() + ttl});
        prune();
      }
      return value;
    },
    error => {
      if (pending.get(id) === promise) pending.delete(id);
      throw error;
    },
  );
  pending.set(id, promise);
  return promise;
}

// Cached responses belong to the API key they were fetched with. Each key change starts a new
// cache generation: IDs carry the generation, so a request still in flight under the old key
// writes where nothing reads, and the old entries are cleared.
let currentKey: string | null = null;
let generation = 0;

/**
 * Returns the cache ID prefix for this key, starting a new generation if the key changed.
 * Synchronous on purpose: no other call can change the generation between this and cached().
 */
export function cachePrefixFor(apiKey: string): string {
  const changed = currentKey !== null && currentKey !== apiKey;
  if (changed) {
    generation += 1;
    pending.clear();
    results.clear();
    resetRateLimit();
  }
  currentKey = apiKey;
  return `g${generation}:`;
}

/** Whether a prefix from cachePrefixFor still belongs to the current key. */
export function isCurrentPrefix(prefix: string): boolean {
  return prefix === `g${generation}:`;
}

/**
 * Called when no key is saved (it was removed): drops the cache and the client, and starts a new
 * generation so calls still waiting or running under the removed key show no result.
 */
export function forgetApiKey(): void {
  if (currentKey === null && client === null && pending.size === 0 && results.size === 0) return;
  generation += 1;
  pending.clear();
  results.clear();
  client = null;
  clientKey = null;
  currentKey = null;
  resetRateLimit();
}

/** Drops all cached responses, the client and the key state. For tests. */
export function resetApi(): void {
  pending.clear();
  results.clear();
  client = null;
  clientKey = null;
  currentKey = null;
  generation = 0;
  keyCheckedAt = -Infinity;
  keyCheckedGeneration = -1;
  keyCheck = null;
  resetRateLimit();
}
