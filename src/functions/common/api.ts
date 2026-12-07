import {GlassnodeAPI} from 'glassnode-api';
import {getApiUrl} from './utils';

/** Query parameter that tells the API this request comes from the add-in. */
const SOURCE_PARAM = 'source=excel-add-in';

/**
 * Client settings. Tests lower the delays; the add-in never changes these. `requestTimeout` is per
 * attempt (each retry gets its own), in ms.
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
 * fetch with a per-attempt time limit that also covers reading a successful response's body. The body is read here,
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
 * The client has no option for a `source` parameter, so it goes in here: every request URL gets
 * `source=excel-add-in` appended. Only the URL and the abort signal change: any headers and
 * redirect mode go to fetch as the client built them (with the key in the query, it sets none).
 * `fetch` is looked up on each call so a replaced global fetch is picked up.
 */
export function fetchWithSource(url: string | URL | Request, init?: RequestInit): Promise<Response> {
  if (typeof url !== 'string') {
    return timedFetch(url, init);
  }
  // The client builds `endpoint?query`, with an empty query when there are no parameters
  const separator = url.endsWith('?') ? '' : url.includes('?') ? '&' : '?';
  return timedFetch(url + separator + SOURCE_PARAM, init);
}

let client: GlassnodeAPI | null = null;
let clientKey: string | null = null;

/**
 * The client for this API key. The key goes in the `api_key` query parameter, not the X-Api-Key
 * header: on Windows desktop, Excel runs custom functions in a JavaScript-only runtime that
 * supports only simple CORS requests, and a custom header makes the request fail there with no
 * status. So the request must carry no headers at all. The client masks the key in its logs and
 * error messages.
 */
export function getClient(apiKey: string): GlassnodeAPI {
  if (client === null || clientKey !== apiKey) {
    client = new GlassnodeAPI({
      apiKey,
      apiKeyLocation: 'query',
      // Must be absolute: the dev proxy path is resolved against the page origin
      apiUrl: getApiUrl(),
      fetch: fetchWithSource,
      maxRetries: clientSettings.maxRetries,
      retryDelay: clientSettings.retryDelay,
    });
    clientKey = apiKey;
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

/** The key was changed or removed while this call waited or ran: its result is not shown. */
export class ApiKeyChangedError extends Error {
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
}

/** Drops all cached responses, the client and the key state. For tests. */
export function resetApi(): void {
  pending.clear();
  results.clear();
  client = null;
  clientKey = null;
  currentKey = null;
  generation = 0;
}
