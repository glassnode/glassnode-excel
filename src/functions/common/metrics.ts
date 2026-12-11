/* global console */

import {cached, cachePrefixFor, forgetApiKey, getClient, isCurrentPrefix} from './api';
import {
  API_KEY_CHANGED_ERROR,
  API_KEY_MISSING_ERROR,
  API_KEY_STORAGE_ERROR,
  buildCacheId,
  buildHeaders,
  describeError,
  errorMessage,
  getApiKey,
  InvalidResponseError,
} from './utils';

import {dateToUnixSeconds, unixSecondsToYyyyMmDd} from './dateUtils';

// Parameters a formula may not set: the client adds api_key from the saved key, and
// a, s, u and source come from METRIC's own arguments. i (resolution) stays settable.
const RESERVED_PARAMS = new Set(['api_key', 'a', 's', 'u', 'source', 'metric']);
const METRIC_SEGMENT = /^[A-Za-z0-9_-]+$/;

type ObjectResponseItem = {t: number; o: Record<string, unknown>};
type ValueResponseItem = {t: number; v: unknown};
type ResponseItem = ObjectResponseItem | ValueResponseItem;

/**
 * The rows of a metric response, or InvalidResponseError. Runs inside the cached request, so a
 * malformed response is never cached. An empty list is valid (no data in the range).
 */
// Largest timestamp (seconds) a Date can hold
const MAX_TIMESTAMP = 8.64e12;

type Row = Record<string, unknown>;
const isValueRow = (item: Row) => 'v' in item;
const isObjectRow = (item: Row) => typeof item.o === 'object' && item.o !== null && !Array.isArray(item.o);

function toRows(data: unknown): ResponseItem[] {
  if (!Array.isArray(data)) throw new InvalidResponseError();
  // Every row has the same shape as the first: all values (v) or all objects (o)
  let shape: ((item: Row) => boolean) | null = null;
  for (const item of data as unknown[]) {
    if (typeof item !== 'object' || item === null) throw new InvalidResponseError();
    const row = item as Row;
    if (typeof row.t !== 'number' || !Number.isFinite(row.t) || Math.abs(row.t) > MAX_TIMESTAMP) throw new InvalidResponseError();
    shape ??= isValueRow(row) ? isValueRow : isObjectRow;
    if (!shape(row)) throw new InvalidResponseError();
  }
  return data as ResponseItem[];
}

/** An API value as a cell value: numbers, strings and booleans as they are, anything else as text. */
function toCell(value: unknown): unknown {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number' || typeof value === 'string' || typeof value === 'boolean') return value;
  return JSON.stringify(value);
}

/** A key of the object itself, never an inherited one such as constructor or __proto__. */
function ownValue(o: Record<string, unknown> | undefined, key: string): unknown {
  return o && Object.prototype.hasOwnProperty.call(o, key) ? o[key] : undefined;
}

export async function METRIC(
  asset: string,
  metric: string,
  startDate: Date,
  endDate: Date | null = null,
  parameter1: string | null = null,
  parameter2: string | null = null,
  parameter3: string | null = null,
  parameter4: string | null = null,
  pick: string | null = null,
): Promise<string[][]> {
  try {
    // Get API key from settings
    let apiKey: string | null;
    try {
      apiKey = await getApiKey();
    } catch (error) {
      // Only the error's name: a storage error could quote the stored value, the key
      console.error('Error reading API key from storage', error instanceof Error ? error.name : typeof error);
      return [[API_KEY_STORAGE_ERROR]];
    }
    if (!apiKey) {
      console.log('API key not found');
      forgetApiKey();
      return [[API_KEY_MISSING_ERROR]];
    }

    if (metric.includes('?') || metric.includes('#')) {
      return [['Error: the metric path cannot contain "?" or "#"; pass parameters as key=value arguments']];
    }

    // Only plain path segments (letters, digits, "_" and "-"): this blocks "..", ".", "%2e" and "\"
    // so a formula cannot point the request, and the API key with it, at another endpoint.
    const segments = metric.replace(/^\//, '').split('/');
    if (!segments.every(segment => METRIC_SEGMENT.test(segment))) {
      return [['Error: Invalid path, make sure to use API endpoint notation like /addresses/active_count']];
    }

    // Convert provided Date objects to unix timestamps (seconds)
    const startTimestamp = dateToUnixSeconds(startDate);
    const endTimestamp = endDate != null ? dateToUnixSeconds(endDate) : null;

    // Build URL parameters
    const params = {
      a: asset,
      i: '24h',
      s: startTimestamp.toString(),
    };

    if (endTimestamp !== null) {
      params['u'] = endTimestamp.toString();
    }

    // Process optional parameters
    const optionalParams = [parameter1, parameter2, parameter3, parameter4].filter(Boolean);

    for (const param of optionalParams) {
      if (param && typeof param === 'string') {
        // Split on the first "=" only, so a value may itself contain "="
        const eq = param.indexOf('=');
        const key = eq === -1 ? param.trim() : param.slice(0, eq).trim();
        const value = eq === -1 ? '' : param.slice(eq + 1).trim();
        const reserved = key.toLowerCase();
        if (reserved === 'api_key') {
          return [['Error: api_key cannot be passed as a parameter; set your API key in the task pane']];
        }
        if (RESERVED_PARAMS.has(reserved)) {
          return [[`Error: ${key} cannot be passed as a parameter; use METRIC's own arguments`]];
        }
        if (reserved === 'f') {
          // The add-in only reads JSON, which the client always asks for. A fixed message: the
          // value is never echoed into the cell or the log.
          if (value.toLowerCase() !== 'json') return [['Error: f must be json; the add-in only reads JSON']];
          continue;
        }
        if (key && value) {
          params[key] = value;
        } else {
          // Never log the text: it may be something the user didn't mean to share
          console.warn('Invalid parameter format, expected key=value');
        }
      }
    }

    // The same path with or without its leading "/" is the same request and shares one entry
    const path = '/' + segments.join('/');
    const prefix = cachePrefixFor(apiKey);
    const cacheId = prefix + buildCacheId(params, path);
    const rawRows = await cached(cacheId, 3 * 60 * 1000 /* 3 min */, async () => toRows(await getClient(apiKey).callMetric<unknown>(path, params)));
    // The key was changed or removed while loading: don't show the old key's data
    if (!isCurrentPrefix(prefix)) {
      return [[API_KEY_CHANGED_ERROR]];
    }

    // If endDate is not provided and no pick is requested, limit to the first data point
    const rows: ResponseItem[] = endTimestamp == null ? rawRows.slice(0, 1) : rawRows;

    if (rows.length === 0) {
      return [['No data available']];
    }

    // toRows guarantees each row has v or o
    const responseType: 'value' | 'object' = 'v' in rows[0] ? 'value' : 'object';

    if (responseType === 'value') {
      const valueData = rows as ValueResponseItem[];
      if (valueData.length === 1) {
        return [[toCell(valueData[0].v)]] as unknown as string[][];
      }
      // Return table format with headers
      const headers = ['Date', metric];

      const dataRows = valueData.map(item => [unixSecondsToYyyyMmDd(item.t), toCell(item.v)]);

      return [headers, ...dataRows] as unknown as string[][];
    }

    if (responseType === 'object') {
      const objectData = rows as ObjectResponseItem[];
      if (pick !== null) {
        const multi = objectData.length > 1;
        if (!multi) {
          // Single data point: return just the picked value
          const only = objectData[0];
          return [[toCell(ownValue(only.o, pick))]] as unknown as string[][];
        }

        // Multiple data points: return Date + picked column
        const headers = ['Date', `${metric}.${pick}`];
        const dataRows = objectData.map(item => [unixSecondsToYyyyMmDd(item.t), toCell(ownValue(item.o, pick))]);
        return [headers, ...dataRows] as unknown as string[][];
      }

      // Return table format with headers
      const {headers, keys} = buildHeaders(objectData, metric);
      const dataRows = objectData.map(item => [unixSecondsToYyyyMmDd(item.t), ...keys.map(k => toCell(ownValue(item.o, k)))]);
      return [headers, ...dataRows] as unknown as string[][];
    }
  } catch (error) {
    console.error('Error in METRIC function:', describeError(error));

    return [[errorMessage(error)]];
  }
}
