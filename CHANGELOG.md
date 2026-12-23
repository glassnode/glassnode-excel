# Changelog

All notable changes to the Glassnode Excel add-in. The version is the one the task pane
shows (`src/version.ts`). Each release is tagged `v<version>` on `main`, and the CDN
serves the build of that tag. Security fixes are listed under **Security**.

A change to the hosts the add-in connects to, the data it sends, or what it reads from the
workbook is announced here as an **Upcoming** entry at least 15 days before it is deployed.

## 0.3.1 (2026-12-23)

### Changed

- A release no longer empties the add-in's CDN folder: `deploy.sh` uploads the new build
  before it removes the files the build no longer has, removes nothing if an upload fails,
  and refuses an incomplete build. It lists the folder before the first upload, so a listing
  problem stops it while the live files are untouched. It only touches files in the add-in's CDN folder.
  (Maintainers only; no change to the add-in.)
- A 429 (rate limit) now pauses every request, not only the one that got it, so a workbook
  with many formulas waits out the limit instead of each cell giving up within a few
  seconds. The pause follows the API's `Retry-After` or `x-rate-limit-reset` when Excel
  lets the add-in read it; otherwise it starts at 7.5-15 s and doubles, up to 30 s. A
  waiting request keeps its place among the 6 that run at once. A cell can wait through
  several pauses. Without timing from the API, that is long enough for a one-minute limit to
  lift, where three attempts alone were not. It still gives up in the end: after 6 pauses in
  a row with no successful response, the pauses stop and cells show the 429 error after three
  quick attempts, as in 0.3.0, until a request succeeds. Changing the API key ends the pause.
- A removed or replaced API key stops requests that are still waiting or queued, without
  another formula having to run: before sending, the add-in reads the saved key again if it
  last did so over a second ago. If the key can't be read, requests go on with the one they
  have.

### Security

- Each of the add-in's pages (task pane, functions, ribbon commands) sets a Content Security
  Policy. A page can load scripts only from the add-in's own host and Microsoft's Office.js
  host, can't run inline scripts or `eval`, and can connect only to the hosts it already uses
  (the functions page to `api.glassnode.com`; Office.js to Microsoft). It adds no host and
  changes nothing the add-in sends.
- The manifest keeps the `ReadWriteDocument` permission: Excel requires it for custom
  functions, which can return `#BUSY!` with less. The add-in still reads no workbook content.

## 0.3.0 (2026-12-17)

### Changed

- API calls go through the `glassnode-api` TypeScript client instead of axios. Failed
  requests (429, 5xx, network errors) are retried twice, and at most 6 requests run at once.
- Responses are cached in memory for 3 minutes (metrics) and 1 hour (assets); a failed
  request is never cached. The asset list is checked against the API's full asset shape, so
  a malformed list shows "Error: Invalid response format".
- `f=` other than `json` (e.g. `f=csv`) shows "Error: f must be json" instead of being sent.
  The add-in only reads JSON, so a CSV response already showed "No data available".
- A metric response that isn't valid JSON or isn't a list of data points shows "Error:
  Invalid response format" (before: "No data available", or "Invalid response format -
  Metric not supported"). Such a response is never cached.
- Each request attempt times out after 30 seconds where Excel's runtime supports cancelling
  requests (AbortController), so a stalled request can't hold up the other formulas. Without
  it, requests have no time limit, as before.
- A changed or removed API key drops cached responses the next time a formula runs. A formula
  still waiting or loading at that moment shows "the API key changed while loading" instead
  of its data; one that had already finished keeps its result.
- At most 500 responses are kept in memory.

### Security

- Runtime dependencies cut from axios, axios-cache-interceptor and their dependencies to the
  `glassnode-api` client (Glassnode's own, published with npm provenance) and zod. The client
  masks the key in its errors and logs.
- The API key is sent as the `api_key` query parameter again, as in 0.1.2, instead of the
  `X-Api-Key` header that 0.2.0 introduced. On Windows desktop, Excel runs custom functions in
  a runtime that allows only simple CORS requests, so with the header every formula failed
  with "HTTP error! status: unknown" (0.2.0 was rolled back to 0.1.2). Requests to the API are
  now plain GETs with no headers set by the add-in. The key is in the request URL, sent only to
  `api.glassnode.com` over HTTPS; the add-in never logs it, but servers and proxies on the way
  may log URLs.

## 0.2.0 (2026-11-27)

### Security

- The API key is sent in the `X-Api-Key` header instead of the `api_key` query parameter,
  so it no longer appears in request URLs, proxy logs or browser history.
- The settings field masks the key, and the saved key is never shown again (only its last
  four characters). A new **Remove API Key** button deletes it from the add-in's storage.
- Failed requests log only the error code, status and message, never the request with
  the key.
- A formula can no longer set `api_key` as a parameter, and metric paths may only contain
  letters, digits, `_` and `-`. A shared workbook can't send the key to other API
  endpoints.
- axios is upgraded from 1.11.0 to 1.21.1 and axios-cache-interceptor from 1.8.0 to
  1.13.0, fixing known vulnerabilities (high severity in axios and its form-data
  dependency). core-js is updated to 3.51.0.

- Formula calls are logged without parameter values, so a mistyped `api_key=...` never
  reaches the console.
- `pick` and object columns read only the object's own keys, never inherited ones such as
  `constructor`.

### Changed

- `METRIC` rejects `a`, `s`, `u`, `source` and `metric` as `key=value` parameters, since
  its own arguments set them. `i` (resolution) can still be set. A parameter value may now
  contain `=`.
- Dates that don't exist (such as `2024-13-01`, which used to be read as a 1905 date) and
  serial numbers outside Excel's range return the invalid-date error. An end date of
  1970-01-01 is no longer ignored.
- `ASSETS` returns an error unless `limit` is a whole number of 0 or more.
- Objects and arrays from the API are written to cells as text, and empty values as empty
  cells.
- Cached responses are cleared when the API key changes, so data fetched with one key is
  never shown under another.
- Build and development dependencies updated.
- The build writes `version.json` with the version, commit and tag, so the CDN shows which
  build it serves.

### Development

- Install with `npm ci --ignore-scripts`. Node.js 26.13.1 (`.nvmrc`). The unused
  `request` package is removed.
- Dependabot proposes weekly dependency updates. Pull requests use a template with a
  security-review line.

## 0.1.2 and earlier

Not recorded.
