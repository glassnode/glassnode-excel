# Contributing

## Contents

- [Build and test](#build-and-test)
- [Commit messages](#commit-messages)
- [Making a change](#making-a-change)
- [Changes that need advance notice](#changes-that-need-advance-notice)
- [Content security policy](#content-security-policy)
- [Releasing](#releasing)

Running the add-in locally in Excel (dev server, sideloading, debugging) is in
[DEVELOPMENT.md](DEVELOPMENT.md).

## Build and test

Node is the version in [`.nvmrc`](.nvmrc).

```bash
npm ci --ignore-scripts
npm run lint:check
npx prettier --check 'src/**/*.{ts,tsx}'
npm test
npm run build
npm run validate
```

CI runs the same checks, except `validate`, on every PR. `--ignore-scripts` stops packages
from running install scripts on your machine; pass it to `npm install` too.

## Commit messages

Follow [Conventional Commits](https://www.conventionalcommits.org/en/v1.0.0/):
`<type>(<optional scope>): <summary>`, e.g. `fix(metric): reject impossible dates`. Types:
`feat`, `fix`, `perf`, `refactor`, `docs`, `test`, `ci`, `chore`. A breaking change adds
`!` (`feat!: …`) or a `BREAKING CHANGE:` footer. The version bump: breaking major, `feat`
minor, any other change to what users get patch. The PR title follows the same format, and
the squash commit takes the PR title.

## Making a change

1. Open a PR against `main` and fill in the PR template. CI must pass.
2. Bump `ADDIN_VERSION` in [`src/version.ts`](src/version.ts) following semantic
   versioning. The task pane shows it. (`version` in `package.json` isn't used.)
3. Add an entry for that version at the top of [CHANGELOG.md](CHANGELOG.md), with
   security fixes under **Security**.
4. A code owner approves and merges.

Steps 2 and 3 apply to changes to what ships in the add-in; skip them for docs-, CI- and
tooling-only changes, and for changes only to development dependencies or the lockfile.
Several PRs can go into one release: each adds its line to the changelog's next version,
and the release PR sets the version and the date. On a Dependabot runtime PR, push steps 2
and 3 onto it before merging.

## Changes that need advance notice

Customers review what the add-in connects to and what it sends before they allow it. Today
it connects to:

- `api.glassnode.com`, for data;
- `cdn-msoffice.glassnode.com`, for its own files;
- `appsforoffice.microsoft.com`, for Microsoft's Office.js library;
- `res-1.cdn.office.net`, for Microsoft's Fabric stylesheet in the task pane.

Links the user can click (`studio.glassnode.com`, `glassnode.com`) aren't connections.

It sends Glassnode only the API key (as the `api_key` query parameter, over HTTPS) and the
arguments of its formulas, and it doesn't read workbook content. The key can't go in a header:
on Windows desktop, custom functions run in a runtime that allows only simple CORS requests, so
an API request must carry no custom headers.

A release that changes any of this needs **at least 15 days' notice** to customers:

- it adds a host the add-in connects to (in the code, `<AppDomains>` in `manifest.xml`, or
  a new script or font source);
- it changes what data the add-in sends, or where it sends it;
- it makes the add-in read workbook content, or asks for wider permissions in
  `manifest.xml`.

The notice is an **Upcoming** entry at the top of [CHANGELOG.md](CHANGELOG.md), merged to
`main` at least 15 days before the release is deployed. It says what changes, why, and the
earliest deploy date. A PR with such a change says so in its **Also** section and links
that entry. Removing a host or narrowing what is sent or read needs no notice.

## Content security policy

Each page (`src/taskpane/taskpane.html`, `src/functions/functions.html`,
`src/commands/commands.html`) starts its `<head>` with a `Content-Security-Policy` `<meta>`
tag, before any script: a policy in a `<meta>` tag covers only what loads after it.
`src/security.test.ts` holds the expected policy per page and checks the source and the
built pages. A new host the add-in connects to goes in the policy too, and needs notice
(above).

| Directive | Allows | Why |
| --- | --- | --- |
| `default-src 'self'` | the add-in's own host | anything not listed below, e.g. images |
| `script-src 'self' https://appsforoffice.microsoft.com` | our bundles; Office.js | Office.js loads its other scripts (Excel host files, strings, telemetry) from the same host. No inline scripts or `eval`. |
| `style-src 'self' 'unsafe-inline'` (+ `https://res-1.cdn.office.net` in the task pane) | our CSS; inline styles; Fabric CSS | the task pane uses `style` attributes, and Office.js's Excel scripts set inline styles ([office-js#1687](https://github.com/OfficeDev/office-js/issues/1687)). Inline CSS can't run code. |
| `font-src https://res-1.cdn.office.net` (task pane) | Fabric's Segoe UI fonts | `fabric.min.css` loads them from its own host |
| `connect-src 'self' https://appsforoffice.microsoft.com https://*.pipe.aria.microsoft.com` (+ `https://api.glassnode.com` on the functions page) | the API; Office.js's own requests and telemetry | only the functions page calls the API. `'self'` is the dev server's API proxy and hot reload in development. |
| `frame-src https://appsforoffice.microsoft.com` | Office.js's trust dialog | Excel on the web can open it in a hidden frame |
| `object-src 'none'`, `base-uri 'none'` | nothing | no plugins, no `<base>` tag |

The development build (`npm run build:dev`, `npm run dev-server`) adds
`wss://localhost:<port>`, the dev server's live-reload socket, to `connect-src`
(`webpack.config.js`). On Windows desktop, custom functions run `functions.js` without an
HTML page, so there the policy doesn't apply.

Test a change to a policy in Excel on Windows, Mac and the web, with the browser console
open: a blocked load shows a CSP error there. One `eval` error on the functions page is
expected: zod (used by the `glassnode-api` client) tests whether `new Function("")` is allowed,
and without it validates responses without compiled code.

## Releasing

No tag, no deploy: the CDN serves only a build of a `v<version>` tag on `main`.

0. If the release has a change that needs advance notice (see above), check that its
   **Upcoming** changelog entry was merged at least 15 days ago. If not, wait.
1. Merge the release PR (version and dated changelog heading). It turns the **Upcoming**
   entry, if any, into the release's section.
2. A code owner with the Maintain or Admin role tags the squash commit on `main` and pushes
   the tag. `v*` tags can't be moved or deleted afterwards, so a fix ships as a new version.
   ```bash
   git switch main && git pull
   git tag -a v<version> -m "v<version>" && git push origin v<version>
   ```
3. Build from a clean checkout of the tag, never from a working copy:
   ```bash
   git switch --detach v<version>
   npm ci --ignore-scripts
   npm run build && npm run validate
   cat dist/version.json   # the tag, and "dirty": false
   ```
4. Test that build in Excel (web and Windows) by sideloading it.
5. A Glassnode maintainer deploys `dist` to the CDN with
   `CDN_BUCKET_PATH="gs://<bucket>/msexcel" ./deploy.sh`. The bucket path isn't in the
   repo; maintainers have it. The script refuses a build that isn't a clean tag build
   (`dist/version.json`) or misses a page, a script or a file the manifest refers to (it
   doesn't parse the pages: step 4 tests them). It lists the folder first and stops with
   nothing changed if it can't. Then it uploads the new build over the live one
   (assets and scripts, then the pages, then `manifest.xml` and `version.json`), checks
   after each step that every file arrived with the right content (MD5), and only then
   removes the files the new build no longer has, so the folder is never emptied. If an
   upload or check fails it stops before removing anything, possibly with old and new files
   mixed: fix the cause and run it again. If removing fails part-way, running it again removes the rest.
   It touches only objects under `CDN_BUCKET_PATH`; run one deploy at a time. Pages cached
   before the deploy may still ask for a removed stylesheet for up to an hour, as before.
   The CDN caches for up to an hour. Afterwards
   `https://cdn-msoffice.glassnode.com/msexcel/version.json` shows the tag.
6. Create the GitHub Release for the tag, with the `CHANGELOG.md` section as its notes.
7. Only when `manifest.xml` changed: submit the new manifest in Microsoft Partner Center.
   Microsoft reviews it before users get it.
