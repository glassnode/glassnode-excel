# `glassnode-excel`: agent instructions

Read [CONTRIBUTING.md](CONTRIBUTING.md) first: commands, commit format, the change and
release steps live there; running the add-in in Excel is in [DEVELOPMENT.md](DEVELOPMENT.md).
Before opening a PR, run the checks in its "Build and test" section and fill in the PR
template, including its security-review line. Never approve or merge your own PR: a code
owner approves and merges it.

## Releases

- Every release bumps `ADDIN_VERSION` in `src/version.ts` and adds its entry to
  [CHANGELOG.md](CHANGELOG.md), with security fixes under **Security**. A PR that changes
  what users get adds its line to the changelog's next version.
- No tag, no deploy: the CDN serves only a build of a `v<version>` tag on `main`, built
  from a clean checkout of that tag (CONTRIBUTING.md → Releasing).
- 15 days' notice: a change that adds a host the add-in connects to, changes what it sends,
  or makes it read workbook content or ask for wider permissions needs an **Upcoming**
  changelog entry merged at least 15 days before the deploy (CONTRIBUTING.md → Changes
  that need advance notice). Flag such a change in the PR's **Also** section.

## Don't

- Run `deploy.sh` or write to the CDN bucket: a human deploys.
- Change `<Version>`, `<AppDomains>`, the hosts or the permissions in `manifest.xml`
  without a discussion first. `ReadWriteDocument` stays: custom functions require it.
- Load a script, stylesheet or font from, or connect to, a host that isn't in the page's
  `Content-Security-Policy` (CONTRIBUTING.md → Content security policy); adding one there
  needs notice like any new host.
- Put the API key anywhere but the `api_key` query parameter of requests to the API: not in
  a log line, an error message or the task pane, and never log a request URL.
- Add a header to API requests, `X-Api-Key` included: on Windows desktop, custom functions
  run in a runtime that allows only simple CORS requests, and the request fails with no
  status. Excel on the web doesn't show this; test on Windows.
- Add a runtime dependency (it ships to every user) without a discussion first.
