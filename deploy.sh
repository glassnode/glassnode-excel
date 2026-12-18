#!/bin/bash
# Deploys ./dist to the add-in's CDN folder. A maintainer runs it after building and
# testing a release tag (CONTRIBUTING.md -> Releasing).
#
# The bucket path is not committed: set CDN_BUCKET_PATH to it, e.g.
#   CDN_BUCKET_PATH="gs://<bucket>/msexcel" ./deploy.sh
#
# The new build is uploaded first and only then are the files that are no longer part of
# it removed, so the folder always holds a complete build. Uploads go in three steps so a
# page never refers to a file that isn't there yet: assets and scripts, then the HTML pages
# and functions.json, then manifest.xml and version.json. If any step fails, the script
# stops before removing anything. It only ever touches objects under CDN_BUCKET_PATH/.
# src/deploy.test.ts runs it against a stub gsutil and a local directory.
set -euo pipefail

: "${CDN_BUCKET_PATH:?Set CDN_BUCKET_PATH to the CDN folder, e.g. gs://<bucket>/msexcel}"
# Drop trailing slashes, then accept only gs://<bucket>/<folder>[/<folder>...] with no
# empty, "." or ".." segment and no wildcard, so the prefix can't be the bucket root or
# match a sibling folder.
BUCKET_PATH="$CDN_BUCKET_PATH"
while [ "${BUCKET_PATH%/}" != "$BUCKET_PATH" ]; do BUCKET_PATH="${BUCKET_PATH%/}"; done
if ! [[ "$BUCKET_PATH" =~ ^gs://[a-z0-9][a-z0-9._-]*(/[A-Za-z0-9._-]+)+$ ]] \
  || [[ "$BUCKET_PATH" =~ /\.\.?(/|$) ]]; then
  echo "CDN_BUCKET_PATH must look like gs://<bucket>/<folder>" >&2; exit 1
fi
PREFIX="${BUCKET_PATH}/"

# No tag, no deploy: only a clean build of a release tag goes out.
if [ ! -f dist/version.json ]; then
  echo "dist/version.json is missing: build first (npm run build)" >&2; exit 1
fi
if ! grep -Eq '"tag": *"v[0-9]' dist/version.json || grep -Eq '"dirty": *true' dist/version.json; then
  echo "dist is not a clean build of a release tag:" >&2
  cat dist/version.json >&2
  exit 1
fi

WORK="$(mktemp -d)"
trap 'rm -rf "$WORK"' EXIT

# Files of the new build, relative to dist/, sorted.
(cd dist && find . -type f | sed 's|^\./||') | LC_ALL=C sort > "$WORK/local"

# Upload order: everything a page loads, then the pages, then what points at the pages.
: > "$WORK/assets"; : > "$WORK/pages"; : > "$WORK/entry"
while IFS= read -r rel; do
  case "$rel" in
    version.json|manifest.xml) echo "$rel" >> "$WORK/entry" ;;
    *.html|functions.json) echo "$rel" >> "$WORK/pages" ;;
    *) echo "$rel" >> "$WORK/assets" ;;
  esac
done < "$WORK/local"

upload() {
  local rel
  while IFS= read -r rel; do
    if [ "$rel" = "functions.js" ]; then
      # Don't cache functions.js: set the header on upload so it is never served without it.
      gsutil -h "Cache-Control:no-cache, max-age=0" cp "dist/$rel" "${PREFIX}${rel}"
    else
      gsutil cp "dist/$rel" "${PREFIX}${rel}"
    fi
  done < "$1"
}

# Step 1: Upload the new build over the current one
echo "Uploading contents of ./dist to $BUCKET_PATH..."
upload "$WORK/assets"
upload "$WORK/pages"
upload "$WORK/entry"

# Don't cache functions.js (already set on upload; kept so the header is always checked in)
gsutil setmeta -h "Cache-Control:no-cache, max-age=0" "${PREFIX}functions.js"

# Step 2: Remove the files that are no longer part of the build
echo "Removing files in $BUCKET_PATH that are not in this build..."
if ! gsutil ls "${PREFIX}**" > "$WORK/remote" 2> "$WORK/ls.err"; then
  # gsutil fails when nothing matches; that only happens if the upload left nothing.
  cat "$WORK/ls.err" >&2
  echo "Could not list $BUCKET_PATH; nothing was removed." >&2
  exit 1
fi
: > "$WORK/remote.rel"
while IFS= read -r url; do
  [ -n "$url" ] || continue
  case "$url" in
    "$PREFIX"*) ;;
    *) echo "Unexpected object outside $PREFIX: $url; nothing was removed." >&2; exit 1 ;;
  esac
  rel="${url#"$PREFIX"}"
  # Skip folder placeholders ("name/") and anything odd; never remove those.
  case "$rel" in ''|*/|..|../*|*/../*|*/..) continue ;; esac
  echo "$rel" >> "$WORK/remote.rel"
done < "$WORK/remote"
LC_ALL=C sort -u "$WORK/remote.rel" -o "$WORK/remote.rel"
LC_ALL=C comm -23 "$WORK/remote.rel" "$WORK/local" | sed "s|^|${PREFIX}|" > "$WORK/stale"

if [ -s "$WORK/stale" ]; then
  cat "$WORK/stale"
  gsutil -m rm -I < "$WORK/stale"
else
  echo "Nothing to remove."
fi

echo "Done."
