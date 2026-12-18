#!/bin/bash
# Deploys ./dist to the add-in's CDN folder. A maintainer runs it after building and
# testing a release tag (CONTRIBUTING.md -> Releasing).
#
# The bucket path is not committed: set CDN_BUCKET_PATH to it, e.g.
#   CDN_BUCKET_PATH="gs://<bucket>/msexcel" ./deploy.sh
#
# The new build is uploaded over the live one before any file that is no longer part of it
# is removed, so a release doesn't empty the folder. Uploads go in three steps, each
# checked before the next, so a page never refers to a file that isn't there yet: assets
# and scripts, then the HTML pages and functions.json, then manifest.xml and version.json.
# If an upload, a check, the metadata step or the listing fails, the script stops before
# removing anything (the folder may then mix old and new files: run it again).
# It only ever touches objects under CDN_BUCKET_PATH/. One deploy at a time.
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

# Plain names only: gsutil expands wildcards (* ? [ ]) in object names, also in rm -I.
SAFE_NAME='^[A-Za-z0-9_-][A-Za-z0-9._-]*(/[A-Za-z0-9_-][A-Za-z0-9._-]*)*$'

# Files of the new build, relative to dist/, sorted.
(cd dist && find . -type f | sed 's|^\./||') | LC_ALL=C sort > "$WORK/local"
while IFS= read -r rel; do
  if ! [[ "$rel" =~ $SAFE_NAME ]]; then
    echo "dist has a file name the script won't upload: $rel" >&2; exit 1
  fi
done < "$WORK/local"

# A build with a missing page, script or referenced file would replace a working one.
# Checked against the exact list of files that get uploaded (case-sensitive, no symlinks).
in_build() { LC_ALL=C grep -Fxq -- "$1" "$WORK/local"; }
for rel in manifest.xml version.json taskpane.html taskpane.js functions.html functions.js \
  functions.json commands.html commands.js polyfill.js; do
  in_build "$rel" || { echo "dist/$rel is missing: build first (npm run build)" >&2; exit 1; }
done
# Files the pages load by relative URL, and files manifest.xml points to on the CDN.
for page in dist/*.html; do
  grep -oE '(src|href)="[^"]*"' "$page" | sed -E 's/^(src|href)="//; s/"$//; s/[?#].*$//' \
    | { grep -vE '^$|^[A-Za-z][A-Za-z0-9+.-]*:|^//' || true; } | while IFS= read -r ref; do
      in_build "$ref" || { echo "$page refers to $ref, which is not in dist" >&2; exit 1; }
    done
done
grep -oE 'https://cdn-msoffice\.glassnode\.com/[^/"]+/[^"?#]+' dist/manifest.xml \
  | sed -E 's|^https://[^/]+/[^/]+/||' | while IFS= read -r ref; do
    in_build "$ref" || { echo "dist/manifest.xml refers to $ref, which is not in dist" >&2; exit 1; }
  done

# Upload order: everything a page loads, then the pages, then what points at the pages.
: > "$WORK/assets"; : > "$WORK/pages"; : > "$WORK/entry"
while IFS= read -r rel; do
  case "$rel" in
    version.json|manifest.xml) printf '%s\n' "$rel" >> "$WORK/entry" ;;
    *.html|functions.json) printf '%s\n' "$rel" >> "$WORK/pages" ;;
    *) printf '%s\n' "$rel" >> "$WORK/assets" ;;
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

# Writes the names of the objects under PREFIX, relative to it and sorted, to $WORK/remote.rel.
list_remote() {
  local url rel
  if ! gsutil ls "${PREFIX}**" > "$WORK/remote" 2> "$WORK/ls.err"; then
    # gsutil fails when nothing matches; after an upload that only happens on an error.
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
    # Leave folder placeholders ("name/") alone.
    case "$rel" in ''|*/) continue ;; esac
    if ! [[ "$rel" =~ $SAFE_NAME ]]; then
      echo "Unexpected object name $url (wildcard or odd character); nothing was removed." >&2
      echo "Remove or rename it by hand, then run the script again." >&2
      exit 1
    fi
    printf '%s\n' "$rel" >> "$WORK/remote.rel"
  done < "$WORK/remote"
  LC_ALL=C sort -u "$WORK/remote.rel" -o "$WORK/remote.rel"
}

# Stops unless every file listed in $1 is now an object at its exact name. gsutil can put a
# file under a name that is also a "folder" (name/...) somewhere else.
verify_uploaded() {
  list_remote
  LC_ALL=C sort "$1" > "$WORK/expected"
  LC_ALL=C comm -13 "$WORK/remote.rel" "$WORK/expected" > "$WORK/missing"
  if [ -s "$WORK/missing" ]; then
    cat "$WORK/missing" >&2
    echo "These files are not in $BUCKET_PATH after the upload; stopped, nothing was removed." >&2
    exit 1
  fi
}

# Step 1: Upload the new build over the current one, checking each step before the next
echo "Uploading contents of ./dist to $BUCKET_PATH..."
upload "$WORK/assets"
verify_uploaded "$WORK/assets"
upload "$WORK/pages"
verify_uploaded "$WORK/pages"
upload "$WORK/entry"

# Don't cache functions.js (already set on upload; kept so the header is always checked in)
gsutil setmeta -h "Cache-Control:no-cache, max-age=0" "${PREFIX}functions.js"

# Step 2: Remove the files that are no longer part of the build
echo "Removing files in $BUCKET_PATH that are not in this build..."
verify_uploaded "$WORK/local"
LC_ALL=C comm -23 "$WORK/remote.rel" "$WORK/local" | sed "s|^|${PREFIX}|" > "$WORK/stale"

if [ -s "$WORK/stale" ]; then
  cat "$WORK/stale"
  # If this fails part-way, some stale files are left; running the script again removes them.
  gsutil -m rm -I < "$WORK/stale"
else
  echo "Nothing to remove."
fi

echo "Done."
