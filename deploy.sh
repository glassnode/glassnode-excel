#!/bin/bash
# Deploys ./dist to the add-in's CDN folder. A maintainer runs it after building and
# testing a release tag (CONTRIBUTING.md -> Releasing).
#
# The bucket path is not committed: set CDN_BUCKET_PATH to it, e.g.
#   CDN_BUCKET_PATH="gs://<bucket>/msexcel" ./deploy.sh
#
# The new build is uploaded over the live one before any file that is no longer part of it
# is removed, so a release doesn't empty the folder. The folder is listed once before the
# first upload, so a listing that fails or holds an odd name stops the script while the live
# files are untouched. Uploads go in three steps: assets and
# scripts, then the HTML pages and functions.json, then manifest.xml and version.json.
# After each step the folder is listed and every uploaded object's MD5 must match the
# local file before the next step, so a page is not published before what it loads.
# If an upload or a check fails, the script stops before removing anything (the folder may
# then mix old and new files: run it again). It only ever touches objects under CDN_BUCKET_PATH/.
# One deploy at a time.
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

# Plain names only: gsutil expands wildcards (* ? [ ]) in object names, also in rm -I, and
# the lists below are one name per line.
SAFE_NAME='^[A-Za-z0-9_-][A-Za-z0-9._-]*(/[A-Za-z0-9_-][A-Za-z0-9._-]*)*$'

# The build: regular files only, each name checked before it goes into the list.
(cd dist && find . ! -type f ! -type d) > "$WORK/odd"
if [ -s "$WORK/odd" ]; then
  echo "dist holds something that is not a file or folder (a symlink?): rebuild it" >&2; exit 1
fi
(cd dist && find . -type f -print0) > "$WORK/local.nul"
: > "$WORK/local"
while IFS= read -r -d '' rel; do
  rel="${rel#./}"
  if ! [[ "$rel" =~ $SAFE_NAME ]]; then
    echo "dist has a file name the script won't upload: $rel" >&2; exit 1
  fi
  printf '%s\n' "$rel" >> "$WORK/local"
done < "$WORK/local.nul"
LC_ALL=C sort -o "$WORK/local" "$WORK/local"
in_build() { LC_ALL=C grep -Fxq -- "$1" "$WORK/local"; }

# A build missing a page, a script or a file the manifest points to on the CDN would
# replace a working one. Pages are not parsed: what they load is checked by testing the
# build in Excel before deploying (CONTRIBUTING.md -> Releasing).
for rel in manifest.xml version.json taskpane.html taskpane.js functions.html functions.js \
  functions.json commands.html commands.js polyfill.js; do
  in_build "$rel" || { echo "dist/$rel is missing: build first (npm run build)" >&2; exit 1; }
done
{ grep -oE 'https://cdn-msoffice\.glassnode\.com/[^/"]+/[^"?#<]+' dist/manifest.xml || [ $? -eq 1 ]; } \
  | sed -E 's|^https://[^/]+/[^/]+/||' > "$WORK/manifest.refs"
while IFS= read -r ref; do
  in_build "$ref" || { echo "dist/manifest.xml refers to $ref, which is not in dist" >&2; exit 1; }
done < "$WORK/manifest.refs"

# MD5 (base64, as GCS reports it) of each file: "name<TAB>md5", sorted.
: > "$WORK/local.md5"
while IFS= read -r rel; do
  printf '%s\t%s\n' "$rel" "$(openssl dgst -md5 -binary "dist/$rel" | base64)" >> "$WORK/local.md5"
done < "$WORK/local"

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

# What a failed check below leaves behind; changes when the first upload starts.
STATE="nothing was uploaded or removed"

# Lists the objects under PREFIX into $WORK/remote.md5 as "name<TAB>md5" (md5 "-" if GCS
# reports none), sorted. Stops on an object outside PREFIX or with an odd name. An empty
# folder is an error, except with "list_remote allow-empty".
list_remote() {
  if ! gsutil ls -L "${PREFIX}**" > "$WORK/remote" 2> "$WORK/ls.err"; then
    # gsutil fails when nothing matches; after an upload that only happens on an error.
    if [ "${1:-}" = "allow-empty" ] && [ ! -s "$WORK/remote" ] \
      && grep -q 'matched no objects' "$WORK/ls.err"; then
      : > "$WORK/remote.md5"
      return 0
    fi
    cat "$WORK/ls.err" >&2
    echo "Could not list $BUCKET_PATH; $STATE." >&2
    exit 1
  fi
  # A URL with a tab, space or other odd character stops the script here (awk exits 3).
  awk '/^gs:\/\/.*:$/ { if (url != "") print url "\t" md5; url = substr($0, 1, length($0) - 1); md5 = "-"
                         if (url !~ /^gs:\/\/[A-Za-z0-9._\/-]+$/) { print "Unexpected object name: " url > "/dev/stderr"; exit 3 }
                         next }
       /^[[:space:]]+Hash \(md5\):/ { md5 = $NF }
       END { if (url != "") print url "\t" md5 }' "$WORK/remote" > "$WORK/remote.url" \
    || { echo "Could not read the listing of $BUCKET_PATH; $STATE." >&2; exit 1; }
  # A listing without a single object or MD5 is in a format this script doesn't know.
  if ! awk -F'\t' '$2 != "-" { ok = 1 } END { exit !ok }' "$WORK/remote.url"; then
    echo "The listing of $BUCKET_PATH has no object with an MD5; $STATE." >&2
    exit 1
  fi
  : > "$WORK/remote.md5"
  local url md5 rel
  while IFS=$'\t' read -r url md5; do
    case "$url" in
      "$PREFIX"*) ;;
      *) echo "Unexpected object outside $PREFIX: $url; $STATE." >&2; exit 1 ;;
    esac
    rel="${url#"$PREFIX"}"
    # Leave folder placeholders ("name/") alone.
    case "$rel" in ''|*/) continue ;; esac
    if ! [[ "$rel" =~ $SAFE_NAME ]]; then
      echo "Unexpected object name $url (wildcard or odd character); $STATE." >&2
      echo "Remove or rename it by hand, then run the script again." >&2
      exit 1
    fi
    printf '%s\t%s\n' "$rel" "$md5" >> "$WORK/remote.md5"
  done < "$WORK/remote.url"
  LC_ALL=C sort -u -o "$WORK/remote.md5" "$WORK/remote.md5"
  cut -f1 "$WORK/remote.md5" | uniq -d > "$WORK/dupes"
  if [ -s "$WORK/dupes" ]; then
    cat "$WORK/dupes" >&2
    echo "Object names listed twice; $STATE." >&2; exit 1
  fi
}

# Stops unless every file listed in $1 is now an object at its exact name with the same
# MD5 as the local file (an old object of the same name doesn't count).
verify_uploaded() {
  list_remote
  awk -F'\t' 'NR == FNR { want[$1] = 1; next } ($1 in want)' "$1" "$WORK/local.md5" \
    | LC_ALL=C sort > "$WORK/expected"
  LC_ALL=C comm -13 "$WORK/remote.md5" "$WORK/expected" > "$WORK/missing"
  if [ -s "$WORK/missing" ]; then
    cut -f1 "$WORK/missing" >&2
    echo "These files are not in $BUCKET_PATH with the right content after the upload;" \
      "stopped, nothing was removed." >&2
    exit 1
  fi
}

# Before changing anything: the folder can be listed, and every name in it is one the script
# can handle.
list_remote allow-empty

# Step 1: Upload the new build over the current one, checking each step before the next
STATE="nothing was removed"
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
cut -f1 "$WORK/remote.md5" | LC_ALL=C comm -23 - "$WORK/local" | sed "s|^|${PREFIX}|" > "$WORK/stale"

if [ -s "$WORK/stale" ]; then
  cat "$WORK/stale"
  # If this fails part-way, some stale files are left; running the script again removes them.
  gsutil -m rm -I < "$WORK/stale"
else
  echo "Nothing to remove."
fi

echo "Done."
