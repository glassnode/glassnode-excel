#!/bin/bash
# Deploys ./dist to the add-in's CDN folder. A maintainer runs it after building and
# testing a release tag (CONTRIBUTING.md -> Releasing).
#
# The bucket path is not committed: set CDN_BUCKET_PATH to it, e.g.
#   CDN_BUCKET_PATH="gs://<bucket>/msexcel" ./deploy.sh
#
# The new build is uploaded over the live one before any file that is no longer part of it
# is removed, so a release doesn't empty the folder. Uploads go in three steps: assets and
# scripts, then the HTML pages and functions.json, then manifest.xml and version.json.
# After each step the folder is listed and every uploaded object's MD5 must match the
# local file before the next step, so a page is not published before what it loads.
# If anything fails, the script stops before removing anything (the folder may then mix
# old and new files: run it again). It only ever touches objects under CDN_BUCKET_PATH/.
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
if [ -n "$(cd dist && find . ! -type f ! -type d -print -quit)" ]; then
  echo "dist holds something that is not a file or folder (a symlink?): rebuild it" >&2; exit 1
fi
: > "$WORK/local"
while IFS= read -r -d '' rel; do
  rel="${rel#./}"
  if ! [[ "$rel" =~ $SAFE_NAME ]]; then
    echo "dist has a file name the script won't upload: $rel" >&2; exit 1
  fi
  printf '%s\n' "$rel" >> "$WORK/local"
done < <(cd dist && find . -type f -print0)
LC_ALL=C sort -o "$WORK/local" "$WORK/local"
in_build() { LC_ALL=C grep -Fxq -- "$1" "$WORK/local"; }

# A build missing a page, a script or a file a page or the manifest refers to would
# replace a working one. Pages must use only src="..." / href="..." (as webpack writes
# them), so every reference is seen; inline CSS url() references are not checked.
for rel in manifest.xml version.json taskpane.html taskpane.js functions.html functions.js \
  functions.json commands.html commands.js polyfill.js; do
  in_build "$rel" || { echo "dist/$rel is missing: build first (npm run build)" >&2; exit 1; }
done
check_ref() {
  in_build "$2" || { echo "$1 refers to $2, which is not in dist" >&2; exit 1; }
}
while IFS= read -r page; do
  all="$({ grep -oiE '(src|href)[[:space:]]*=' "dist/$page" || [ $? -eq 1 ]; } | wc -l)"
  plain="$({ grep -oE '(src|href)="[^"]*"' "dist/$page" || [ $? -eq 1 ]; } | wc -l)"
  if [ "$all" -ne "$plain" ]; then
    echo "dist/$page has a src/href the script can't check (not src=\"...\"): rebuild it" >&2; exit 1
  fi
  { grep -oE '(src|href)="[^"]*"' "dist/$page" || [ $? -eq 1 ]; } \
    | sed -E 's/^(src|href)="//; s/"$//; s/[?#].*$//' \
    | { grep -vE '^$|^[A-Za-z][A-Za-z0-9+.-]*:|^//' || [ $? -eq 1 ]; } \
    | while IFS= read -r ref; do check_ref "dist/$page" "$ref"; done
done < <(grep -E '\.html$' "$WORK/local")
{ grep -oE 'https://cdn-msoffice\.glassnode\.com/[^/"]+/[^"?#<]+' dist/manifest.xml || [ $? -eq 1 ]; } \
  | sed -E 's|^https://[^/]+/[^/]+/||' \
  | while IFS= read -r ref; do check_ref dist/manifest.xml "$ref"; done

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

# Lists the objects under PREFIX into $WORK/remote.md5 as "name<TAB>md5" (md5 "-" if GCS
# reports none), sorted. Stops on an object outside PREFIX or with an odd name.
list_remote() {
  if ! gsutil ls -L "${PREFIX}**" > "$WORK/remote" 2> "$WORK/ls.err"; then
    # gsutil fails when nothing matches; after an upload that only happens on an error.
    cat "$WORK/ls.err" >&2
    echo "Could not list $BUCKET_PATH; nothing was removed." >&2
    exit 1
  fi
  awk '/^gs:\/\/.*:$/ { if (url != "") print url "\t" md5; url = substr($0, 1, length($0) - 1); md5 = "-"; next }
       /^[[:space:]]+Hash \(md5\):/ { md5 = $NF }
       END { if (url != "") print url "\t" md5 }' "$WORK/remote" > "$WORK/remote.url"
  : > "$WORK/remote.md5"
  local url md5 rel
  while IFS=$'\t' read -r url md5; do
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
    printf '%s\t%s\n' "$rel" "$md5" >> "$WORK/remote.md5"
  done < "$WORK/remote.url"
  LC_ALL=C sort -u -o "$WORK/remote.md5" "$WORK/remote.md5"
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
cut -f1 "$WORK/remote.md5" | LC_ALL=C comm -23 - "$WORK/local" | sed "s|^|${PREFIX}|" > "$WORK/stale"

if [ -s "$WORK/stale" ]; then
  cat "$WORK/stale"
  # If this fails part-way, some stale files are left; running the script again removes them.
  gsutil -m rm -I < "$WORK/stale"
else
  echo "Nothing to remove."
fi

echo "Done."
