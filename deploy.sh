#!/bin/bash
# Deploys ./dist to the add-in's CDN folder. A maintainer runs it after building and
# testing a release tag (CONTRIBUTING.md -> Releasing).
#
# The bucket path is not committed: set CDN_BUCKET_PATH to it, e.g.
#   CDN_BUCKET_PATH="gs://<bucket>/msexcel" ./deploy.sh
set -euo pipefail

: "${CDN_BUCKET_PATH:?Set CDN_BUCKET_PATH to the CDN folder, e.g. gs://<bucket>/msexcel}"
case "$CDN_BUCKET_PATH" in
  gs://*/*) ;;
  *) echo "CDN_BUCKET_PATH must look like gs://<bucket>/<folder>" >&2; exit 1 ;;
esac
BUCKET_PATH="${CDN_BUCKET_PATH%/}"

# No tag, no deploy: only a clean build of a release tag goes out.
if [ ! -f dist/version.json ]; then
  echo "dist/version.json is missing: build first (npm run build)" >&2; exit 1
fi
if ! grep -Eq '"tag": *"v[0-9]' dist/version.json || grep -Eq '"dirty": *true' dist/version.json; then
  echo "dist is not a clean build of a release tag:" >&2
  cat dist/version.json >&2
  exit 1
fi

# Step 1: Remove everything currently in the target folder
echo "Deleting all existing files in $BUCKET_PATH..."
gsutil -m rm -r "${BUCKET_PATH}/**"

# Step 2: Upload everything from the local dist folder to the bucket
echo "Uploading contents of ./dist to $BUCKET_PATH..."
gsutil -m cp -r ./dist/* "$BUCKET_PATH/"

# Don't cache functions.js
gsutil setmeta -h "Cache-Control:no-cache, max-age=0" "${BUCKET_PATH}/functions.js"

echo "Done."
