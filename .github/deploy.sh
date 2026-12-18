#!/usr/bin/env bash
# Pushes app/ into the Apps Script project and points the existing web app
# deployment at a new version, so the /exec link never changes.
set -euo pipefail

if [ -z "${GOOGLE_REFRESH_TOKEN:-}" ]; then
  echo "::warning::GOOGLE_REFRESH_TOKEN secret is not set yet, so nothing was deployed."
  exit 0
fi

: "${GOOGLE_CLIENT_ID:?}" "${GOOGLE_CLIENT_SECRET:?}" "${GOOGLE_REFRESH_TOKEN:?}"
: "${SCRIPT_ID:?}" "${DEPLOYMENT_ID:?}"
API="https://script.googleapis.com/v1/projects/$SCRIPT_ID"
DESC="${DEPLOY_DESC:-Auto-deploy}"
DESC="${DESC:0:100}"

TOKEN=$(curl -sS --fail-with-body https://oauth2.googleapis.com/token \
  --data-urlencode "client_id=$GOOGLE_CLIENT_ID" \
  --data-urlencode "client_secret=$GOOGLE_CLIENT_SECRET" \
  --data-urlencode "refresh_token=$GOOGLE_REFRESH_TOKEN" \
  --data-urlencode "grant_type=refresh_token" | jq -r .access_token)
echo "::add-mask::$TOKEN"
call() { curl -sS --fail-with-body -H "Authorization: Bearer $TOKEN" -H "Content-Type: application/json" "$@"; }

echo "1/3 Uploading code"
jq -n --rawfile m app/appsscript.json --rawfile c app/Code.gs --rawfile h app/Index.html \
  '{files: [{name:"appsscript", type:"JSON", source:$m},
            {name:"Code", type:"SERVER_JS", source:$c},
            {name:"Index", type:"HTML", source:$h}]}' \
  | call -X PUT "$API/content" -d @- > /dev/null

echo "2/3 Saving a new version"
VERSION=$(jq -n --arg d "$DESC" '{description:$d}' | call -X POST "$API/versions" -d @- | jq -r .versionNumber)
echo "    version $VERSION"

echo "3/3 Updating the web app (same link)"
jq -n --arg s "$SCRIPT_ID" --argjson v "$VERSION" --arg d "$DESC" \
  '{deploymentConfig: {scriptId:$s, versionNumber:$v, manifestFileName:"appsscript", description:$d}}' \
  | call -X PUT "$API/deployments/$DEPLOYMENT_ID" -d @- | jq -r '"    deployment now on version " + (.deploymentConfig.versionNumber|tostring)'
echo "Done"
