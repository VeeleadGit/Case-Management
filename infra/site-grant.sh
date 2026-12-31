#!/bin/bash
# Runs inside the deployment script, signed in as the grant identity. Gives the app write access to ONE site, then removes this identity's own broad rights.
set -u
az login --identity --username "$GRANT_CLIENT_ID" --allow-no-subscriptions -o none || echo "LOGIN FAILED"
G=https://graph.microsoft.com/v1.0
export AZURE_CORE_ONLY_SHOW_ERRORS=1
call() { az rest --resource https://graph.microsoft.com "$@" 2>&1 | grep -v "^WARNING"; }
HOST=$(echo "$SITE_URL" | sed -E 's#https://([^/]+)(/.*)?#\1#'); PATHP=$(echo "$SITE_URL" | sed -E 's#https://[^/]+(/.*)?#\1#; s#/$##')
APP_ID=""
for i in $(seq 1 30); do
  R=$(call --method GET --url "$G/servicePrincipals/$APP_OBJECT_ID?\$select=appId")
  APP_ID=$(echo "$R" | python3 -c "import sys,json;print(json.load(sys.stdin).get('appId',''))" 2>/dev/null)
  [ -n "$APP_ID" ] && break; echo "waiting for the app identity $i: $(echo "$R" | tr -d '\n' | cut -c1-200)"; sleep 20
done
[ -z "$APP_ID" ] && { echo '{"ok":false,"why":"app identity not found"}' > $AZ_SCRIPTS_OUTPUT_PATH; exit 1; }
SITE_ID=""
for i in $(seq 1 30); do
  R=$(call --method GET --url "$G/sites/$HOST:$PATHP?\$select=id")
  echo "site lookup $i: $(echo "$R" | tr -d "\n" | cut -c1-220)"
  SITE_ID=$(echo "$R" | python3 -c "import sys,json;print(json.load(sys.stdin).get('id',''))" 2>/dev/null)
  [ -n "$SITE_ID" ] && break; sleep 20
done
[ -z "$SITE_ID" ] && { echo '{"ok":false,"why":"site not reachable"}' > $AZ_SCRIPTS_OUTPUT_PATH; exit 1; }
EXIST=$(call --method GET --url "$G/sites/$SITE_ID/permissions" | grep -c "$APP_ID")
if [ "$EXIST" = "0" ]; then
  BODY="{\"roles\":[\"$SITE_ROLE\"],\"grantedToIdentities\":[{\"application\":{\"id\":\"$APP_ID\",\"displayName\":\"$APP_NAME\"}}]}"
  for i in $(seq 1 30); do
    OUT=$(call --method POST --url "$G/sites/$SITE_ID/permissions" --body "$BODY" --headers Content-Type=application/json)
    echo "grant $i: $(echo "$OUT" | tr -d "\n" | cut -c1-220)"
    echo "$OUT" | grep -q '"roles"' && break; sleep 20
  done
  echo "$OUT" | grep -q '"roles"' || { echo '{"ok":false,"why":"site grant failed"}' > $AZ_SCRIPTS_OUTPUT_PATH; exit 1; }
fi
# Remove this identity's own tenant-wide rights (the narrow site grant stays)
ME=$(call --method GET --url "$G/servicePrincipals(appId='$GRANT_CLIENT_ID')?\$select=id" | python3 -c "import sys,json;print(json.load(sys.stdin)['id'])")
IDS=$(call --method GET --url "$G/servicePrincipals/$ME/appRoleAssignments?\$select=id,appRoleId" | python3 -c "
import sys,json
rows=json.load(sys.stdin).get('value',[])
rows.sort(key=lambda r: r['appRoleId']=='$ARRW_ROLE')   # keep the role that deletes the others for last
print(' '.join(r['id'] for r in rows))")
for A in $IDS; do call --method DELETE --url "$G/servicePrincipals/$ME/appRoleAssignments/$A" >/dev/null; done
echo '{"ok":true}' > $AZ_SCRIPTS_OUTPUT_PATH
