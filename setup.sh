#!/usr/bin/env bash
#
# Elentra Calendar Sync - one-command setup for Azure Cloud Shell.
#
#   Install:  curl -sL https://raw.githubusercontent.com/grighi/elentra-sync/main/setup.sh | bash
#   Other:    curl -sL <same url> | bash -s -- report | sync | relogin | remove
#
# Copies your read-only Elentra calendar in Outlook into an editable
# calendar, every 12 hours, from an Azure Function in YOUR OWN Azure
# subscription. Nothing is sent to anyone else.
#
# Settings you can override with environment variables:
#   ELENTRA_SOURCE    Outlook calendar to copy FROM   (default: Elentra)
#   ELENTRA_DEST      calendar to copy INTO           (default: Elentra - Personalized)
#   ELENTRA_LOCATION  Azure region                    (default: northcentralus)
#   ELENTRA_RG        resource group name             (default: elentra-sync-student-rg)
#   ELENTRA_ASSUME_YES=1   skip confirmation prompts
#
set -euo pipefail

REPO="${ELENTRA_REPO:-grighi/elentra-sync}"
BRANCH="${ELENTRA_BRANCH:-main}"
STATE_DIR="${ELENTRA_STATE_DIR:-$HOME/.elentra-sync}"
ENV_FILE="$STATE_DIR/env"
CONTAINER="sync-state"
SCHEDULE="0 0 */12 * * *"          # 00:00 and 12:00 UTC
TAG="elentra-sync=1"

ELENTRA_RG="${ELENTRA_RG:-elentra-sync-student-rg}"
ELENTRA_SOURCE="${ELENTRA_SOURCE:-}"
ELENTRA_DEST="${ELENTRA_DEST:-}"
ELENTRA_LOCATION="${ELENTRA_LOCATION:-northcentralus}"

# ---------------------------------------------------------------- helpers

say()  { printf '\n\033[1m==> %s\033[0m\n' "$*"; }
note() { printf '    %s\n' "$*"; }
die()  { printf '\n\033[31mError: %s\033[0m\n' "$*" >&2; exit 1; }

need() { command -v "$1" >/dev/null 2>&1 || die "'$1' is required but not installed."; }

# ask VAR "Prompt" default
# Uses VAR if already set; otherwise asks on the terminal (works even when
# the script itself is piped in through curl); otherwise uses the default.
ask() {
  local var="$1" prompt="$2" def="$3" ans=""
  if [[ -n "${!var:-}" ]]; then return 0; fi
  if { : </dev/tty; } 2>/dev/null; then
    read -r -p "    $prompt [$def]: " ans </dev/tty || true
  fi
  printf -v "$var" '%s' "${ans:-$def}"
}

confirm() {
  [[ "${ELENTRA_ASSUME_YES:-}" == "1" ]] && return 0
  local ans=""
  if { : </dev/tty; } 2>/dev/null; then
    read -r -p "    $1 [y/N]: " ans </dev/tty || true
  fi
  [[ "$ans" == "y" || "$ans" == "Y" ]]
}

SCRIPT_DIR=""
if [[ -n "${BASH_SOURCE[0]:-}" && -f "${BASH_SOURCE[0]}" ]]; then
  SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
fi

# Locate the function code: next to this script if it is a checkout,
# otherwise download the repository.
CODE_DIR=""
get_code() {
  [[ -n "$CODE_DIR" ]] && return 0
  if [[ -n "$SCRIPT_DIR" && -d "$SCRIPT_DIR/function" ]]; then
    CODE_DIR="$SCRIPT_DIR"
    return 0
  fi
  say "Downloading Elentra Sync from github.com/$REPO"
  local tmp; tmp="$(mktemp -d)"
  curl -fsSL "https://github.com/$REPO/archive/refs/heads/$BRANCH.tar.gz" \
    | tar -xz -C "$tmp" --strip-components=1 \
    || die "Could not download github.com/$REPO (branch $BRANCH)."
  CODE_DIR="$tmp"
}

PY=""
setup_python() {
  [[ -n "$PY" ]] && return 0
  need python3
  mkdir -p "$STATE_DIR"
  if [[ ! -x "$STATE_DIR/venv/bin/python" ]]; then
    python3 -m venv "$STATE_DIR/venv" >/dev/null 2>&1 || true
  fi
  if [[ -x "$STATE_DIR/venv/bin/python" ]]; then
    PY="$STATE_DIR/venv/bin/python"
    "$PY" -m pip install -q --disable-pip-version-check msal requests
  else
    python3 -m pip install -q --user --disable-pip-version-check msal requests
    PY="python3"
  fi
}

save_env() {
  mkdir -p "$STATE_DIR"
  {
    for v in RG RG_OWNED LOCATION FUNC STORAGE APP_ID TENANT_ID SOURCE DEST; do
      printf '%s=%q\n' "$v" "${!v}"
    done
  } > "$ENV_FILE"
  chmod 600 "$ENV_FILE"
}

load_env() {
  [[ -f "$ENV_FILE" ]] || die "No saved setup found at $ENV_FILE. Run the install command first."
  # shellcheck disable=SC1090
  source "$ENV_FILE"
}

storage_cs() {
  az storage account show-connection-string -n "$STORAGE" -g "$RG" \
    --query connectionString -o tsv
}

require_az() {
  need az
  az account show >/dev/null 2>&1 \
    || die "Not signed in to Azure. In a normal terminal run 'az login' first (Cloud Shell is already signed in)."
}

# Device-code sign-in as the student. Writes token_cache.json into $1.
# $1 must already contain config.json.
device_login() {
  local work="$1"
  say "Sign in to Outlook"
  note "A code will appear below. Open https://microsoft.com/devicelogin,"
  note "enter the code, sign in with your UW account, and click Accept."
  note "(You are letting YOUR copy of Elentra Sync edit YOUR calendars.)"
  echo
  SYNC_WORK_DIR="$work" "$PY" "$CODE_DIR/function/auth.py" --login
}

# Prints the names of the user's Outlook calendars, one per line.
list_calendars() {
  SYNC_WORK_DIR="$1" "$PY" - "$CODE_DIR/function" <<'PY'
import sys, requests
sys.path.insert(0, sys.argv[1])
from auth import get_token
r = requests.get(
    "https://graph.microsoft.com/v1.0/me/calendars?$top=100",
    headers={"Authorization": "Bearer " + get_token()},
    timeout=60,
)
r.raise_for_status()
for c in r.json()["value"]:
    print(c["name"])
PY
}

write_config() {  # write_config DIR
  SRC="$SOURCE" DST="$DEST" CID="$APP_ID" TID="$TENANT_ID" "$PY" - "$1/config.json" <<'PY'
import json, os, sys
cfg = {
    "client_id": os.environ["CID"],
    "tenant_id": os.environ["TID"],
    "source_calendar": os.environ["SRC"],
    "destination_calendar": os.environ["DST"],
}
with open(sys.argv[1], "w") as f:
    json.dump(cfg, f, indent=2)
PY
  chmod 600 "$1/config.json"
}

upload_blob() {  # upload_blob FILE NAME [overwrite]
  az storage blob upload -c "$CONTAINER" -f "$1" -n "$2" \
    --connection-string "$CS" --overwrite "${3:-true}" --only-show-errors -o none
}

trigger_sync() {
  local host key
  # (`az functionapp show` returns no hostname for Flex Consumption apps.)
  host="$(az resource show -g "$RG" -n "$FUNC" \
    --resource-type Microsoft.Web/sites --query properties.defaultHostName -o tsv)"
  key="$(az functionapp keys list -n "$FUNC" -g "$RG" --query masterKey -o tsv)"
  [[ -n "$host" && -n "$key" ]] || die "Could not get the function's address or key."
  curl --fail --silent --show-error -X POST \
    "https://${host}/admin/functions/elentra_sync" \
    -H "x-functions-key: $key" -H "Content-Type: application/json" \
    -d '{"input":""}'
}

fetch_report() {  # fetch_report FILE ; returns 1 if there is none yet
  az storage blob download -c "$CONTAINER" -n sync_report.txt -f "$1" \
    --connection-string "$CS" --overwrite true --only-show-errors -o none 2>/dev/null
}

# Timestamp of the current report blob (empty if there is none yet).
report_stamp() {
  az storage blob show -c "$CONTAINER" -n sync_report.txt \
    --connection-string "$CS" --query properties.lastModified -o tsv \
    --only-show-errors 2>/dev/null || true
}

# wait_for_report BEFORE_STAMP: waits until the report is newer than that.
wait_for_report() {
  local before="${1:-}" out stamp i
  out="$(mktemp)"
  say "Waiting for the sync to finish (this can take a few minutes)"
  for i in $(seq 1 60); do
    stamp="$(report_stamp)"
    if [[ -n "$stamp" && "$stamp" != "$before" ]] && fetch_report "$out"; then
      echo; cat "$out"; echo
      grep -q "Status: SUCCESS" "$out" && return 0
      return 1
    fi
    sleep 10
  done
  note "Still running. Check later with:  bash setup.sh report"
  return 2
}

# ---------------------------------------------------------------- commands

cmd_install() {
  require_az
  need curl
  setup_python

  local sub_name sub_id
  sub_name="$(az account show --query name -o tsv)"
  sub_id="$(az account show --query id -o tsv)"
  TENANT_ID="$(az account show --query tenantId -o tsv)"

  say "Elentra Calendar Sync setup"
  note "Azure subscription: $sub_name"
  confirm "Create the sync in this subscription?" || die "Cancelled."

  say "Choose calendar names"
  note "Source = the read-only Elentra calendar you subscribed to in Outlook."
  note "Destination = the editable copy (created for you if it does not exist)."
  SOURCE="$ELENTRA_SOURCE"; DEST="$ELENTRA_DEST"
  ask SOURCE "Source calendar name" "Elentra"
  ask DEST   "Destination calendar name" "Elentra - Personalized"
  [[ "$SOURCE" != "$DEST" ]] || die "Source and destination must be different."

  RG="$ELENTRA_RG"; LOCATION="$ELENTRA_LOCATION"
  local suffix
  suffix="$(python3 -c 'import hashlib,sys;print(hashlib.sha256(sys.argv[1].encode()).hexdigest()[:8])' "$sub_id/$RG")"
  FUNC="elentra-sync-$suffix"
  STORAGE="elentrasync$suffix"
  local app_name="Elentra Sync $suffix"

  say "Registering Azure resource providers"
  local p state
  for p in Microsoft.Web Microsoft.Storage Microsoft.Insights Microsoft.OperationalInsights Microsoft.App; do
    state="$(az provider show -n "$p" --query registrationState -o tsv 2>/dev/null || echo NotRegistered)"
    if [[ "$state" != "Registered" ]]; then
      note "Registering $p (can take a minute)..."
      az provider register -n "$p" --wait -o none
    fi
  done

  say "Creating the app registration (lets this tool sign in to YOUR calendar)"
  APP_ID="$(az ad app list --display-name "$app_name" --query '[0].appId' -o tsv 2>/dev/null || true)"
  if [[ -z "$APP_ID" ]]; then
    APP_ID="$(az ad app create --display-name "$app_name" \
      --sign-in-audience AzureADMyOrg --is-fallback-public-client true \
      --required-resource-accesses '[{"resourceAppId":"00000003-0000-0000-c000-000000000000","resourceAccess":[{"id":"1ec239c2-d7c9-4623-a91a-a9775856bb36","type":"Scope"},{"id":"7427e0e9-2fba-42fe-b0c0-848c9e6a8182","type":"Scope"},{"id":"e1fe6dd8-ba31-4d61-89e7-88639da4683d","type":"Scope"}]}]' \
      --query appId -o tsv)" \
      || die "Could not create the app registration. Your school may block it; see README > Troubleshooting."
  fi
  local i
  for i in 1 2 3 4 5 6; do
    az ad sp show --id "$APP_ID" >/dev/null 2>&1 && break
    az ad sp create --id "$APP_ID" >/dev/null 2>&1 && break
    sleep 5
  done
  note "App: $app_name ($APP_ID)"

  say "Creating Azure resources"
  RG_OWNED=1
  if az group show -n "$RG" >/dev/null 2>&1; then
    # Reuse an existing group. If this tool did not create it, remember
    # that so `remove` never deletes the group itself.
    if [[ "$(az group show -n "$RG" --query 'tags."elentra-sync"' -o tsv)" != "1" ]]; then
      RG_OWNED=0
      note "Resource group '$RG' already exists; reusing it (it will not be deleted by 'remove')."
    fi
    LOCATION="$(az group show -n "$RG" --query location -o tsv)"
  else
    local flex loc picked=""
    flex=" $(az functionapp list-flexconsumption-locations --query '[].name' -o tsv | tr '\n' ' ') "
    for loc in "$LOCATION" northcentralus eastus2 centralus westus2 westus3 southcentralus eastus; do
      [[ "$flex" == *" $loc "* ]] || continue
      if az group create -n "$RG" -l "$loc" --tags "$TAG" -o none 2>/dev/null; then
        picked="$loc"; break
      fi
    done
    [[ -n "$picked" ]] || die "Could not create a resource group in any supported region."
    LOCATION="$picked"
  fi
  note "Resource group: $RG ($LOCATION)"

  az storage account create -n "$STORAGE" -g "$RG" -l "$LOCATION" \
    --sku Standard_LRS --kind StorageV2 --allow-blob-public-access false \
    --min-tls-version TLS1_2 --only-show-errors -o none
  CS="$(storage_cs)"
  az storage container create -n "$CONTAINER" --connection-string "$CS" -o none
  note "Storage account: $STORAGE"

  if ! az functionapp show -n "$FUNC" -g "$RG" >/dev/null 2>&1; then
    az functionapp create -n "$FUNC" -g "$RG" --storage-account "$STORAGE" \
      --flexconsumption-location "$LOCATION" --runtime python \
      --runtime-version 3.12 --instance-memory 512 --maximum-instance-count 40 \
      --only-show-errors -o none
  fi
  az functionapp config appsettings set -n "$FUNC" -g "$RG" --only-show-errors -o none \
    --settings "SYNC_STORAGE_CONNECTION_STRING=$CS" "SYNC_CONTAINER=$CONTAINER" "SYNC_SCHEDULE=$SCHEDULE"
  note "Function app: $FUNC"

  save_env

  say "Deploying the sync code"
  get_code
  local zip; zip="$(mktemp -d)/function.zip"
  (cd "$CODE_DIR/function" && python3 -m zipfile -c "$zip" \
    function_app.py sync.py auth.py host.json requirements.txt)
  # (`az functionapp deploy` returned HTTP 415 on Flex Consumption apps.)
  az functionapp deployment source config-zip -n "$FUNC" -g "$RG" \
    --src "$zip" --build-remote true --only-show-errors -o none
  for i in $(seq 1 12); do
    [[ "$(az functionapp function list -n "$FUNC" -g "$RG" --query 'length(@)' -o tsv 2>/dev/null || echo 0)" -ge 1 ]] && break
    sleep 10
  done

  local work; work="$(mktemp -d)"
  write_config "$work"
  device_login "$work"

  say "Checking your Outlook calendars"
  local names tries=0
  while true; do
    names="$(list_calendars "$work")"
    if printf '%s\n' "$names" | grep -Fxq -- "$SOURCE"; then break; fi
    echo
    note "No calendar named '$SOURCE' was found. Your calendars are:"
    printf '%s\n' "$names" | sed 's/^/      - /'
    tries=$((tries + 1))
    [[ $tries -le 3 ]] || die "Subscribe to your Elentra calendar in Outlook first, then run this again."
    SOURCE=""
    ask SOURCE "Which one is your Elentra calendar?" "Elentra"
    write_config "$work"
  done
  note "Found source calendar: $SOURCE"

  # A destination calendar that already exists but has no saved sync state
  # here would be filled a second time (duplicates) if something else
  # already syncs into it.
  if printf '%s\n' "$names" | grep -Fxq -- "$DEST" \
     && [[ "$(az storage blob exists -c "$CONTAINER" -n sync_state.json --connection-string "$CS" --query exists -o tsv)" != "true" ]]; then
    echo
    note "WARNING: a calendar named '$DEST' already exists in Outlook."
    note "If another copy of this sync (or an older setup) already fills it,"
    note "you will get duplicate events. Choose a different destination name"
    note "(e.g. ELENTRA_DEST='Elentra - Copy') unless that calendar is empty."
    confirm "Continue and add events to the existing '$DEST' calendar?" \
      || die "Cancelled. Nothing was synced."
  fi
  save_env

  say "Saving settings"
  echo '{"events": {}}' > "$work/sync_state.json"
  upload_blob "$work/config.json" config.json
  upload_blob "$work/token_cache.json" token_cache.json
  if [[ "$(az storage blob exists -c "$CONTAINER" -n sync_state.json --connection-string "$CS" --query exists -o tsv)" != "true" ]]; then
    upload_blob "$work/sync_state.json" sync_state.json false
  fi
  rm -rf "$work"

  say "Running the first sync"
  local before; before="$(report_stamp)"
  trigger_sync
  echo
  local rc=0
  wait_for_report "$before" || rc=$?

  say "Done"
  note "Open Outlook and look for the calendar:  $DEST"
  note "Delete any event you don't want from that calendar; it will stay deleted."
  note "Sync runs automatically every 12 hours."
  note "Check on it:   curl -sL https://raw.githubusercontent.com/$REPO/$BRANCH/setup.sh | bash -s -- report"
  exit "$rc"
}

cmd_report() {
  require_az; load_env; CS="$(storage_cs)"
  local out; out="$(mktemp)"
  fetch_report "$out" || die "No sync report yet."
  echo; cat "$out"; echo
}

cmd_sync() {
  require_az; load_env; CS="$(storage_cs)"
  local before; before="$(report_stamp)"
  say "Requesting a sync"
  trigger_sync; echo
  wait_for_report "$before"
}

cmd_relogin() {
  require_az; load_env; CS="$(storage_cs)"; get_code; setup_python
  local work; work="$(mktemp -d)"
  az storage blob download -c "$CONTAINER" -n config.json -f "$work/config.json" \
    --connection-string "$CS" --only-show-errors -o none
  device_login "$work"
  upload_blob "$work/token_cache.json" token_cache.json
  rm -rf "$work"
  say "Signed in again. The next sync will use the new sign-in."
}

cmd_remove() {
  require_az; load_env
  local owned=0
  if [[ "${RG_OWNED:-0}" == "1" ]] \
     && [[ "$(az group show -n "$RG" --query 'tags."elentra-sync"' -o tsv 2>/dev/null)" == "1" ]]; then
    owned=1
  fi
  if [[ $owned == 1 ]]; then
    say "This will DELETE the resource group '$RG' (the function, storage and your saved sign-in)"
  else
    say "This will delete the function app '$FUNC' and storage account '$STORAGE' (and your saved sign-in)"
    note "Resource group '$RG' was not created by this tool, so it is left in place."
  fi
  note "and the app registration. Your Outlook calendars are NOT touched."
  confirm "Delete everything created by Elentra Sync?" || die "Cancelled."
  if [[ $owned == 1 ]]; then
    az group delete -n "$RG" --yes -o none
  else
    az functionapp delete -n "$FUNC" -g "$RG" -o none 2>/dev/null || true
    az storage account delete -n "$STORAGE" -g "$RG" --yes -o none 2>/dev/null || true
    az monitor app-insights component delete --app "$FUNC" -g "$RG" -o none 2>/dev/null || true
  fi
  az ad app delete --id "$APP_ID" 2>/dev/null || true
  rm -f "$ENV_FILE"
  rm -rf "$STATE_DIR/venv"
  rmdir "$STATE_DIR" 2>/dev/null || true
  say "Removed. You can delete the '$DEST' calendar in Outlook yourself if you like."
}

case "${1:-install}" in
  install)  cmd_install ;;
  report)   cmd_report ;;
  sync)     cmd_sync ;;
  relogin)  cmd_relogin ;;
  remove)   cmd_remove ;;
  *) die "Unknown command '$1'. Use: install | report | sync | relogin | remove" ;;
esac
