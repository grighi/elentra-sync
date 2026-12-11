# Make Azure Functions dependencies available to the subprocess.
import sys
from pathlib import Path

_dependency_path = Path(__file__).resolve().parent / ".python_packages" / "lib" / "site-packages"

if _dependency_path.is_dir():
    sys.path.insert(0, str(_dependency_path))

import json
import os
import sys
import hashlib
import requests

from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote

from auth import get_token, CONFIG

BASE = "https://graph.microsoft.com/v1.0"
STATE_FILE = Path(os.environ.get("SYNC_WORK_DIR", str(Path(__file__).resolve().parent))) / "sync_state.json"

DRY_RUN = "--dry-run" in sys.argv
ALLOW_EMPTY = "--allow-empty" in sys.argv
DAYS_AHEAD = 180

session = requests.Session()
session.headers.update({
    "Authorization": "Bearer " + get_token(),
    "Content-Type": "application/json",
    "Prefer": 'outlook.timezone="UTC", IdType="ImmutableId"'
})


def api(method, url, **kwargs):
    response = session.request(
        method, url, timeout=60, **kwargs
    )
    response.raise_for_status()
    return response


def get_all(url, params=None):
    items = []

    while url:
        data = api("GET", url, params=params).json()
        items.extend(data.get("value", []))
        url = data.get("@odata.nextLink")
        params = None

    return items


def save_state():
    if DRY_RUN:
        return

    temporary = STATE_FILE.with_suffix(".tmp")
    temporary.write_text(json.dumps(state, indent=2))
    os.chmod(temporary, 0o600)
    temporary.replace(STATE_FILE)


def calendar_id(name):
    matches = [
        c for c in calendars if c["name"] == name
    ]

    if len(matches) != 1:
        available = ", ".join(
            sorted(c["name"] for c in calendars)
        )
        raise RuntimeError(
            f"Calendar not uniquely identified: {name!r} "
            f"({len(matches)} matches). "
            f"Calendars found: {available}"
        )

    return quote(matches[0]["id"], safe="")


def ensure_calendar(name):
    """Create the destination calendar on first run."""
    if any(c["name"] == name for c in calendars):
        return

    if DRY_RUN:
        raise RuntimeError(
            f"Destination calendar does not exist yet: {name!r}"
        )

    created = api(
        "POST",
        BASE + "/me/calendars",
        json={"name": name}
    ).json()

    calendars.append(created)
    print("CREATED CALENDAR:", name)


def event_url(event_id):
    return (
        destination_url + "/events/"
        + quote(event_id, safe="")
    )


def event_payload(event):
    return {
        "subject": event.get("subject") or "Class",
        "start": event["start"],
        "end": event["end"],
        "body": event.get("body") or {
            "contentType": "text",
            "content": ""
        },
        "location": {
            "displayName": (
                event.get("location") or {}
            ).get("displayName", "")
        },
        "isAllDay": event.get("isAllDay", False)
    }


def fingerprint(payload):
    return hashlib.sha256(
        json.dumps(
            payload, sort_keys=True
        ).encode()
    ).hexdigest()


def event_key(event):
    return event.get("iCalUId") or event["id"]


def get_destination_event(event_id):
    response = session.get(
        event_url(event_id), timeout=60
    )

    if response.status_code == 404:
        return None

    response.raise_for_status()
    return response.json()


if STATE_FILE.exists():
    state = json.loads(STATE_FILE.read_text())
else:
    state = {"events": {}}

records = state["events"]

calendars = get_all(BASE + "/me/calendars")

source_id = calendar_id(CONFIG["source_calendar"])
ensure_calendar(CONFIG["destination_calendar"])
destination_id = calendar_id(
    CONFIG["destination_calendar"]
)

if source_id == destination_id:
    raise RuntimeError("Source and destination are identical.")

source_url = BASE + "/me/calendars/" + source_id
destination_url = BASE + "/me/calendars/" + destination_id

now = datetime.now(timezone.utc)
window_start = now - timedelta(days=7)
window_end = now + timedelta(days=DAYS_AHEAD)

params = {
    "startDateTime": window_start.isoformat(),
    "endDateTime": window_end.isoformat(),
    "$top": 100
}

print("Downloading Elentra schedule...")

source_events = get_all(
    source_url + "/calendarView",
    params=params
)

source = {}

for event in source_events:
    if event.get("isCancelled"):
        continue

    key = event_key(event)

    if key in source:
        raise RuntimeError(
            "Duplicate source event identifier. "
            "Sync stopped for safety."
        )

    source[key] = event

print(f"Source events: {len(source)}")

if not source and not ALLOW_EMPTY:
    raise RuntimeError(
        "Source calendar returned no events. "
        "Sync stopped for safety."
    )

counts = {
    "created": 0,
    "updated": 0,
    "excluded": 0,
    "newly_deleted": 0,
    "cancelled": 0,
    "unchanged": 0
}

# Synchronize current source events.

for key, event in source.items():

    title = event.get("subject", "Class")
    payload = event_payload(event)
    digest = fingerprint(payload)
    record = records.get(key)

    if record and record["status"] == "excluded":
        counts["excluded"] += 1
        continue

    if record and record["status"] == "active":

        existing = get_destination_event(
            record["destination_id"]
        )

        if existing is None:
            print("REMEMBER DELETION:", title)

            record["status"] = "excluded"
            record["excluded_at"] = now.isoformat()

            counts["newly_deleted"] += 1
            save_state()
            continue

        if record["fingerprint"] != digest:
            print("UPDATE:", title)

            if not DRY_RUN:
                api(
                    "PATCH",
                    event_url(record["destination_id"]),
                    json=payload
                )

            record["fingerprint"] = digest
            counts["updated"] += 1

        else:
            counts["unchanged"] += 1

        record["title"] = title
        record["start"] = event["start"]["dateTime"]
        save_state()
        continue

    print("CREATE:", title)
    counts["created"] += 1

    if not DRY_RUN:
        generation = (
            record.get("generation", 0) + 1
            if record else 0
        )

        transaction_id = hashlib.sha256(
            f"{key}:{generation}".encode()
        ).hexdigest()

        create_payload = {
            **payload,
            "isReminderOn": False,
            "transactionId": transaction_id
        }

        created = api(
            "POST",
            destination_url + "/events",
            json=create_payload
        ).json()

        records[key] = {
            "destination_id": created["id"],
            "status": "active",
            "fingerprint": digest,
            "title": title,
            "start": event["start"]["dateTime"],
            "generation": generation
        }

        save_state()


# Identify events removed from the source calendar.

cancellations = []

for key, record in records.items():

    if record["status"] != "active":
        continue

    if key in source:
        continue

    start = datetime.fromisoformat(
        record["start"].replace("Z", "+00:00")
    )

    if start.tzinfo is None:
        start = start.replace(tzinfo=timezone.utc)

    # Do not remove historical events or events
    # outside the synchronization window.

    if not window_start <= start < window_end:
        continue

    cancellations.append(record)


# Guard against unexpectedly large calendar deletions.

if len(cancellations) > 10:
    raise RuntimeError(
        f"{len(cancellations)} possible cancellations. "
        "Automatic cancellation processing stopped "
        "for safety."
    )


for record in cancellations:

    print("CANCEL:", record["title"])

    existing = get_destination_event(
        record["destination_id"]
    )

    if existing is None:
        record["status"] = "excluded"
        counts["newly_deleted"] += 1

    else:
        if not DRY_RUN:
            api(
                "DELETE",
                event_url(record["destination_id"])
            )

        record["status"] = "cancelled"
        counts["cancelled"] += 1

    save_state()


save_state()

print("\n--- Synchronization summary ---")

for name, count in counts.items():
    print(f"{name}: {count}")

if DRY_RUN:
    print("\nPREVIEW ONLY: No changes saved.")

print("\nSynchronization complete.")


# ELENTRA REPORT GENERATOR
if not DRY_RUN:
    from zoneinfo import ZoneInfo

    local_tz = ZoneInfo("America/Los_Angeles")
    finished = datetime.now(timezone.utc)

    def parse_start(value):
        dt = datetime.fromisoformat(
            value.replace("Z", "+00:00")
        )
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt

    excluded_events = []

    for key, event in source.items():
        record = records.get(key, {})

        if record.get("status") != "excluded":
            continue

        start = parse_start(event["start"]["dateTime"])

        if start >= finished:
            excluded_events.append((
                start,
                event.get("subject") or "Class"
            ))

    excluded_events.sort(key=lambda item: item[0])

    active_total = sum(
        records.get(key, {}).get("status") == "active"
        for key in source
    )

    excluded_total = sum(
        records.get(key, {}).get("status") == "excluded"
        for key in source
    )

    next_sync = finished.replace(
        hour=0, minute=0, second=0, microsecond=0
    )

    while next_sync <= finished:
        next_sync += timedelta(hours=12)

    lines = [
        "ELENTRA CALENDAR SYNC REPORT",
        "=" * 55,
        "",
        "Status: SUCCESS",
        "Last sync: " + finished.astimezone(
            local_tz
        ).strftime("%B %d, %Y, %I:%M:%S %p %Z"),
        "Next scheduled sync: " + next_sync.astimezone(
            local_tz
        ).strftime("%B %d, %Y, %I:%M %p %Z"),
        "",
        "SUMMARY",
        "-" * 55,
        f"Total source events:          {len(source)}",
        f"Active personalized events:   {active_total}",
        f"Manually excluded events:      {excluded_total}",
        f"Upcoming excluded events:      {len(excluded_events)}",
        "",
        "CHANGES THIS RUN",
        "-" * 55,
        f"Created:                      {counts['created']}",
        f"Updated:                      {counts['updated']}",
        f"New manual exclusions:        {counts['newly_deleted']}",
        f"Previously excluded:          {counts['excluded']}",
        f"Source cancellations:          {counts['cancelled']}",
        f"Unchanged:                    {counts['unchanged']}",
        "",
        "UPCOMING EXCLUDED EVENTS",
        "-" * 55,
    ]

    if excluded_events:
        for start, title in excluded_events:
            date = start.astimezone(local_tz).strftime(
                "%b %d, %Y | %I:%M %p"
            )
            title = " ".join(title.split())
            lines.append(f"{date} | {title}")
    else:
        lines.append("No upcoming excluded events.")

    lines.extend([
        "",
        "=" * 55,
        "Automatic sync interval: 12 hours",
        "Calendar lookahead: 180 days",
        "Source counts include the previous 7 days.",
        "Manually excluded events will not be recreated.",
        ""
    ])

    try:
        report_path = STATE_FILE.parent / "sync_report.txt"
        report_path.write_text(
            "\n".join(lines), encoding="utf-8"
        )
    except Exception:
        print("WARNING: Could not generate sync report.")
