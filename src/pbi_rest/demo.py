"""Power BI Admin API - Get Activity Events.

Docs: https://learn.microsoft.com/en-us/rest/api/power-bi/admin/get-activity-events

Requirements:
  - Caller is a Fabric administrator (delegated token with Tenant.Read.All), or a
    service principal enabled via "Service principals can access read-only admin APIs".
  - Service principal apps must NOT have admin-consent Power BI permissions.
  - Start and end must fall in the same UTC day, within the last 28 days.
  - Max 200 requests per hour.
"""
import os, sys, time, json
from datetime import datetime, timedelta, timezone

import msal, requests
from dotenv import load_dotenv

load_dotenv()

BASE = "https://api.powerbi.com/v1.0/myorg/admin/activityevents"
SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]


def get_token() -> str:
    app = msal.ConfidentialClientApplication(
        os.environ["CLIENT_ID"],
        authority=f"https://login.microsoftonline.com/{os.environ['TENANT_ID']}",
        client_credential=os.environ["CLIENT_VALUE"],
    )
    result = app.acquire_token_for_client(scopes=SCOPE)
    if "access_token" not in result:
        sys.exit(f"Token error: {result.get('error')}: {result.get('error_description')}")
    return result["access_token"]


def _iso(dt: datetime) -> str:
    # API wants ISO 8601 UTC wrapped in single quotes, e.g. '2026-12-29T00:00:00.000Z'
    return "'" + dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.") + \
        f"{dt.microsecond // 1000:03d}Z'"


def _get(url: str, token: str, params: dict | None = None, max_retries: int = 5) -> dict:
    """GET with handling for 429 throttling and transient 5xx errors."""
    for attempt in range(max_retries):
        r = requests.get(url, params=params, timeout=60,
                         headers={"Authorization": f"Bearer {token}"})
        if r.status_code == 429 or r.status_code >= 500:
            wait = int(r.headers.get("Retry-After", 2 ** attempt * 5))
            print(f"  {r.status_code}, retrying in {wait}s...", file=sys.stderr)
            time.sleep(wait)
            continue
        if not r.ok:
            raise RuntimeError(f"{r.status_code}: {r.text}")
        return r.json()
    raise RuntimeError(f"Gave up after {max_retries} retries: {url}")


def _day_windows(start: datetime, end: datetime):
    """Split [start, end) into windows that never cross a UTC day boundary."""
    cur = start
    while cur < end:
        next_midnight = (cur + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
        win_end = min(end, next_midnight) - timedelta(milliseconds=1)
        yield cur, win_end
        cur = min(end, next_midnight)


def get_activity_events(
    token: str,
    start: datetime,
    end: datetime,
    activity: str | None = None,
    user_id: str | None = None,
) -> list[dict]:
    """Return all activity events between start and end (UTC, last 28 days).

    Multi-day ranges are split into one request chain per UTC day, as the API requires.
    Optional filters: activity (e.g. 'ViewReport') and/or user_id (UPN).
    """
    start = start.astimezone(timezone.utc)
    end = end.astimezone(timezone.utc)
    if end <= start:
        raise ValueError("end must be after start")
    if start < datetime.now(timezone.utc) - timedelta(days=28):
        raise ValueError("start must be within the last 28 days")

    filters = []
    if activity:
        filters.append(f"Activity eq '{activity}'")
    if user_id:
        filters.append(f"UserId eq '{user_id}'")

    events: list[dict] = []
    for win_start, win_end in _day_windows(start, end):
        params = {"startDateTime": _iso(win_start), "endDateTime": _iso(win_end)}
        if filters:
            params["$filter"] = " and ".join(filters)

        page = _get(BASE, token, params)
        while True:
            events.extend(page.get("activityEventEntities", []))
            # lastResultSet isn't on the docs page but the API returns it;
            # fall back to the presence of continuationUri.
            if page.get("lastResultSet") or not page.get("continuationUri"):
                break
            page = _get(page["continuationUri"], token)
        print(f"  {win_start:%Y-%m-%d}: {len(events)} events so far", file=sys.stderr)
    return events


if __name__ == "__main__":
    token = get_token()
    now = datetime.now(timezone.utc)
    evts = get_activity_events(token, now - timedelta(days=1), now)
    print(f"Total events: {len(evts)}")
    for e in evts[:10]:
        print(e.get("CreationTime"), e.get("UserId"), e.get("Activity"), e.get("ItemName"))
    with open("activity_events.json", "w") as f:
        json.dump(evts, f, indent=2)