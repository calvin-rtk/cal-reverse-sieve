"""
slack_event_bot.py — Unified Slack channel event scraper.

Channel 1 — operations-event-adds
  Messages contain multiple SeatGeek/ticket URLs (one per line).
  Dates are embedded in the URL slug as M-D-YYYY, e.g.:
    /texas-rangers-tickets/5-8-2026-arlington-texas-.../mlb/17695813?quantity=4

Channel 2 — alerts-event-discovery
  Messages from the Nexus API bot, one event per line in the format:
    Event: <URL|Name>, SG ID: 123, Meta Score: 0.858, Days to event: 4, Primary Marketplace: seatgeek
  The date is calculated as: message_sent_date + days_to_event.

What it does:
  1. Prompts for channel 1 or 2 (or set CHANNEL_ID env var).
  2. Fetches all messages from 12/1/2025 onward.
  3. Adds :crocodile: to messages where every parsed event has already passed.
  4. Builds an Excel spreadsheet of upcoming events from messages with no checkmark.
  5. Uploads the spreadsheet to the same channel.

Usage:
  python slack_event_bot.py
  CHANNEL_ID=2 python slack_event_bot.py
"""

import os
import re
import sys
import time
from datetime import datetime, timedelta
from io import BytesIO

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from slack_sdk import WebClient
from slack_sdk.errors import SlackApiError

# ── Config ─────────────────────────────────────────────────────────────────────

SLACK_TOKEN = os.environ.get("SLACK_TOKEN", "")
if not SLACK_TOKEN:
    raise SystemExit("Error: set the SLACK_TOKEN environment variable before running.")

CHANNEL_MAP = {
    "1": "C04CR8047MG",   # operations-event-adds
    "2": "C07A73SA9NG",   # alerts-event-discovery
}

CHANNEL_NAMES = {
    "1": "operations-event-adds",
    "2": "alerts-event-discovery",
}

START_DATE    = datetime(2025, 12, 1).date()
CHECK_EMOJIS  = {"white_check_mark", "heavy_check_mark", "checkmark"}

# Matches one event line in a Nexus API (channel 2) message.
_CH2_RE = re.compile(
    r"Event:\s+(.+?),\s+SG ID:\s+(\d+),\s+Meta Score:\s+([\d.]+)"
    r",\s+Days to event:\s+(-?\d+),\s+Primary Marketplace:\s+(.+?)(?:\s*-\s*Event is TODAY!)?$",
    re.IGNORECASE | re.MULTILINE,
)

# ── Utilities ──────────────────────────────────────────────────────────────────

def resolve_channel(key: str) -> str:
    key = key.strip()
    if key in CHANNEL_MAP:
        return CHANNEL_MAP[key]
    if key.startswith("C"):
        return key
    raise ValueError(f"Unknown channel: {key!r}. Use '1' or '2'.")


def get_reactions(msg: dict) -> set:
    return {r["name"] for r in msg.get("reactions", [])}


def has_check(reactions: set) -> bool:
    return bool(reactions & CHECK_EMOJIS)


def ts_to_date(ts: str):
    return datetime.fromtimestamp(float(ts)).date()


def detect_platform(url: str) -> str:
    if not url:
        return "Unknown"
    u = url.lower()
    for domain, label in [
        ("ticketmaster", "Ticketmaster"),
        ("axs.com",      "AXS"),
        ("stubhub",      "StubHub"),
        ("seatgeek",     "SeatGeek"),
        ("vividseats",   "Vivid Seats"),
        ("livenation",   "Live Nation"),
        ("paciolan",     "Paciolan"),
    ]:
        if domain in u:
            return label
    return "Other"


# ── Channel 1 parser — operations-event-adds ───────────────────────────────────

def _ch1_date(url: str):
    """
    SeatGeek slugs embed the date as M-D-YYYY followed by a dash, e.g.:
      /texas-rangers-tickets/5-8-2026-arlington-...
    Returns a datetime.date or None.
    """
    m = re.search(r"/(\d{1,2})-(\d{1,2})-(\d{4})-", url)
    if m:
        try:
            return datetime(int(m.group(3)), int(m.group(1)), int(m.group(2))).date()
        except ValueError:
            pass
    # Fallback: YYYY-MM-DD anywhere in the URL
    m = re.search(r"(\d{4})-(\d{2})-(\d{2})", url)
    if m:
        try:
            return datetime(int(m.group(1)), int(m.group(2)), int(m.group(3))).date()
        except ValueError:
            pass
    return None


def _ch1_sg_id(url: str):
    m = re.search(r"/(\d+)(?:\?|$)", url)
    return m.group(1) if m else None


def _ch1_event_name(url: str) -> str:
    """
    Build a readable name from the URL path:
      /texas-rangers-tickets/5-8-2026-arlington-texas-globe-life-field/mlb/...
      → "Texas Rangers at Globe Life Field"
    """
    try:
        path = url.split("?")[0]
        parts = [p for p in path.split("/") if p and "." not in p]
        # parts[0] = "texas-rangers-tickets", parts[1] = "5-8-2026-arlington-..."
        team = re.sub(r"-tickets$", "", parts[0]).replace("-", " ").title()
        if len(parts) > 1:
            venue_slug = re.sub(r"^\d{1,2}-\d{1,2}-\d{4}-", "", parts[1])
            venue = venue_slug.replace("-", " ").title()
            return f"{team} at {venue}"
        return team
    except Exception:
        return url


def _parse_ch1(msg: dict) -> list:
    """Extract one event dict per ticket URL found in a channel-1 message."""
    text = msg.get("text", "")
    # Grab URLs from both Slack-formatted <URL|label> and plain text
    slack_urls = re.findall(r"<(https?://[^|>]+)", text)
    plain_urls = re.findall(r"https?://\S+", text)
    seen, events = set(), []
    for url in slack_urls + plain_urls:
        url = url.rstrip(">")
        if url in seen:
            continue
        seen.add(url)
        if not re.search(r"seatgeek|ticketmaster|axs\.com|stubhub|vividseats|livenation|paciolan", url, re.I):
            continue
        events.append({
            "name":       _ch1_event_name(url),
            "link":       url,
            "date":       _ch1_date(url),
            "platform":   detect_platform(url),
            "sg_id":      _ch1_sg_id(url),
            "meta_score": None,
        })
    return events


# ── Channel 2 parser — alerts-event-discovery ──────────────────────────────────

def _ch2_name_link(raw: str):
    """Parse '<URL|Name>' Slack link or plain text into (name, url)."""
    m = re.match(r"<(https?://[^|>]+)\|([^>]+)>", raw.strip())
    if m:
        return m.group(2).strip(), m.group(1).strip()
    return raw.strip(), None


def _parse_ch2(msg: dict) -> list:
    """Extract one event dict per structured line in a Nexus API message."""
    text = msg.get("text", "")
    msg_date = ts_to_date(msg["ts"])
    events = []
    for m in _CH2_RE.finditer(text):
        raw_name, sg_id, meta_score, days_str, marketplace = m.groups()
        name, link = _ch2_name_link(raw_name)
        event_date = msg_date + timedelta(days=int(days_str))
        events.append({
            "name":       name,
            "link":       link,
            "date":       event_date,
            "platform":   marketplace.strip().title(),
            "sg_id":      sg_id,
            "meta_score": float(meta_score),
        })
    return events


# ── Slack fetch ────────────────────────────────────────────────────────────────

def fetch_messages(client: WebClient, channel_id: str, channel_key: str) -> list:
    """
    Page through channel history from START_DATE onward.
    Returns a list of message dicts with an added 'events' list and 'reactions' set.
    Only messages that yield at least one parsed event are included.
    """
    oldest   = int(datetime.combine(START_DATE, datetime.min.time()).timestamp())
    parse_fn = _parse_ch1 if channel_key == "1" else _parse_ch2
    messages, cursor = [], None

    while True:
        params = {"channel": channel_id, "limit": 200, "oldest": oldest}
        if cursor:
            params["cursor"] = cursor
        resp = client.conversations_history(**params)

        for msg in resp.get("messages", []):
            events = parse_fn(msg)
            if not events:
                continue
            messages.append({
                "ts":        msg["ts"],
                "reactions": get_reactions(msg),
                "events":    events,
            })

        cursor = resp.get("response_metadata", {}).get("next_cursor")
        if not cursor:
            break

    return messages


# ── Emoji marking ─────────────────────────────────────────────────────────────

def _react(client: WebClient, channel_id: str, name: str, ts: str) -> str:
    """
    Add one reaction, respecting Slack's rate limit (Tier 2: ~20/min).
    Sleeps 1 s between calls; on ratelimited, waits Retry-After then retries once.
    Returns 'added', 'already', or 'error'.
    """
    for attempt in range(2):
        try:
            client.reactions_add(channel=channel_id, name=name, timestamp=ts)
            time.sleep(1)
            return "added"
        except SlackApiError as e:
            err = e.response.data.get("error", str(e))
            if err == "already_reacted":
                return "already"
            if err == "ratelimited" and attempt == 0:
                wait = int(e.response.headers.get("Retry-After", 5))
                print(f"  Rate limited — waiting {wait}s…")
                time.sleep(wait)
                continue
            print(f"  Warning: :{name}: failed on {ts} — {err}")
            return "error"
    return "error"


def mark_past_messages(client: WebClient, channel_id: str, messages: list):
    """
    Add :crocodile: to a message only when every event with a known date has passed.
    Returns (newly_marked, already_had_it).
    """
    today = datetime.now().date()
    added, already = 0, 0

    for msg in messages:
        dated = [e for e in msg["events"] if e["date"] is not None]
        if not dated:
            continue
        if not all(e["date"] < today for e in dated):
            continue
        if msg["reactions"]:
            already += 1
            continue
        result = _react(client, channel_id, "crocodile", msg["ts"])
        if result == "added":
            added += 1
        elif result == "already":
            already += 1

    return added, already


def mark_sheet_emoji(client: WebClient, channel_id: str, ts_set: set, messages: list):
    """Add :page_with_curl: to every message that had an event included in the spreadsheet."""
    added, already = 0, 0
    reactions_by_ts = {m["ts"]: m["reactions"] for m in messages}
    for ts in ts_set:
        if reactions_by_ts.get(ts):
            already += 1
            continue
        result = _react(client, channel_id, "page_with_curl", ts)
        if result == "added":
            added += 1
        elif result == "already":
            already += 1
    return added, already


# ── Spreadsheet ───────────────────────────────────────────────────────────────

_HEAD_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
_HEAD_FONT = Font(color="FFFFFF", bold=True, size=11)
_ALT_FILL  = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
_CENTER    = Alignment(horizontal="center")


def build_spreadsheet(messages: list, channel_key: str):
    """
    Build an Excel file of upcoming events from messages without a checkmark.
    Returns (BytesIO, row_count, included_ts) where included_ts is the set of
    message timestamps that contributed at least one row.
    """
    today = datetime.now().date()
    rows, included_ts = [], set()

    for msg in messages:
        if has_check(msg["reactions"]):
            continue
        for event in msg["events"]:
            if event["date"] is None or event["date"] < today:
                continue
            rows.append(event)
            included_ts.add(msg["ts"])

    rows.sort(key=lambda e: e["date"])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Upcoming Events"

    # Channel-specific columns
    if channel_key == "2":
        header     = ["Date", "Days Until", "Event Name", "SG ID", "Meta Score", "Platform", "Link"]
        col_widths = [12,     11,           42,           12,      11,           16,          68]
    else:
        header     = ["Date", "Days Until", "Event Name", "SG ID", "Platform", "Link"]
        col_widths = [12,     11,           48,           12,      16,          68]

    ws.append(header)
    for cell in ws[1]:
        cell.fill      = _HEAD_FILL
        cell.font      = _HEAD_FONT
        cell.alignment = _CENTER

    for i, row in enumerate(rows, start=2):
        days = (row["date"] - today).days

        if channel_key == "2":
            values = [
                row["date"].strftime("%Y-%m-%d"),
                days,
                row["name"],
                row["sg_id"] or "—",
                row["meta_score"],
                row["platform"],
                row["link"] or "—",
            ]
        else:
            values = [
                row["date"].strftime("%Y-%m-%d"),
                days,
                row["name"],
                row["sg_id"] or "—",
                row["platform"],
                row["link"] or "—",
            ]

        ws.append(values)

        if i % 2 == 0:
            for cell in ws[i]:
                cell.fill = _ALT_FILL

        link = row.get("link")
        if link:
            link_col = len(header)
            lc = ws.cell(row=i, column=link_col)
            lc.hyperlink = link
            lc.style = "Hyperlink"

    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    last_col = get_column_letter(len(header))
    ws.auto_filter.ref = f"A1:{last_col}{max(ws.max_row, 1)}"

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf, len(rows), included_ts


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    key = os.environ.get("CHANNEL_ID", "").strip()
    if not key:
        print("Select channel:")
        print("  1 — operations-event-adds   (SeatGeek/ticket URLs per line)")
        print("  2 — alerts-event-discovery  (Nexus API structured alerts)")
        key = input("Enter 1 or 2: ").strip()

    try:
        channel_id = resolve_channel(key)
    except ValueError as exc:
        print(f"Error: {exc}")
        sys.exit(1)

    # Normalize raw channel IDs back to a key so the right parser is used
    if key not in ("1", "2"):
        reverse = {v: k for k, v in CHANNEL_MAP.items()}
        key = reverse.get(channel_id, "1")

    ch_name = CHANNEL_NAMES.get(key, channel_id)
    print(f"\nChannel: #{ch_name}  ({channel_id})")

    client = WebClient(token=SLACK_TOKEN)

    print(f"Fetching messages from {START_DATE} onward…")
    messages = fetch_messages(client, channel_id, key)
    total_events = sum(len(m["events"]) for m in messages)
    print(f"  {len(messages)} messages parsed  |  {total_events} events found")

    print("Adding :crocodile: to fully-past messages…")
    added, already = mark_past_messages(client, channel_id, messages)
    print(f"  Newly marked: {added}  |  Already marked: {already}")

    print("Building spreadsheet…")
    buf, count, included_ts = build_spreadsheet(messages, key)
    print(f"  {count} upcoming event(s) without a checkmark")

    if count == 0:
        print("Nothing to upload — no upcoming unmarked events.")
        return

    today_str = datetime.now().strftime("%Y-%m-%d")
    filename  = f"upcoming_events_{ch_name}_{today_str}.xlsx"

    print("Uploading to Slack…")
    try:
        client.files_upload_v2(
            channel=channel_id,
            file=buf,
            filename=filename,
            initial_comment=(
                f":calendar: *Upcoming Events — #{ch_name}*  —  "
                f"{count} event(s) with no :white_check_mark:, sorted by date."
            ),
        )
        print("Done!")
    except SlackApiError as e:
        print(f"Upload failed: {e.response.data}")
        sys.exit(1)

    print("Adding :page_with_curl: to sheeted messages…")
    added, already = mark_sheet_emoji(client, channel_id, included_ts, messages)
    print(f"  Newly marked: {added}  |  Already marked: {already}")


if __name__ == "__main__":
    main()
