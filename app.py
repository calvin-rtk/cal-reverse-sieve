"""
app.py — Streamlit frontend for slack_event_bot.

Run with:
  streamlit run app.py
"""

import streamlit as st
from datetime import datetime
from slack_sdk import WebClient
from slack_sdk.errors import SlackApiError

from slack_event_bot import (
    CHANNEL_NAMES, SLACK_TOKEN, START_DATE,
    resolve_channel, fetch_messages, mark_past_messages,
    build_spreadsheet, mark_sheet_emoji,
)

st.set_page_config(page_title="Slack Event Bot", page_icon="🎟️", layout="centered")
st.title("🎟️ Slack Event Bot")
st.caption("Marks past events with 🐊, generates an upcoming-events spreadsheet, and uploads it to Slack.")

# ── Channel selection ──────────────────────────────────────────────────────────

channel_key = st.radio(
    "Channel",
    options=list(CHANNEL_NAMES.keys()),
    format_func=lambda k: f"#{CHANNEL_NAMES[k]}",
    horizontal=True,
)

with st.expander("Settings", expanded=False):
    token_input = st.text_input(
        "Slack Token (leave blank to use default)",
        type="password",
        placeholder="xoxb-…",
    )

# ── Run ───────────────────────────────────────────────────────────────────────

if st.button("Run", type="primary", use_container_width=True):
    token = token_input.strip() or SLACK_TOKEN
    if not token:
        st.error("No Slack token found. Set the SLACK_TOKEN environment variable or enter one in Settings.")
        st.stop()
    channel_id = resolve_channel(channel_key)
    ch_name    = CHANNEL_NAMES[channel_key]
    client     = WebClient(token=token)

    buf, filename, count = None, None, 0

    with st.status(f"Running on #{ch_name}…", expanded=True) as status:

        st.write(f"Fetching messages from {START_DATE} onward…")
        try:
            messages = fetch_messages(client, channel_id, channel_key)
        except SlackApiError as e:
            st.error(f"Slack error: {e.response.data.get('error', str(e))}")
            st.stop()

        total_events = sum(len(m["events"]) for m in messages)
        st.write(f"{len(messages)} messages parsed — {total_events} events found")

        st.write("Adding :crocodile: to fully-past messages…")
        added_croc, skip_croc = mark_past_messages(client, channel_id, messages)
        st.write(f"Crocodile — new: {added_croc} | skipped (had reactions): {skip_croc}")

        st.write("Building spreadsheet…")
        buf, count, included_ts = build_spreadsheet(messages, channel_key)
        st.write(f"{count} upcoming event(s) without a checkmark")

        if count > 0:
            today_str = datetime.now().strftime("%Y-%m-%d")
            filename  = f"upcoming_events_{ch_name}_{today_str}.xlsx"

            st.write("Uploading spreadsheet to Slack…")
            try:
                buf.seek(0)
                client.files_upload_v2(
                    channel=channel_id,
                    file=buf,
                    filename=filename,
                    initial_comment=(
                        f":calendar: *Upcoming Events — #{ch_name}* — "
                        f"{count} event(s) with no :white_check_mark:, sorted by date."
                    ),
                )
                st.write("Uploaded!")
            except SlackApiError as e:
                st.error(f"Upload failed: {e.response.data.get('error', str(e))}")

            st.write("Adding :page_with_curl: to sheeted messages…")
            added_pg, skip_pg = mark_sheet_emoji(client, channel_id, included_ts, messages)
            st.write(f"Page curl — new: {added_pg} | skipped (had reactions): {skip_pg}")

        status.update(
            label="Done!" if count > 0 else "Done — no upcoming events to report.",
            state="complete",
        )

    # ── Results ───────────────────────────────────────────────────────────────

    col1, col2, col3 = st.columns(3)
    col1.metric("Events found",    total_events)
    col2.metric("Upcoming (no ✅)", count)
    col3.metric("🐊 marked",        added_croc)

    if count > 0 and buf is not None:
        buf.seek(0)
        st.download_button(
            label="⬇️ Download Spreadsheet",
            data=buf,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    elif count == 0:
        st.info("No upcoming unmarked events — nothing to download.")
