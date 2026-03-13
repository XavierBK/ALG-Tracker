"""
ALG YouTube -> Excel Tracker
============================
Scrapes YouTube channel playlists and builds a multi-sheet Excel workbook
for tracking Automatic Language Growth (ALG) input time.

Features:
  - Multi-channel support (@handles or UC... IDs)
  - Skips empty playlists (no sheet created)
  - Sheet name is playlist-only (sanitized, ≤31 chars), channel + playlist
    written as header rows inside each sheet
  - Batches video duration API calls (50 per request) for speed
  - Dashboard with per-playlist progress, rolling 7-day per-day columns,
    trip countdown, journey stats, and daily target tracking
  - Manual Inputs sheet for non-YouTube listening sessions

Usage:
  1. Fill in API_KEY, CHANNELS, and OUTPUT_FILE below.
  2. Optionally set JOURNEY_START and NEXT_TRIP_DATE on the Dashboard
     after first run (or edit the constants here before running).
  3. Run:  python alg_tracker.py
  4. Open the generated .xlsx file in Excel or LibreOffice Calc.
"""

from googleapiclient.discovery import build
import isodate
import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.styles import PatternFill
import os
import re

# ============================================================
#  CONFIG — edit these before running
# ============================================================
API_KEY     = "YOUR_API_KEY_HERE"
CHANNELS    = [
    "@ComprehensibleThai",
    # Add more @handles or UC... channel IDs here
]
OUTPUT_FILE = "py_alg_tracker.xlsx"

# Optional: pre-fill journey metadata on the Dashboard.
# Leave as None to set them manually in the spreadsheet.
JOURNEY_START  = None   # e.g. "2025-08-05"  (ISO date string)
NEXT_TRIP_DATE = None   # e.g. "2026-06-15"

# Daily input target in hours (editable in the spreadsheet too)
DEFAULT_TARGET_HOURS = 2
# ============================================================

youtube = build("youtube", "v3", developerKey=API_KEY)


# ────────────────────────────────────────────────────────────
#  Helpers
# ────────────────────────────────────────────────────────────

def sanitize_sheet_name(name: str) -> str:
    """Strip Excel-illegal characters and truncate to 31 chars."""
    cleaned = re.sub(r'[:\\/*?\[\]]', '_', name).strip()
    return cleaned[:31]


def unique_sheet_name(base: str, existing: set) -> str:
    """
    Return a unique, sanitized sheet name.
    Appends _2, _3, … if the base name already exists,
    always keeping the result ≤31 characters.
    """
    s = sanitize_sheet_name(base)
    if s not in existing:
        return s
    for i in range(2, 1000):
        suffix = f"_{i}"
        candidate = s[:31 - len(suffix)] + suffix
        if candidate not in existing:
            return candidate
    raise RuntimeError("Could not generate a unique sheet name")


# ────────────────────────────────────────────────────────────
#  YouTube API helpers
# ────────────────────────────────────────────────────────────

def resolve_channel_id(identifier: str) -> str:
    """
    Convert a @handle to a UC... channel ID.
    Passes UC... IDs straight through.
    """
    if identifier.startswith("@"):
        resp = youtube.channels().list(part="id", forHandle=identifier).execute()
        items = resp.get("items", [])
        if not items:
            raise ValueError(f"Could not resolve handle: {identifier}")
        return items[0]["id"]
    if identifier.startswith("UC"):
        return identifier
    raise ValueError(f"Invalid channel identifier (expected @handle or UC...): {identifier}")


def get_playlists(channel_id: str) -> list[dict]:
    """Return all public playlists for a channel as [{id, title}, ...]."""
    playlists = []
    request = youtube.playlists().list(
        part="snippet,contentDetails",
        channelId=channel_id,
        maxResults=50,
    )
    while request:
        response = request.execute()
        for item in response.get("items", []):
            playlists.append({
                "id":    item["id"],
                "title": item["snippet"]["title"],
            })
        request = youtube.playlists().list_next(request, response)
    return playlists


def get_videos_in_playlist(playlist_id: str) -> list[dict]:
    """
    Return all watchable videos in a playlist.
    Deleted/private videos are silently skipped.
    Duration is left as None (populated later via get_video_durations).
    """
    videos = []
    request = youtube.playlistItems().list(
        part="contentDetails,snippet",
        playlistId=playlist_id,
        maxResults=50,
    )
    while request:
        response = request.execute()
        for item in response.get("items", []):
            title = item["snippet"].get("title", "")
            if title.lower() in ("deleted video", "private video"):
                continue
            video_id = item["contentDetails"].get("videoId")
            if not video_id:
                continue
            videos.append({
                "id":           video_id,
                "title":        title,
                "publish_date": item["contentDetails"].get("videoPublishedAt", "N/A"),
                "duration":     None,
            })
        request = youtube.playlistItems().list_next(request, response)
    return videos


def get_video_durations(video_ids: list[str]) -> dict[str, float]:
    """
    Batch-fetch video durations (up to 50 per API call).
    Returns {video_id: duration_in_minutes}.
    """
    durations = {}
    for i in range(0, len(video_ids), 50):
        batch = video_ids[i : i + 50]
        resp = youtube.videos().list(
            part="contentDetails",
            id=",".join(batch),
        ).execute()
        for item in resp.get("items", []):
            vid = item["id"]
            iso = item["contentDetails"].get("duration", "PT0S")
            try:
                minutes = isodate.parse_duration(iso).total_seconds() / 60
            except Exception:
                minutes = 0.0
            durations[vid] = minutes
    return durations


# ────────────────────────────────────────────────────────────
#  Excel helpers
# ────────────────────────────────────────────────────────────

def create_or_load_workbook() -> openpyxl.Workbook:
    """
    Load the workbook if OUTPUT_FILE already exists, otherwise create
    a fresh one (removing the default blank sheet).
    The Manual Inputs sheet is guaranteed to exist by ensure_manual_inputs_sheet().
    """
    if os.path.exists(OUTPUT_FILE):
        return openpyxl.load_workbook(OUTPUT_FILE)

    wb = openpyxl.Workbook()
    # Remove the default blank sheet Excel adds
    if wb.sheetnames:
        try:
            wb.remove(wb.active)
        except Exception:
            pass
    return wb


def ensure_manual_inputs_sheet(wb: openpyxl.Workbook) -> None:
    """
    Create the Manual Inputs sheet if it doesn't exist yet.
    Columns: Description | Minutes | Date | Viewed?
    The Viewed? column gets a Yes/No dropdown validation.
    """
    if "Manual Inputs" in wb.sheetnames:
        return
    ws = wb.create_sheet("Manual Inputs")
    ws.append(["Description", "Minutes", "Date", "Viewed?"])
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(ws["D2"])


def create_playlist_sheet(
    wb: openpyxl.Workbook,
    channel_label: str,
    playlist_title: str,
    videos: list[dict],
    existing_sheetnames: set,
) -> dict | None:
    """
    Create (or refresh) one sheet for a playlist.

    Layout
    ------
    Row 1 : Channel: <label>
    Row 2 : Playlist: <title>
    Row 3 : (blank spacer)
    Row 4 : Table header — Video Title | Video Link | Length (min) | Viewed? | Date Viewed | Published Date
    Row 5+: One row per video
    Last  : TOTAL MINUTES / TOTAL HOURS / MINUTES WATCHED summary rows

    Returns a metadata dict used by create_dashboard(), or None for empty playlists.
    """
    if not videos:
        return None

    sheet_name = unique_sheet_name(playlist_title, existing_sheetnames)

    # Re-use existing sheet or create a new one
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if ws.max_row >= 4:
            ws.delete_rows(4, ws.max_row - 3)
    else:
        ws = wb.create_sheet(sheet_name)

    # ── Header block ──────────────────────────────────────────
    ws["A1"] = "Channel:"
    ws["B1"] = channel_label
    ws["A2"] = "Playlist:"
    ws["B2"] = playlist_title
    ws["A3"] = ""  # blank spacer

    # ── Table header (row 4) ──────────────────────────────────
    TABLE_START = 4
    headers = ["Video Title", "Video Link", "Length (min)", "Viewed?", "Date Viewed", "Published Date"]
    for col, h in enumerate(headers, start=1):
        ws.cell(row=TABLE_START, column=col, value=h)

    # Yes/No dropdown for the Viewed? column
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)

    # Sort videos oldest-first; videos with no date go last
    videos.sort(key=lambda v: (v.get("publish_date") in (None, "N/A"), v.get("publish_date") or ""))

    # ── Video rows ────────────────────────────────────────────
    row = TABLE_START + 1
    for v in videos:
        ws.cell(row=row, column=1, value=v.get("title"))
        ws.cell(row=row, column=2, value=f"https://youtu.be/{v.get('id')}")
        ws.cell(row=row, column=3, value=round(v.get("duration") or 0, 2))
        viewed_cell = ws.cell(row=row, column=4)
        dv.add(viewed_cell)          # attach dropdown
        ws.cell(row=row, column=5, value="")   # Date Viewed (user fills in)
        ws.cell(row=row, column=6, value=v.get("publish_date"))
        row += 1

    data_start = TABLE_START + 1
    data_end   = row - 1
    total_row  = data_end + 1

    # ── Summary rows ──────────────────────────────────────────
    ws.cell(row=total_row,     column=1, value="TOTAL MINUTES:")
    ws.cell(row=total_row,     column=3, value=f"=SUM(C{data_start}:C{data_end})")

    ws.cell(row=total_row + 1, column=1, value="TOTAL HOURS:")
    ws.cell(row=total_row + 1, column=3, value=f"=C{total_row}/60")

    ws.cell(row=total_row + 2, column=1, value="MINUTES WATCHED:")
    ws.cell(row=total_row + 2, column=3,
            value=f'=SUMIF(D{data_start}:D{data_end},"Yes",C{data_start}:C{data_end})')

    return {
        "sheet_name":          sheet_name,
        "data_start":          data_start,
        "data_end":            data_end,
        "total_row":           total_row,
        # Absolute cross-sheet references for Dashboard formulas
        "total_minutes_cell":  f"'{sheet_name}'!C{total_row}",
        "minutes_watched_cell": f"'{sheet_name}'!C{total_row + 2}",
        "total_videos":        max(0, data_end - data_start + 1),
    }


def _rolling_day_formula(meta: dict, offset: int) -> str:
    """
    Build a SUMIFS formula for a single playlist sheet that sums minutes
    watched on TODAY()-<offset>.

    offset=0 → today, offset=1 → yesterday, …, offset=6 → 6 days ago.
    """
    s  = meta["sheet_name"]
    ds = meta["data_start"]
    de = meta["data_end"]
    day_expr = "TODAY()" if offset == 0 else f"TODAY()-{offset}"
    return (
        f"SUMIFS('{s}'!C{ds}:C{de},"
        f"'{s}'!D{ds}:D{de},\"Yes\","
        f"'{s}'!E{ds}:E{de},{day_expr})"
    )


def _manual_rolling_day_formula(offset: int) -> str:
    """Same as above but for the Manual Inputs sheet."""
    day_expr = "TODAY()" if offset == 0 else f"TODAY()-{offset}"
    return (
        f"SUMIFS('Manual Inputs'!B2:B1115,"
        f"'Manual Inputs'!D2:D1115,\"Yes\","
        f"'Manual Inputs'!C2:C1115,{day_expr})"
    )


def create_dashboard(wb: openpyxl.Workbook, playlist_metas: list[dict]) -> None:
    """
    Build (or rebuild) the Dashboard sheet.

    Layout overview
    ───────────────
    Row  1       : Target Hours/Day | [value] | … | [To Target label] | [minutes remaining] | … | [target min ×7 cols for sparkline reference]
    Row  2       : Today's Input (min) | [formula] | … | Next Thailand trip | [date]
    Row  3       : Today's Input (hrs+mins) | [formula] | … | Journey Began | [date]
    Row  4       : This Week's Input (min) | [formula] | … | elapsed days | [formula]
    Row  5       : This Week's Input (hrs) | [formula] | … | average hr/day | [formula]
    Row  6       : Daily Average (last 7 days, hrs) | [formula] | … | Days till next trip | [formula]
    Row  7       : TOTAL HOURS OF INPUT | [formula] | … | Projected Hours | [formula]
    Row  8       : (blank)
    Row  9       : Table header — Playlist | Total Videos | Minutes Watched | Total Minutes | % Complete | This Week Min | Today | Day(-1) … Day(-6)
    Rows 10+     : One row per playlist
    Second-to-last : Manual Inputs row
    Last data row: TOTAL row
    +1 row       : TOTAL HOURS row (with date labels in G–M for sparkline axis)

    Columns G–M in each data row hold per-day SUMIFS for the rolling 7-day window.
    Row 1, columns G–M hold the daily target in minutes (=B1*60) for easy
    conditional-formatting reference in sparkline-style charts.
    Row 86 (TOTAL HOURS row), columns G–M hold date labels.
    """
    metas = [m for m in playlist_metas if m]

    # ── (Re)create Dashboard as the first sheet ───────────────
    if "Dashboard" in wb.sheetnames:
        wb.remove(wb["Dashboard"])
    ws = wb.create_sheet("Dashboard", 0)

    # ── Top stats block (rows 1–7) ────────────────────────────
    # These reference cells further down in the sheet; we'll fill the
    # exact row numbers once we know where TOTAL lands.
    # We write placeholder references and overwrite them at the end.

    ws["A1"] = "Target Hours/Day"
    ws["B1"] = DEFAULT_TARGET_HOURS   # user-editable

    # D1/E1: "To Target" label + minutes remaining today
    ws["D1"] = '=IF((B2/60)<B1,"To Target","")'
    ws["E1"] = '=IF(B2/60<B1,B1*60-B2,"")'

    # G1–M1: daily target in minutes (for chart reference / conditional formatting)
    for col in "GHIJKLM":
        ws[f"{col}1"] = "=B1*60"

    # Rows 2–7 reference the TOTAL row; we'll patch them after building the table.
    # For now, use sentinel values that we'll overwrite.
    ws["A2"] = "Today's Input (min)"
    ws["A3"] = "Today's Input (hrs + mins)"
    ws["A4"] = "This Week's Input (min)"
    ws["A5"] = "This Week's Input (hrs)"
    ws["A6"] = "Daily Average (hrs, last 7 days)"
    ws["A7"] = "TOTAL HOURS OF INPUT"

    # Journey / trip metadata (cols D–E, rows 2–7)
    ws["D2"] = "Next Thailand trip"
    ws["E2"] = NEXT_TRIP_DATE   # None → blank cell; user fills in

    ws["D3"] = "Journey Began"
    ws["E3"] = JOURNEY_START    # None → blank cell; user fills in

    ws["D4"] = "elapsed days"
    ws["E4"] = "=(TODAY()-E3)"

    ws["D5"] = "average hr/day"
    ws["E5"] = "=B7/E4"

    ws["D6"] = "Days till next Thailand trip"
    ws["E6"] = "=E2-TODAY()"

    ws["D7"] = "Projected Hours of Input"
    ws["E7"] = "=B7+(E5*E6)"

    # ── Table header (row 9) ──────────────────────────────────
    HEADER_ROW = 9
    ws.cell(row=HEADER_ROW, column=1,  value="Playlist (sheet)")
    ws.cell(row=HEADER_ROW, column=2,  value="Total Videos")
    ws.cell(row=HEADER_ROW, column=3,  value="Minutes Watched")
    ws.cell(row=HEADER_ROW, column=4,  value="Total Minutes")
    ws.cell(row=HEADER_ROW, column=5,  value="% Complete")
    ws.cell(row=HEADER_ROW, column=6,  value="This Week Min")
    ws.cell(row=HEADER_ROW, column=7,  value="Today Min")
    ws.cell(row=HEADER_ROW, column=8,  value="Day(-1) Min")
    ws.cell(row=HEADER_ROW, column=9,  value="Day(-2) Min")
    ws.cell(row=HEADER_ROW, column=10, value="Day(-3) Min")
    ws.cell(row=HEADER_ROW, column=11, value="Day(-4) Min")
    ws.cell(row=HEADER_ROW, column=12, value="Day(-5) Min")
    ws.cell(row=HEADER_ROW, column=13, value="Day(-6) Min")

    # ── Playlist data rows ────────────────────────────────────
    DATA_START_ROW = HEADER_ROW + 1
    current_row = DATA_START_ROW

    for meta in metas:
        s  = meta["sheet_name"]
        ds = meta["data_start"]
        de = meta["data_end"]

        total_min   = meta["total_minutes_cell"]
        watched_min = meta["minutes_watched_cell"]
        pct_formula = f"=IF({total_min}>0,{watched_min}/{total_min},0)"

        # Rolling 7-day SUMIFS (columns F–M)
        week_formula = (
            f"=SUMIFS('{s}'!C{ds}:C{de},'{s}'!D{ds}:D{de},\"Yes\","
            f"'{s}'!E{ds}:E{de},\">=\"&TODAY()-6,"
            f"'{s}'!E{ds}:E{de},\"<=\"&TODAY())"
        )

        ws.cell(row=current_row, column=1,  value=s)
        ws.cell(row=current_row, column=2,  value=meta["total_videos"])
        ws.cell(row=current_row, column=3,  value=f"={watched_min}")
        ws.cell(row=current_row, column=4,  value=f"={total_min}")
        ws.cell(row=current_row, column=5,  value=pct_formula)
        ws.cell(row=current_row, column=6,  value=week_formula)

        for offset, col in enumerate(range(7, 14)):   # cols G(7)–M(13), offsets 0–6
            ws.cell(row=current_row, column=col,
                    value=f"={_rolling_day_formula(meta, offset)}")

        current_row += 1

    # ── Manual Inputs row ─────────────────────────────────────
    MANUAL_ROW = current_row
    ws.cell(row=MANUAL_ROW, column=1, value="Manual Inputs")
    ws.cell(row=MANUAL_ROW, column=3,
            value='=SUMIF(\'Manual Inputs\'!D2:D1115,"Yes",\'Manual Inputs\'!B2:B1115)')
    ws.cell(row=MANUAL_ROW, column=4,
            value='=SUMIF(\'Manual Inputs\'!D2:D1115,"Yes",\'Manual Inputs\'!B2:B1115)')
    ws.cell(row=MANUAL_ROW, column=6,
            value=f"={_manual_rolling_day_formula(6)}_week")   # placeholder; see below

    # Correct week formula for Manual Inputs
    ws.cell(row=MANUAL_ROW, column=6,
            value=(
                '=SUMIFS(\'Manual Inputs\'!B2:B1115,'
                '\'Manual Inputs\'!D2:D1115,"Yes",'
                '\'Manual Inputs\'!C2:C1115,">="&TODAY()-6,'
                '\'Manual Inputs\'!C2:C1115,"<="&TODAY())'
            ))

    for offset, col in enumerate(range(7, 14)):
        ws.cell(row=MANUAL_ROW, column=col,
                value=f"={_manual_rolling_day_formula(offset)}")

    current_row += 1

    # ── TOTAL row ─────────────────────────────────────────────
    TOTAL_ROW = current_row
    r1 = DATA_START_ROW          # first data row
    r2 = TOTAL_ROW - 1           # last data row (Manual Inputs)

    ws.cell(row=TOTAL_ROW, column=1,  value="TOTAL")
    ws.cell(row=TOTAL_ROW, column=3,  value=f"=SUM(C{r1}:C{r2})")
    ws.cell(row=TOTAL_ROW, column=4,  value=f"=SUM(D{r1}:D{r2})")
    ws.cell(row=TOTAL_ROW, column=5,  value=f"=IF(D{TOTAL_ROW}>0,C{TOTAL_ROW}/D{TOTAL_ROW},0)")
    for col in range(6, 14):
        col_letter = chr(ord('A') + col - 1)   # F=6, G=7, …, M=13
        ws.cell(row=TOTAL_ROW, column=col,
                value=f"=SUM({col_letter}{r1}:{col_letter}{r2})")

    current_row += 1

    # ── TOTAL HOURS row ───────────────────────────────────────
    HOURS_ROW = current_row
    ws.cell(row=HOURS_ROW, column=1, value="TOTAL HOURS")
    ws.cell(row=HOURS_ROW, column=3, value=f"=C{TOTAL_ROW}/60")
    ws.cell(row=HOURS_ROW, column=4, value=f"=D{TOTAL_ROW}/60")

    # Date labels in G–M (today … today-6) used as chart axis labels
    for offset, col in enumerate(range(7, 14)):
        day_expr = "TODAY()" if offset == 0 else f"TODAY()-{offset}"
        ws.cell(row=HOURS_ROW, column=col, value=f"={day_expr}")

    # ── Back-fill top stats (rows 2–7) with correct row refs ──
    ws["B2"] = f"=G{TOTAL_ROW}"          # today's total minutes (col G = TODAY offset 0)
    ws["B3"] = f'=CONCAT(B2/60,"h ",MOD(B2,60),"m")'
    ws["B4"] = f"=F{TOTAL_ROW}"          # this week's total minutes (col F)
    ws["B5"] = "=B4/60"
    ws["B6"] = "=B4/7/60"               # rolling 7-day daily avg
    ws["B7"] = f"=C{HOURS_ROW}"         # total hours of input

    # ── Conditional formatting ────────────────────────────────

    # Progress bar on % Complete column (E), data rows only
    data_bar = DataBarRule(
        start_type="num", start_value=0,
        end_type="num",   end_value=1,
        color="63BE7B",
    )
    ws.conditional_formatting.add(f"E{DATA_START_ROW}:E{TOTAL_ROW}", data_bar)

    # Colour daily-avg cell green (≥ target) or red (< target)
    avg_cell    = "B6"
    target_cell = "B1"
    green_fill  = PatternFill(start_color="C6EFCE", fill_type="solid")
    red_fill    = PatternFill(start_color="FFC7CE", fill_type="solid")

    ws.conditional_formatting.add(avg_cell, FormulaRule(
        formula=[f"{avg_cell}>={target_cell}"],
        stopIfTrue=True,
        fill=green_fill,
    ))
    ws.conditional_formatting.add(avg_cell, FormulaRule(
        formula=[f"{avg_cell}<{target_cell}"],
        stopIfTrue=True,
        fill=red_fill,
    ))


# ────────────────────────────────────────────────────────────
#  Main
# ────────────────────────────────────────────────────────────

if __name__ == "__main__":
    wb = create_or_load_workbook()
    ensure_manual_inputs_sheet(wb)

    playlist_metas: list[dict] = []
    existing_sheets: set = set(wb.sheetnames)

    for chan in CHANNELS:
        try:
            channel_id = resolve_channel_id(chan)
        except ValueError as e:
            print(f"[SKIP] {chan}: {e}")
            continue

        playlists = get_playlists(channel_id)
        print(f"[{chan}] Found {len(playlists)} playlist(s).")

        for p in playlists:
            videos = get_videos_in_playlist(p["id"])
            if not videos:
                print(f"  [SKIP] '{p['title']}' — empty playlist.")
                continue

            # Batch-fetch all video durations for this playlist
            ids      = [v["id"] for v in videos]
            durations = get_video_durations(ids)
            for v in videos:
                v["duration"] = durations.get(v["id"], 0.0)

            meta = create_playlist_sheet(wb, chan, p["title"], videos, existing_sheets)
            if meta:
                playlist_metas.append(meta)
                existing_sheets.add(meta["sheet_name"])
                print(f"  [OK] '{meta['sheet_name']}' — {meta['total_videos']} videos.")

    create_dashboard(wb, playlist_metas)
    wb.save(OUTPUT_FILE)
    print(f"\nSaved tracker → {OUTPUT_FILE}")