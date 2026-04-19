"""
Concept2 Logbook API — Full Workout Exporter
=============================================
Authenticates via OAuth2 (Authorization Code flow), fetches all paginated
workout results, parses them into a Pandas DataFrame, computes summary
statistics, and exports to a styled Excel workbook with charts.

Setup
-----
1. Register your application at https://log.concept2.com/developers/home
   - Redirect URI: http://localhost:8080/callback
2. Install dependencies:
       pip install requests requests-oauthlib pandas openpyxl
3. Set environment variables (or edit CREDENTIALS below):
       C2_CLIENT_ID=your_client_id
       C2_CLIENT_SECRET=your_client_secret
4. Run:
       python concept2_logbook.py

The script will open your browser for OAuth approval, then fetch all
workouts and write concept2_workouts.xlsx to the current directory.
"""

import os
import sys
import json
import math
import threading
import webbrowser
from dotenv import load_dotenv

from datetime import datetime, date
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs, urlencode

import requests
from requests_oauthlib import OAuth2Session
import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers as xl_numbers
)
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

load_dotenv()

# ─────────────────────────────────────────────
# CREDENTIALS  (override via environment vars)
# ─────────────────────────────────────────────
CLIENT_ID     = os.getenv("C2_CLIENT_ID",     "YOUR_CLIENT_ID")
CLIENT_SECRET = os.getenv("C2_CLIENT_SECRET", "YOUR_CLIENT_SECRET")

REDIRECT_URI = "http://localhost:8000/callback"

REDIRECT_URI = "http://localhost:8000/callback"
SCOPE        = "user:read,results:read"
AUTHORIZATION_URL = "https://log.concept2.com/oauth/authorize"
TOKEN_URL         = "https://log.concept2.com/oauth/access_token"
API_BASE          = "https://log.concept2.com/api"
OUTPUT_FILE       = "concept2_workouts.xlsx"

# Design palette (Nexus / Concept2 teal accent)
TEAL       = "01696F"
DARK_TEAL  = "0C4E54"
LIGHT_TEAL = "B2D8DA"
HEADER_BG  = TEAL
HEADER_FG  = "FFFFFF"
SUMMARY_BG = "F0F7F8"
BORDER_COL = "D4D1CA"
TEXT_DARK  = "28251D"
MUTED      = "7A7974"

# Chart color sequence
CHART_COLORS = ["20808D", "A84B2F", "1B474D", "BCE2E7", "944454", "FFC553"]


# ─────────────────────────────────────────────────────────────────────────────
# 1.  OAUTH2 AUTHENTICATION
# ─────────────────────────────────────────────────────────────────────────────

class _CallbackHandler(BaseHTTPRequestHandler):
    """Tiny HTTP handler that captures the OAuth2 callback code."""
    auth_code = None
    error     = None

    def do_GET(self):
        params = parse_qs(urlparse(self.path).query)
        if "code" in params:
            _CallbackHandler.auth_code = params["code"][0]
            self._respond("Authorization successful! You can close this tab.")
        elif "error" in params:
            _CallbackHandler.error = params.get("error_description", ["Unknown error"])[0]
            self._respond("Authorization failed. Check the terminal.")
        else:
            self._respond("Unexpected callback.")

    def _respond(self, msg: str):
        body = f"<html><body><h2>{msg}</h2></body></html>".encode()
        self.send_response(200)
        self.send_header("Content-Type", "text/html")
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *args):  # suppress request logs
        pass


def _run_callback_server(server: HTTPServer):
    """Serve exactly one request then shut down."""
    server.handle_request()


def authenticate() -> str:
    """
    Run the OAuth2 Authorization Code flow.

    Returns
    -------
    str
        A valid Bearer access token.
    """
    if CLIENT_ID == "YOUR_CLIENT_ID":
        sys.exit(
            "\n[ERROR] Set C2_CLIENT_ID and C2_CLIENT_SECRET as environment "
            "variables (or edit the CREDENTIALS section at the top of this script).\n"
        )

    os.environ.setdefault("OAUTHLIB_INSECURE_TRANSPORT", "1")  # localhost redirect

    oauth = OAuth2Session(CLIENT_ID, redirect_uri=REDIRECT_URI, scope=SCOPE)
    authorization_url, state = oauth.authorization_url(AUTHORIZATION_URL)

    # Start local callback server in a background thread
    server = HTTPServer(("localhost", 8000), _CallbackHandler)
    thread = threading.Thread(target=_run_callback_server, args=(server,))
    thread.daemon = True
    thread.start()

    print(f"\nOpening browser for Concept2 authorization…\n{authorization_url}\n")
    webbrowser.open(authorization_url)

    thread.join(timeout=120)
    server.server_close()

    if _CallbackHandler.error:
        sys.exit(f"[ERROR] OAuth error: {_CallbackHandler.error}")
    if not _CallbackHandler.auth_code:
        sys.exit("[ERROR] No authorization code received within 120 seconds.")

    # Exchange code for token
    token = oauth.fetch_token(
        TOKEN_URL,
        code=_CallbackHandler.auth_code,
        client_secret=CLIENT_SECRET,
        include_client_id=True,
    )
    access_token = token["access_token"]
    print("[✓] Authenticated successfully.\n")
    return access_token


# ─────────────────────────────────────────────────────────────────────────────
# 2.  DATA FETCHING
# ─────────────────────────────────────────────────────────────────────────────

def _api_headers(token: str) -> dict:
    return {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.c2logbook.v1+json",
        "Content-Type": "application/json",
        "X-Client-Version": "1.0.0",
    }


def fetch_user(token: str) -> dict:
    """Fetch the authenticated user's profile."""
    resp = requests.get(f"{API_BASE}/users/me", headers=_api_headers(token))
    resp.raise_for_status()
    return resp.json()["data"]


def fetch_all_results(token: str) -> list[dict]:
    """
    Fetch every page of workout results for the authenticated user.
    Uses max per_page (250) for efficiency.

    Returns
    -------
    list[dict]
        Raw result dicts as returned by the API.
    """
    url = f"{API_BASE}/users/me/results"
    params = {"per_page": 250}
    headers = _api_headers(token)
    all_results = []
    page = 1

    while url:
        print(f"  Fetching page {page}…", end="\r")
        resp = requests.get(url, headers=headers, params=params if page == 1 else None)
        resp.raise_for_status()
        payload = resp.json()

        data = payload.get("data", [])
        all_results.extend(data)

        pagination = payload.get("meta", {}).get("pagination", {})
        url = pagination.get("links", {}).get("next")
        page += 1

    print(f"  Fetched {len(all_results)} total workouts.     ")
    return all_results


def fetch_splits(token: str, result_id: int) -> list[dict]:
    """
    Fetch stroke-level / split data for a single result.
    Falls back gracefully if the endpoint returns nothing useful.
    """
    url = f"{API_BASE}/users/me/results/{result_id}"
    resp = requests.get(url, headers=_api_headers(token))
    if resp.status_code != 200:
        return []
    data = resp.json().get("data", {})
    return data.get("splits", []) or data.get("intervals", [])


# ─────────────────────────────────────────────────────────────────────────────
# 3.  PARSING
# ─────────────────────────────────────────────────────────────────────────────

def _tenths_to_mmss(tenths: int | None) -> str | None:
    """Convert time in tenths of a second to M:SS.t string."""
    if tenths is None:
        return None
    total_sec = tenths / 10
    minutes   = int(total_sec // 60)
    seconds   = total_sec - minutes * 60
    return f"{minutes}:{seconds:04.1f}"


def _pace_per_500m(distance_m: float | None, time_tenths: int | None) -> str | None:
    """
    Return the split pace (time per 500 m) as a M:SS.t string.
    Formula: pace_tenths = (time_tenths / distance_m) * 500
    """
    if not distance_m or not time_tenths or distance_m == 0:
        return None
    pace_tenths = (time_tenths / distance_m) * 500
    return _tenths_to_mmss(int(round(pace_tenths)))


def _pace_seconds(distance_m: float | None, time_tenths: int | None) -> float | None:
    """Return pace per 500 m in fractional seconds (for averaging)."""
    if not distance_m or not time_tenths or distance_m == 0:
        return None
    return (time_tenths / distance_m) * 500 / 10


def parse_results(raw: list[dict]) -> pd.DataFrame:
    """
    Parse raw API result list into a tidy Pandas DataFrame.

    Columns produced
    ----------------
    id, date, type, workout_type, distance_m, time_tenths, time_formatted,
    pace_per_500m, pace_seconds, stroke_rate, calories, watts, heart_rate_avg,
    heart_rate_max, heart_rate_min, split_count, source, weight_class,
    verified, ranked, comments
    """
    rows = []
    for r in raw:
        # Core fields
        dist    = r.get("distance")          # metres
        time_t  = r.get("time")              # tenths of a second
        hr_obj  = r.get("heart_rate") or {}
        splits  = r.get("splits")  or r.get("intervals") or []

        rows.append({
            "id":              r.get("id"),
            "date":            pd.to_datetime(r.get("date"), errors="coerce"),
            "type":            r.get("type"),
            "workout_type":    r.get("workout_type"),
            "distance_m":      dist,
            "time_tenths":     time_t,
            "time_formatted":  r.get("time_formatted"),
            "pace_per_500m":   _pace_per_500m(dist, time_t),
            "pace_seconds":    _pace_seconds(dist, time_t),
            "stroke_rate":     r.get("stroke_rate"),
            "calories":        r.get("calories"),
            "watts":           r.get("watts"),
            "heart_rate_avg":  hr_obj.get("average") if isinstance(hr_obj, dict) else None,
            "heart_rate_max":  hr_obj.get("max")     if isinstance(hr_obj, dict) else None,
            "heart_rate_min":  hr_obj.get("min")     if isinstance(hr_obj, dict) else None,
            "split_count":     len(splits),
            "source":          r.get("source"),
            "weight_class":    r.get("weight_class"),
            "verified":        r.get("verified"),
            "ranked":          r.get("ranked"),
            "comments":        r.get("comments"),
        })

    df = pd.DataFrame(rows)
    if not df.empty:
        df.sort_values("date", ascending=True, inplace=True)
        df.reset_index(drop=True, inplace=True)
    return df


# ─────────────────────────────────────────────────────────────────────────────
# 4.  SUMMARY STATISTICS
# ─────────────────────────────────────────────────────────────────────────────

def compute_summary(df: pd.DataFrame, user: dict) -> dict:
    """
    Compute summary statistics from the parsed DataFrame.

    Returns a dict ready to be written as a summary sheet.
    """
    if df.empty:
        return {}

    rower_df = df[df["type"] == "rower"]

    total_dist      = df["distance_m"].sum()
    total_time_s    = (df["time_tenths"].sum() or 0) / 10
    avg_pace_s      = df["pace_seconds"].dropna().mean()
    avg_pace_str    = _tenths_to_mmss(int(round(avg_pace_s * 10))) if avg_pace_s else "N/A"
    best_pace_s     = df["pace_seconds"].dropna().min()
    best_pace_str   = _tenths_to_mmss(int(round(best_pace_s * 10))) if best_pace_s else "N/A"
    longest_m       = df["distance_m"].max()
    avg_hr          = df["heart_rate_avg"].dropna().mean()
    max_hr          = df["heart_rate_max"].dropna().max()
    total_calories  = df["calories"].dropna().sum()
    type_counts     = df["type"].value_counts().to_dict()
    workout_days    = df["date"].dt.date.nunique()
    date_range_days = (df["date"].max() - df["date"].min()).days + 1 if len(df) > 1 else 1

    # Longest streak (consecutive days)
    day_set = sorted(df["date"].dt.date.unique())
    streak = max_streak = cur = 1
    for i in range(1, len(day_set)):
        if (day_set[i] - day_set[i-1]).days == 1:
            cur += 1
            max_streak = max(max_streak, cur)
        else:
            cur = 1

    hours   = int(total_time_s // 3600)
    minutes = int((total_time_s % 3600) // 60)
    seconds = int(total_time_s % 60)

    return {
        "Athlete":              f"{user.get('first_name', '')} {user.get('last_name', '')}".strip() or user.get("username", ""),
        "Username":             user.get("username"),
        "Country":              user.get("country"),
        "Total Workouts":       len(df),
        "Active Days":          workout_days,
        "Longest Streak (days)": max_streak,
        "Date Range":           f"{df['date'].min().strftime('%Y-%m-%d')} → {df['date'].max().strftime('%Y-%m-%d')}",
        "Total Distance (m)":   int(total_dist),
        "Total Distance (km)":  round(total_dist / 1000, 1),
        "Total Time":           f"{hours}h {minutes}m {seconds}s",
        "Avg Pace /500m":       avg_pace_str,
        "Best Pace /500m":      best_pace_str,
        "Longest Single (m)":   int(longest_m) if pd.notna(longest_m) else "N/A",
        "Total Calories":       int(total_calories) if total_calories else "N/A",
        "Avg Heart Rate":       f"{avg_hr:.0f} bpm" if pd.notna(avg_hr) else "N/A",
        "Max Heart Rate":       f"{max_hr:.0f} bpm" if pd.notna(max_hr) else "N/A",
        "Rower Workouts":       type_counts.get("rower", 0),
        "SkiErg Workouts":      type_counts.get("skierg", 0),
        "BikeErg Workouts":     type_counts.get("bike", 0) + type_counts.get("bikeerg", 0),
    }


# ─────────────────────────────────────────────────────────────────────────────
# 5.  EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────

def _header_font(bold=True, color=HEADER_FG, size=10):
    return Font(name="Calibri", bold=bold, color=color, size=size)

def _body_font(bold=False, color=TEXT_DARK, size=10):
    return Font(name="Calibri", bold=bold, color=color, size=size)

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)

def _thin_border() -> Border:
    s = Side(style="thin", color=BORDER_COL)
    return Border(left=s, right=s, top=s, bottom=s)

def _center() -> Alignment:
    return Alignment(horizontal="center", vertical="center")

def _right() -> Alignment:
    return Alignment(horizontal="right", vertical="center")

def _left(indent=1) -> Alignment:
    return Alignment(horizontal="left", vertical="center", indent=indent)


def _write_header_row(ws, row: int, cols: list[str], bg=HEADER_BG, fg=HEADER_FG):
    for c_idx, col_name in enumerate(cols, start=2):
        cell = ws.cell(row=row, column=c_idx, value=col_name)
        cell.font      = _header_font(color=fg)
        cell.fill      = _fill(bg)
        cell.alignment = _center()
        cell.border    = _thin_border()


def build_summary_sheet(wb: Workbook, stats: dict):
    ws = wb.create_sheet("Summary")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 22
    ws.row_dimensions[1].height = 8

    # Title
    ws.merge_cells("B2:C2")
    title = ws["B2"]
    title.value     = "Concept2 Logbook — Workout Summary"
    title.font      = Font(name="Calibri", bold=True, size=14, color=DARK_TEAL)
    title.alignment = _center()
    ws.row_dimensions[2].height = 30

    ws.merge_cells("B3:C3")
    sub = ws["B3"]
    sub.value     = f"Generated {date.today().strftime('%B %d, %Y')}"
    sub.font      = _body_font(color=MUTED, size=9)
    sub.alignment = _center()

    row = 5
    for key, val in stats.items():
        label_cell = ws.cell(row=row, column=2, value=key)
        label_cell.font      = _body_font(bold=True, color=DARK_TEAL)
        label_cell.fill      = _fill(SUMMARY_BG)
        label_cell.alignment = _left()
        label_cell.border    = _thin_border()

        val_cell = ws.cell(row=row, column=3, value=val)
        val_cell.font      = _body_font()
        val_cell.alignment = _right()
        val_cell.border    = _thin_border()

        ws.row_dimensions[row].height = 18
        row += 1


def build_workouts_sheet(wb: Workbook, df: pd.DataFrame):
    ws = wb.create_sheet("Workouts")
    ws.column_dimensions["A"].width = 3
    ws.freeze_panes = "B2"

    col_defs = [
        # (header,            df_col,         fmt,              min_w)
        ("Date",              "date",          "YYYY-MM-DD",     14),
        ("Type",              "type",          None,             12),
        ("Workout Type",      "workout_type",  None,             18),
        ("Distance (m)",      "distance_m",    "#,##0",          14),
        ("Time",              "time_formatted",None,             12),
        ("Pace /500m",        "pace_per_500m", None,             12),
        ("Stroke Rate",       "stroke_rate",   "#,##0",          13),
        ("Calories",          "calories",      "#,##0",          12),
        ("Watts",             "watts",         "#,##0",          10),
        ("Avg HR (bpm)",      "heart_rate_avg","#,##0",          13),
        ("Max HR (bpm)",      "heart_rate_max","#,##0",          13),
        ("Splits",            "split_count",   "#,##0",          10),
        ("Source",            "source",        None,             12),
        ("Verified",          "verified",      None,             10),
        ("Comments",          "comments",      None,             24),
    ]

    headers = [c[0] for c in col_defs]
    _write_header_row(ws, 1, headers)
    ws.row_dimensions[1].height = 22

    for r_idx, (_, row_data) in enumerate(df.iterrows(), start=2):
        for c_idx, (_, df_col, fmt, _) in enumerate(col_defs, start=2):
            val = row_data.get(df_col)
            if pd.isna(val) if not isinstance(val, str) else val is None:
                val = None
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font      = _body_font()
            cell.alignment = _right() if fmt else _center()
            cell.border    = _thin_border()
            if fmt:
                cell.number_format = fmt
            if r_idx % 2 == 0:
                cell.fill = _fill("F9F8F5")

    # Column widths
    for c_idx, (_, _, _, min_w) in enumerate(col_defs, start=2):
        col_letter = get_column_letter(c_idx)
        max_len    = max_w = 0
        for row in ws.iter_rows(min_col=c_idx, max_col=c_idx):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, min_w), 40)

    # Excel table
    last_row = len(df) + 1
    last_col = get_column_letter(len(col_defs) + 1)
    tbl = Table(
        displayName="WorkoutsData",
        ref=f"B1:{last_col}{last_row}",
    )
    tbl.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)


def build_monthly_sheet(wb: Workbook, df: pd.DataFrame):
    """Aggregate distance and workout count by month."""
    ws = wb.create_sheet("Monthly Stats")
    ws.column_dimensions["A"].width = 3
    ws.row_dimensions[1].height = 8

    ws.merge_cells("B2:G2")
    t = ws["B2"]
    t.value     = "Monthly Training Summary"
    t.font      = Font(name="Calibri", bold=True, size=13, color=DARK_TEAL)
    t.alignment = _center()
    ws.row_dimensions[2].height = 26

    df2 = df.copy()
    df2["month"] = df2["date"].dt.to_period("M")
    monthly = (
        df2.groupby("month")
           .agg(
               workouts=("id", "count"),
               total_dist=("distance_m", "sum"),
               avg_pace=("pace_seconds", "mean"),
               avg_hr=("heart_rate_avg", "mean"),
           )
           .reset_index()
    )
    monthly["month_str"] = monthly["month"].astype(str)
    monthly["avg_pace_str"] = monthly["avg_pace"].apply(
        lambda s: _tenths_to_mmss(int(round(s * 10))) if pd.notna(s) else None
    )

    headers = ["Month", "Workouts", "Total Distance (m)", "Avg Pace /500m", "Avg HR (bpm)"]
    _write_header_row(ws, 4, headers, bg=TEAL, fg="FFFFFF")
    ws.row_dimensions[4].height = 20

    data_start = 5
    for r_idx, row_data in enumerate(monthly.itertuples(), start=data_start):
        vals = [
            row_data.month_str,
            row_data.workouts,
            row_data.total_dist,
            row_data.avg_pace_str,
            round(row_data.avg_hr, 1) if pd.notna(row_data.avg_hr) else None,
        ]
        for c_idx, val in enumerate(vals, start=2):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font      = _body_font()
            cell.border    = _thin_border()
            cell.alignment = _right() if c_idx > 2 else _center()
            if c_idx == 4:
                cell.number_format = "#,##0"
            if r_idx % 2 == 0:
                cell.fill = _fill(SUMMARY_BG)

    last_data_row = data_start + len(monthly) - 1
    n_months      = len(monthly)

    # ── Chart 1: Total Distance per Month ────────────────────────────────────
    chart1 = BarChart()
    chart1.type    = "col"
    chart1.grouping = "clustered"
    chart1.title   = "Total Distance per Month (m)"
    chart1.y_axis.title = "Distance (m)"
    chart1.x_axis.title = "Month"
    chart1.style   = 2
    chart1.width   = 20
    chart1.height  = 12

    dist_data = Reference(ws, min_col=4, max_col=4,
                          min_row=4, max_row=last_data_row)
    cats      = Reference(ws, min_col=2, max_col=2,
                          min_row=data_start, max_row=last_data_row)
    chart1.add_data(dist_data, titles_from_data=True)
    chart1.set_categories(cats)
    chart1.series[0].graphicalProperties.solidFill = CHART_COLORS[0]
    chart1.series[0].graphicalProperties.line.solidFill = CHART_COLORS[0]

    chart_row1 = last_data_row + 3
    ws.add_chart(chart1, f"B{chart_row1}")

    # ── Chart 2: Workout Count per Month ─────────────────────────────────────
    chart2 = LineChart()
    chart2.title   = "Workout Count per Month"
    chart2.y_axis.title = "Workouts"
    chart2.x_axis.title = "Month"
    chart2.style   = 2
    chart2.width   = 20
    chart2.height  = 10

    wkt_data = Reference(ws, min_col=3, max_col=3,
                         min_row=4, max_row=last_data_row)
    chart2.add_data(wkt_data, titles_from_data=True)
    chart2.set_categories(cats)
    chart2.series[0].graphicalProperties.line.solidFill = CHART_COLORS[1]
    chart2.series[0].graphicalProperties.line.width = 20000  # 2pt in EMUs

    # Estimate rows consumed by chart1 (≈2 rows/cm at default height)
    chart1_rows = math.ceil(chart1.height * 2)
    chart_row2  = chart_row1 + chart1_rows + 2
    ws.add_chart(chart2, f"B{chart_row2}")

    # Auto-fit columns
    for c_idx, min_w in zip(range(2, 7), [14, 12, 18, 14, 13]):
        col_letter = get_column_letter(c_idx)
        ws.column_dimensions[col_letter].width = min_w


def build_charts_sheet(wb: Workbook, df: pd.DataFrame):
    """Additional charts: distance over time, pace trend, HR trend."""
    ws = wb.create_sheet("Trends")
    ws.column_dimensions["A"].width = 3
    ws.row_dimensions[1].height = 8

    ws.merge_cells("B2:D2")
    t = ws["B2"]
    t.value     = "Workout Trends Over Time"
    t.font      = Font(name="Calibri", bold=True, size=13, color=DARK_TEAL)
    t.alignment = _center()
    ws.row_dimensions[2].height = 26

    # Write a compact daily data table for charting (date, distance, pace, HR)
    df2 = df[["date", "distance_m", "pace_seconds", "heart_rate_avg"]].copy()
    df2 = df2.dropna(subset=["date"]).sort_values("date")
    df2["date_str"] = df2["date"].dt.strftime("%Y-%m-%d")

    headers = ["Date", "Distance (m)", "Pace (s/500m)", "Heart Rate (bpm)"]
    _write_header_row(ws, 4, headers, bg=DARK_TEAL, fg="FFFFFF")
    ws.row_dimensions[4].height = 20

    data_start = 5
    for r_idx, row_data in enumerate(df2.itertuples(), start=data_start):
        ws.cell(row=r_idx, column=2, value=row_data.date_str).font = _body_font()
        ws.cell(row=r_idx, column=3, value=row_data.distance_m   if pd.notna(row_data.distance_m)   else None).font = _body_font()
        ws.cell(row=r_idx, column=4, value=round(row_data.pace_seconds, 2) if pd.notna(row_data.pace_seconds) else None).font = _body_font()
        ws.cell(row=r_idx, column=5, value=round(row_data.heart_rate_avg, 1) if pd.notna(row_data.heart_rate_avg) else None).font = _body_font()
        for c in range(2, 6):
            ws.cell(row=r_idx, column=c).border    = _thin_border()
            ws.cell(row=r_idx, column=c).alignment = _right() if c > 2 else _center()

    last_row = data_start + len(df2) - 1
    cats = Reference(ws, min_col=2, min_row=data_start, max_row=last_row)

    # ── Chart A: Distance per Workout ─────────────────────────────────────────
    chart_a = LineChart()
    chart_a.title  = "Distance per Workout (m)"
    chart_a.y_axis.title = "Distance (m)"
    chart_a.style  = 2
    chart_a.width  = 24
    chart_a.height = 12

    dist_ref = Reference(ws, min_col=3, max_col=3, min_row=4, max_row=last_row)
    chart_a.add_data(dist_ref, titles_from_data=True)
    chart_a.set_categories(cats)
    chart_a.series[0].graphicalProperties.line.solidFill = CHART_COLORS[0]
    chart_a.series[0].graphicalProperties.line.width     = 15000

    chart_row_a = last_row + 3
    ws.add_chart(chart_a, f"B{chart_row_a}")

    # ── Chart B: Pace Trend ────────────────────────────────────────────────────
    chart_b = LineChart()
    chart_b.title  = "Pace per 500m Over Time (lower = faster)"
    chart_b.y_axis.title = "Seconds per 500m"
    chart_b.style  = 2
    chart_b.width  = 24
    chart_b.height = 10

    pace_ref = Reference(ws, min_col=4, max_col=4, min_row=4, max_row=last_row)
    chart_b.add_data(pace_ref, titles_from_data=True)
    chart_b.set_categories(cats)
    chart_b.series[0].graphicalProperties.line.solidFill = CHART_COLORS[1]
    chart_b.series[0].graphicalProperties.line.width     = 15000

    chart_row_b = chart_row_a + math.ceil(chart_a.height * 2) + 2
    ws.add_chart(chart_b, f"B{chart_row_b}")

    # ── Chart C: Heart Rate Trend ─────────────────────────────────────────────
    hr_data = df2["heart_rate_avg"].dropna()
    if len(hr_data) >= 2:
        chart_c = LineChart()
        chart_c.title  = "Average Heart Rate per Workout (bpm)"
        chart_c.y_axis.title = "BPM"
        chart_c.style  = 2
        chart_c.width  = 24
        chart_c.height = 10

        hr_ref = Reference(ws, min_col=5, max_col=5, min_row=4, max_row=last_row)
        chart_c.add_data(hr_ref, titles_from_data=True)
        chart_c.set_categories(cats)
        chart_c.series[0].graphicalProperties.line.solidFill = CHART_COLORS[4]
        chart_c.series[0].graphicalProperties.line.width     = 15000

        chart_row_c = chart_row_b + math.ceil(chart_b.height * 2) + 2
        ws.add_chart(chart_c, f"B{chart_row_c}")

    for c_idx, w in zip(range(2, 6), [14, 14, 14, 16]):
        ws.column_dimensions[get_column_letter(c_idx)].width = w


def write_excel(df: pd.DataFrame, stats: dict, filepath: str):
    """Build and save the full workbook."""
    wb = Workbook()
    wb.remove(wb.active)  # remove default sheet

    build_summary_sheet(wb, stats)
    build_workouts_sheet(wb, df)
    build_monthly_sheet(wb, df)
    build_charts_sheet(wb, df)

    # Sheet index on Summary (hyperlinks to each sheet)
    ws_sum = wb["Summary"]
    start_row = len(stats) + 7
    ws_sum.cell(row=start_row, column=2, value="Quick Navigation").font = Font(
        name="Calibri", bold=True, color=DARK_TEAL, size=10
    )
    for i, sname in enumerate(["Workouts", "Monthly Stats", "Trends"], start=1):
        r = start_row + i
        cell = ws_sum.cell(row=r, column=2, value=sname)
        cell.hyperlink = openpyxl.worksheet.hyperlink.Hyperlink(
            ref=cell.coordinate, location=f"'{sname}'!A1"
        )
        cell.font = Font(name="Calibri", color="0000FF", underline="single", size=10)

    # Footer
    footer_row = start_row + 6
    ws_sum.cell(row=footer_row, column=2,
                value="Source: Concept2 Logbook API  |  https://log.concept2.com/developers/documentation/"
    ).font = _body_font(color=MUTED, size=8)

    wb.save(filepath)
    print(f"[✓] Saved workbook to: {filepath}")


# ─────────────────────────────────────────────────────────────────────────────
# 6.  MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    print("=" * 55)
    print("  Concept2 Logbook — Workout Exporter")
    print("=" * 55)

    # Authenticate
    token = authenticate()

    # Fetch user profile
    print("Fetching user profile…")
    user = fetch_user(token)
    print(f"  Logged in as: {user.get('first_name', '')} {user.get('last_name', '')} ({user.get('username', '')})")

    # Fetch workouts
    print("Fetching workout results…")
    raw_results = fetch_all_results(token)

    if not raw_results:
        print("[!] No workout results found for this account.")
        return

    # Parse
    print("Parsing results…")
    df = parse_results(raw_results)
    print(f"  Parsed {len(df)} workouts spanning "
          f"{df['date'].min().strftime('%Y-%m-%d')} → {df['date'].max().strftime('%Y-%m-%d')}")

    # Summary stats
    print("Computing summary statistics…")
    stats = compute_summary(df, user)
    for k, v in stats.items():
        print(f"  {k:<30} {v}")

    # Export
    print(f"\nBuilding Excel workbook…")
    write_excel(df, stats, OUTPUT_FILE)

    print("\nDone.")


if __name__ == "__main__":
    main()
