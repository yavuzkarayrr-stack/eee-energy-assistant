import csv
import datetime
import io
import json
import os
import re
import socket
import sys
import threading
import webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
# Round 1 safe-delivery default: synthetic, zero-PII sample reservation workbook
EXCEL_PATH = BASE_DIR / "data" / "sample_url_reservation_anon.xlsx"
PORT = int(os.environ.get("PORT", 8000))
IS_CLOUD = bool(os.environ.get("PORT") or os.environ.get("RENDER") or os.environ.get("RAILWAY_ENVIRONMENT"))
APP_PATH = "/web/energy_cost_anomaly_fixed.html"

WEEKDAYS_EN = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
DAY_ALIASES = {
    "monday": "Monday", "mon": "Monday", "pazartesi": "Monday", "pzt": "Monday",
    "tuesday": "Tuesday", "tue": "Tuesday", "sali": "Tuesday", "sal": "Tuesday",
    "wednesday": "Wednesday", "wed": "Wednesday", "carsamba": "Wednesday", "car": "Wednesday",
    "thursday": "Thursday", "thu": "Thursday", "persembe": "Thursday", "per": "Thursday",
    "friday": "Friday", "fri": "Friday", "cuma": "Friday", "cum": "Friday",
    "saturday": "Saturday", "sat": "Saturday", "cumartesi": "Saturday", "cmt": "Saturday",
    "sunday": "Sunday", "sun": "Sunday", "pazar": "Sunday", "paz": "Sunday",
}
MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
    "oca": 1, "sub": 2, "nis": 4, "haz": 6, "tem": 7, "agu": 8,
    "eyl": 9, "eki": 10, "kas": 11, "ara": 12,
}
PUBLIC_KEYWORDS = ("event", "ieee", "soldering", "workshop", "etkinlik", "sinav", "exam", "ders", "seminar")
EMPTY_TOKENS = {"", "0", "-", "boş", "bos", "none", "null", "empty"}


def normalize_text(text: str) -> str:
    return (
        str(text or "")
        .lower()
        .replace("ı", "i")
        .replace("ş", "s")
        .replace("ğ", "g")
        .replace("ü", "u")
        .replace("ö", "o")
        .replace("ç", "c")
    )


def is_public_event(text: str) -> bool:
    t = normalize_text(text).strip()
    if not t or re.search(r"\b\d{7,12}\b", t):
        return False
    words = re.findall(r"[a-z0-9]+", t)
    return any(k in words or (len(k) >= 5 and k in t) for k in PUBLIC_KEYWORDS)


def parse_month_day(raw_text: str):
    clean = normalize_text(raw_text).replace(".", " ").strip()
    if not clean:
        return None
    m1 = re.search(r"\b([a-z]{3,})\s+(\d{1,2})\b", clean)
    if m1:
        mon = MONTH_MAP.get(m1.group(1)[:3])
        day = int(m1.group(2))
        if mon and 1 <= day <= 31:
            return mon, day
    m2 = re.search(r"\b(\d{1,2})\s+([a-z]{3,})\b", clean)
    if m2:
        day = int(m2.group(1))
        mon = MONTH_MAP.get(m2.group(2)[:3])
        if mon and 1 <= day <= 31:
            return mon, day
    return None


def infer_monday_year(first_date_text: str) -> int:
    md = parse_month_day(first_date_text)
    if not md:
        return 2026
    mon, day = md
    for yr in (2026, 2025, 2024, 2023, 2022, 2027, 2021):
        try:
            if datetime.date(yr, mon, day).weekday() == 0:
                return yr
        except ValueError:
            continue
    return 2026


def resolve_weekday(raw_date: str, inferred_year: int, fallback_idx: int) -> str:
    clean = normalize_text(raw_date).replace(".", " ").strip()
    if clean in DAY_ALIASES:
        return DAY_ALIASES[clean]
    for k, v in DAY_ALIASES.items():
        if clean.startswith(k):
            return v
    md = parse_month_day(raw_date)
    if md:
        try:
            dt = datetime.date(inferred_year, md[0], md[1])
            return WEEKDAYS_EN[dt.weekday()]
        except ValueError:
            pass
    return WEEKDAYS_EN[fallback_idx % 7]


def build_merged_map(ws, max_r: int = 260, max_c: int = 30):
    merged = {}
    for rng in ws.merged_cells.ranges:
        if rng.min_row > max_r or rng.min_col > max_c:
            continue
        top_val = ws.cell(rng.min_row, rng.min_col).value
        if top_val is None:
            continue
        for r in range(rng.min_row, min(rng.max_row, max_r) + 1):
            for c in range(rng.min_col, min(rng.max_col, max_c) + 1):
                merged[(r, c)] = top_val
    return merged


def find_sheet_layout(ws):
    max_r = min(ws.max_row, 15)
    max_c = min(ws.max_column, 30)
    for r in range(1, max_r + 1):
        bench_cols = {}
        for c in range(1, max_c + 1):
            val = ws.cell(r, c).value
            if val is None:
                continue
            m = re.search(r"(?:desk|bench|masa)\s*#?\s*([1-8])", normalize_text(val).strip())
            if m:
                b = int(m.group(1))
                bench_cols.setdefault(b, []).append(c)
        if len(bench_cols) >= 2:
            return r, dict(sorted(bench_cols.items()))
    return None, {}


def extract_sheet_rows(ws, week_tag: str = "all", table_mode: str = "both"):
    """Read worksheet rows and mask all personal cells into '0'/'1' or public event names.
    If multiple weeks are stacked vertically in a single sheet, keep only the latest 7-day block.
    """
    header_row, bench_cols = find_sheet_layout(ws)
    if header_row is None:
        return [], []

    benches = sorted(bench_cols.keys())
    first_table_start = min(cols[0] for cols in bench_cols.values())
    slot_col = max(1, first_table_start - 1)
    date_col = max(1, first_table_start - 2)

    max_scan_row = min(ws.max_row, 260)
    merged_map = build_merged_map(ws, max_r=max_scan_row, max_c=min(ws.max_column, 30))

    def get_cell(r: int, c: int):
        v = ws.cell(r, c).value
        if v is None and (r, c) in merged_map:
            return merged_map[(r, c)]
        return v

    first_date_str = ""
    for r in range(header_row + 1, max_scan_row + 1):
        dv = get_cell(r, date_col)
        if dv is not None and str(dv).strip():
            if isinstance(dv, (datetime.datetime, datetime.date)):
                first_date_str = dv.strftime("%b %d")
            else:
                first_date_str = str(dv).strip()
            break

    inferred_year = infer_monday_year(first_date_str)

    day_blocks = []
    current_date = ""

    for r in range(header_row + 1, max_scan_row + 1):
        raw_slot = get_cell(r, slot_col)
        if raw_slot is None or not str(raw_slot).strip():
            continue
        slot_str = str(raw_slot).strip()
        if not re.search(r"\d", slot_str):
            continue

        raw_date = get_cell(r, date_col)
        if raw_date is not None and str(raw_date).strip():
            if isinstance(raw_date, (datetime.datetime, datetime.date)):
                date_str = raw_date.strftime("%b. %d")
            else:
                date_str = str(raw_date).strip()
            if date_str != current_date:
                current_date = date_str
                day_blocks.append((current_date, []))

        if not current_date or not day_blocks:
            continue

        day_idx = len(day_blocks) - 1
        weekday_en = resolve_weekday(current_date, inferred_year, day_idx)

        event_text = None
        anon_cells = []
        for b in benches:
            cols = bench_cols[b]
            if table_mode == "advance":
                selected_cols = cols[:1]
            elif table_mode == "daily":
                selected_cols = cols[-1:]
            else:
                selected_cols = cols

            occupied = False
            for c in selected_cols:
                v = get_cell(r, c)
                s = "" if v is None else str(v).strip()
                if not s or normalize_text(s) in EMPTY_TOKENS:
                    continue
                if is_public_event(s):
                    event_text = s
                occupied = True
            anon_cells.append("1" if occupied else "0")

        if event_text:
            row_out = [week_tag, weekday_en, current_date, slot_str, event_text] + [""] * (len(benches) - 1)
        else:
            row_out = [week_tag, weekday_en, current_date, slot_str] + anon_cells
        day_blocks[-1][1].append(row_out)

    latest_blocks = day_blocks[-7:] if len(day_blocks) > 7 else day_blocks
    rows_out = [row for _, block_rows in latest_blocks for row in block_rows]
    return benches, rows_out


def _pick_latest_active_sheet(sheets_info, active_name: str) -> str:
    valid_names = [s["name"] for s in sheets_info]
    if not valid_names:
        return ""
    non_empty = [s["name"] for s in sheets_info if s["activeSlots"] > 0]
    if active_name in non_empty:
        return active_name
    if non_empty:
        return non_empty[-1]
    return active_name if active_name in valid_names else valid_names[-1]


def list_workbook_sheets(xlsx_path: Path):
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Workbook not found: {xlsx_path.name}")

    wb = load_workbook(xlsx_path, data_only=True, read_only=False)
    active_name = wb.active.title if wb.active else ""
    sheets_info = []
    for name in wb.sheetnames:
        ws = wb[name]
        benches, rows = extract_sheet_rows(ws, week_tag="1", table_mode="both")
        if not benches or not rows:
            continue
        active_slots = 0
        events = []
        for row in rows:
            cells = row[4:]
            if any(c not in ("", "0") for c in cells):
                active_slots += 1
            for c in cells:
                if c and c not in ("0", "1") and c not in events:
                    events.append(c)
        sheets_info.append({
            "name": name,
            "benchCount": len(benches),
            "totalSlots": len(rows),
            "activeSlots": active_slots,
            "events": events,
        })
    wb.close()

    def_w1 = _pick_latest_active_sheet(sheets_info, active_name)
    def_w2 = "all"

    return {
        "workbook": xlsx_path.name,
        "sheets": sheets_info,
        "defaultWeek1": def_w1,
        "defaultWeek2": def_w2,
    }


def excel_to_anonymized_csv(
    xlsx_path: Path,
    week1_sheet: str = "",
    week2_sheet: str = "",
    table_mode: str = "both",
) -> str:
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Workbook not found: {xlsx_path.name}")

    wb = load_workbook(xlsx_path, data_only=True, read_only=False)
    active_name = wb.active.title if wb.active else ""
    sheets_meta = []
    for s in wb.sheetnames:
        benches_s, rows_s = extract_sheet_rows(wb[s], week_tag="1", table_mode=table_mode)
        if benches_s and rows_s:
            act = sum(1 for r in rows_s if any(c not in ("", "0") for c in r[4:]))
            sheets_meta.append({"name": s, "activeSlots": act})

    valid_sheets = [m["name"] for m in sheets_meta]
    if not valid_sheets:
        wb.close()
        raise ValueError("No valid worksheet containing 'Desk #1..#7' headers found in workbook.")

    if not week1_sheet:
        week1_sheet = _pick_latest_active_sheet(sheets_meta, active_name)
    if week1_sheet not in valid_sheets:
        wb.close()
        raise ValueError(f"Worksheet not found: {week1_sheet}")

    out = io.StringIO()
    writer = csv.writer(out)

    if week2_sheet and week2_sheet not in ("none", "all"):
        if week2_sheet not in valid_sheets:
            wb.close()
            raise ValueError(f"Week 2 worksheet not found: {week2_sheet}")
        benches1, rows1 = extract_sheet_rows(wb[week1_sheet], week_tag="1", table_mode=table_mode)
        benches2, rows2 = extract_sheet_rows(wb[week2_sheet], week_tag="2", table_mode=table_mode)
        benches = benches1 if len(benches1) >= len(benches2) else benches2
        writer.writerow(["Week", "Day", "Date", "Slot"] + [f"Desk #{b}" for b in benches])
        for row in rows1 + rows2:
            writer.writerow(row)
    else:
        tag = "1" if week2_sheet == "none" else "all"
        benches, rows1 = extract_sheet_rows(wb[week1_sheet], week_tag=tag, table_mode=table_mode)
        writer.writerow(["Week", "Day", "Date", "Slot"] + [f"Desk #{b}" for b in benches])
        for row in rows1:
            writer.writerow(row)

    wb.close()
    return out.getvalue()


class LabBridgeHandler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(BASE_DIR), **kwargs)

    def end_headers(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, OPTIONS")
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def do_GET(self):
        parsed = urlparse(self.path)
        route = parsed.path

        if route in ("/", "/index.html"):
            self.send_response(302)
            self.send_header("Location", APP_PATH)
            self.end_headers()
            return

        if route == "/api/sheets.json":
            try:
                info = list_workbook_sheets(EXCEL_PATH)
                body = json.dumps(info, ensure_ascii=False).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            except Exception as exc:
                msg = json.dumps({"error": str(exc)}, ensure_ascii=False).encode("utf-8")
                self.send_response(500)
                self.send_header("Content-Type", "application/json; charset=utf-8")
                self.end_headers()
                self.wfile.write(msg)
            return

        if route == "/api/reservations.csv":
            try:
                qs = parse_qs(parsed.query)
                w1 = (qs.get("week1") or qs.get("sheet") or [""])[0].strip()
                w2 = (qs.get("week2") or [""])[0].strip()
                tmode = (qs.get("table") or ["both"])[0].strip().lower()
                if tmode not in ("both", "advance", "daily"):
                    tmode = "both"

                csv_text = excel_to_anonymized_csv(EXCEL_PATH, week1_sheet=w1, week2_sheet=w2, table_mode=tmode)
                body = csv_text.encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "text/csv; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            except Exception as exc:
                msg = f"Error: {exc}".encode("utf-8")
                self.send_response(500)
                self.send_header("Content-Type", "text/plain; charset=utf-8")
                self.end_headers()
                self.wfile.write(msg)
            return

        super().do_GET()


class IPv6LoopbackServer(ThreadingHTTPServer):
    address_family = socket.AF_INET6


def start_servers(port: int, open_browser: bool = True):
    bind_host = "0.0.0.0" if IS_CLOUD else "127.0.0.1"
    try:
        ipv4_server = ThreadingHTTPServer((bind_host, port), LabBridgeHandler)
    except OSError as exc:
        print(
            f"WARNING: Port {port} is already in use ({exc}). "
            f"Another bridge_server.py instance may be running at: http://localhost:{port}{APP_PATH}",
            file=sys.stderr,
        )
        sys.exit(1)

    if not IS_CLOUD and socket.has_ipv6:
        try:
            ipv6_server = IPv6LoopbackServer(("::1", port), LabBridgeHandler)
            t6 = threading.Thread(target=ipv6_server.serve_forever, daemon=True)
            t6.start()
        except OSError:
            pass

    url = f"http://{bind_host}:{port}{APP_PATH}" if IS_CLOUD else f"http://localhost:{port}{APP_PATH}"
    print(f"Bridge ready (Anonymous Default Source: {EXCEL_PATH.name}): {url}")
    print(f"Root redirect: http://{bind_host}:{port}/" if IS_CLOUD else f"Root redirect: http://localhost:{port}/")
    print(f"Sheets metadata endpoint: /api/sheets.json")
    print(f"Live anonymized CSV endpoint: /api/reservations.csv")

    if open_browser and not IS_CLOUD:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()

    try:
        ipv4_server.serve_forever()
    except KeyboardInterrupt:
        print("\nServer stopped.")
        ipv4_server.server_close()


if __name__ == "__main__":
    auto_open = ("--no-browser" not in sys.argv) and (not IS_CLOUD)
    start_servers(PORT, open_browser=auto_open)
