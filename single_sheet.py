#!/usr/bin/env python3
import sys, os, glob, pickle, json, requests
import pandas as pd
from datetime import datetime
import re
from xlsxwriter.utility import xl_col_to_name

# ─── CONFIG ─────────────────────────────────────────────────────────────────────
COOKIES_FILE   = "cookies.pkl"
ELEVATORS_FILE = "service_company_elevators.txt"
API_BASE       = "https://api.prd.mcal.codistica.xyz/elevator"
LOCALE         = "es-ES"

# Determine today's date and output filename
today = datetime.now().strftime("%Y-%m-%d")
OUT_FILE = f"Auto-Generated_Mcallinn_updated_Fields_Report_{today}.xlsx"

# ─── HISTORY FILE DISCOVERY ─────────────────────────────────────────────────────
history_file = None
pattern = re.compile(r"Auto-Generated_Mcallinn_updated_Fields_Report_(\d{4}-\d{2}-\d{2})\.xlsx$")
candidates = []
for fname in glob.glob("Auto-Generated_Mcallinn_updated_Fields_Report_*.xlsx"):
    m = pattern.search(os.path.basename(fname))
    if m and m.group(1) != today:
        candidates.append((m.group(1), fname))
if candidates:
    candidates.sort(key=lambda x: x[0], reverse=True)
    history_file = candidates[0][1]

# ─── HELPERS ────────────────────────────────────────────────────────────────────
def load_session(path):
    jar = pickle.load(open(path, "rb"))
    s = requests.Session()
    s.cookies.update({c.name: c.value for c in jar})
    return s

def fetch_status(session, url):
    eid = (url or "").rstrip("/").split("/")[-1]
    api = f"{API_BASE}?locale={LOCALE}&elevatorId={eid}"
    r = session.get(api, headers={"Accept": "application/json", "Referer": url})
    r.raise_for_status()
    return r.json().get("data", {}).get("summary", {}).get("status", "").lower()

def fetch_elevator_name(session, url):
    """Return the elevator's display name from API (no lowercasing)."""
    eid = (url or "").rstrip("/").split("/")[-1]
    api = f"{API_BASE}?locale={LOCALE}&elevatorId={eid}"
    r = session.get(api, headers={"Accept": "application/json", "Referer": url})
    r.raise_for_status()
    return r.json().get("data", {}).get("profile", {}).get("name", "") or ""

def fetch_active_codes(session, url):
    eid = (url or "").rstrip("/").split("/")[-1]
    api = f"{API_BASE}/issues?locale={LOCALE}&elevatorId={eid}"
    r = session.get(api, headers={"Accept": "application/json", "Referer": url})
    r.raise_for_status()
    issues = r.json().get("data", [])
    return [i.get("code", "").upper() for i in issues if i.get("status", "").lower() == "active"]

def format_active_codes(codes, max_codes=None):
    """Uppercase, de-dup (preserve order), and optionally truncate with +N more."""
    out, seen = [], set()
    for c in codes or []:
        c = str(c).strip().upper()
        if c and c not in seen:
            seen.add(c)
            out.append(c)
    if max_codes and len(out) > max_codes:
        extra = len(out) - max_codes
        return ", ".join(out[:max_codes]) + f" +{extra} more"
    return ", ".join(out)

# Extract display text from an Excel HYPERLINK formula if present
HYPERLINK_TXT = re.compile(r'^=HYPERLINK\(".*?",\s*"(.*?)"\)$', re.IGNORECASE)

def extract_hyperlink_text(value: str) -> str:
    if not isinstance(value, str):
        return value
    v = value.strip()
    m = HYPERLINK_TXT.match(v)
    return m.group(1) if m else v

def excel_escape(s: str) -> str:
    """Escape double quotes inside Excel formulas."""
    return (s or "").replace('"', '""')

def normalize_keys_frame(df: pd.DataFrame, metadata_keys):
    """Coerce key columns to clean strings and strip Excel-ish '.0' tails."""
    for k in metadata_keys:
        if k in df.columns:
            # fill NaN BEFORE casting to str to avoid literal "nan"
            df[k] = df[k].where(df[k].notna(), '').astype(str).str.strip()
    if "No" in df.columns:
        df["No"] = df["No"].str.replace(r"\.0$", "", regex=True)
    return df

if __name__ == "__main__":
    # Keys and static cols
    metadata_keys = ["Service Company", "No"]
    static_cols = ["Elevator Name","Modem","SoftwareVersion"]
    date_col = today

    # ── Load today's base from JSON (source of truth for URLs) ──────────────────
    raw = json.load(open(ELEVATORS_FILE, encoding="utf-8"))
    rows = []
    for comp, lifts in raw.items():
        for lift in lifts:
            rows.append({
                "Service Company": comp,
                "No": str(lift.get("number", "")),
                # Seed with file value but we will OVERRIDE from API below
                "Elevator Name": lift.get("siteName", "") or "",
                "Elevator URL": lift.get("url", "") or "",
                "Modem": lift.get("modem", "") or "",
                "SoftwareVersion": lift.get("softwareVersion", "") or "",
            })
    base_df = pd.DataFrame(rows)
    base_df = normalize_keys_frame(base_df, metadata_keys)

    # ── Load history (both status columns and user-edited static columns) ───────
    hist_cols = []
    hist_totals = {}
    updates = pd.DataFrame(columns=metadata_keys + static_cols)

    if history_file and os.path.exists(history_file):
        # read as text to avoid 123 -> 123.0 conversions
        old_df = pd.read_excel(history_file, header=3, engine="openpyxl", dtype=str)
        old_df = normalize_keys_frame(old_df, metadata_keys)

        # Identify prior date columns
        iso = re.compile(r"^\d{4}-\d{2}-\d{2}$")
        hist_cols = [c for c in old_df.columns if isinstance(c, str) and iso.match(c)]

        # Totals per historic date for summary
        for d in hist_cols:
            hist_totals[d] = int(old_df[d].notna().sum())

        # Keep prior metadata + date cols (for history carry-over)
        keep_hist = [c for c in metadata_keys + hist_cols if c in old_df.columns]
        history = old_df.loc[:, keep_hist].copy()
        history = normalize_keys_frame(history, metadata_keys)

        # Pull possible user edits to static columns to overlay today
        present_static = [c for c in static_cols if c in old_df.columns]
        if present_static:
            keep_updates = [c for c in metadata_keys + present_static if c in old_df.columns]
            updates = old_df.loc[:, keep_updates].copy()
            updates = normalize_keys_frame(updates, metadata_keys)

            # If old "Elevator Name" is a HYPERLINK formula, extract display text
            if "Elevator Name" in updates.columns:
                updates["Elevator Name"] = updates["Elevator Name"].apply(extract_hyperlink_text)
    else:
        history = pd.DataFrame(columns=metadata_keys)

    # ── Start from today's base, then overlay user edits from history (if any) ──
    merged_static = base_df.merge(updates, on=metadata_keys, how="left", suffixes=("", "_old"))
    for col in static_cols:
        old_col = f"{col}_old"
        if old_col in merged_static.columns:
            # Prefer non-empty edited value from old sheet
            mask = merged_static[old_col].astype(str).str.strip().ne("").fillna(False)
            merged_static[col] = merged_static[old_col].where(mask, merged_static[col])
            merged_static.drop(columns=[old_col], inplace=True)

    # ── Fetch statuses AND elevator names from API ───────────────────────────────
    sess = load_session(COOKIES_FILE)
    status_map = {}
    name_map = {}

    for _, r in merged_static.iterrows():
        uid = r["No"]
        url = (r.get("Elevator URL") or "").strip()
        try:
            st = fetch_status(sess, url)
            codes = fetch_active_codes(sess, url)
            codes_str = format_active_codes(codes)
            if st == "normal":
                st = f" ({codes_str}) OFF" if codes_str else "Normal"
            elif st == "faulty":
                st = "Offline"
            elif st == "setup":
                st = "In Setup/Failed to install"
            elif not st:
                st = None
        except Exception:
            st = "error"
        status_map[uid] = st

        # Get display name from API (overrides file / previous)
        try:
            api_name = fetch_elevator_name(sess, url).strip()
        except Exception:
            api_name = ""
        if api_name:
            name_map[uid] = api_name

    # ── Merge in history date columns and today's status ────────────────────────
    df = merged_static.astype({k: str for k in metadata_keys}).merge(history, on=metadata_keys, how="left")
    df[date_col] = df["No"].map(status_map)

    # Override Elevator Name from API where available
    if "Elevator Name" not in df.columns:
        df["Elevator Name"] = ""
    df["Elevator Name"] = df.apply(
        lambda r: name_map.get(r["No"], r["Elevator Name"]),
        axis=1
    )

    # ── Sort by No numerically but keep as strings in output ────────────────────
    df["_No_num"] = pd.to_numeric(df["No"], errors="coerce")
    df.sort_values(by=["_No_num", "No"], inplace=True)  # fallback to string if NaN
    df.drop(columns=["_No_num"], inplace=True)
    df["No"] = df["No"].astype(str)

    # ── Rebuild hyperlink using (possibly edited/API) Elevator Name + current URL
    def build_hyperlink(row):
        # Keep any existing display text, but prefer the API name we just set
        name_txt = extract_hyperlink_text(row.get("Elevator Name", "")) or ""
        return f'=HYPERLINK("{excel_escape(row.get("Elevator URL",""))}","{excel_escape(name_txt)}")'

    df["Elevator Name"] = df.apply(build_hyperlink, axis=1)
    df.drop(columns=["Elevator URL"], inplace=True)

    # Column order
    hist_cols_sorted = sorted(hist_cols)
    cols = metadata_keys + static_cols + hist_cols_sorted + [date_col]
    df = df[cols]

    # ─── Write ──────────────────────────────────────────────────────────────────
    with pd.ExcelWriter(OUT_FILE, engine="xlsxwriter") as w:
        wb = w.book
        fg = wb.add_format({"bg_color":"#C6EFCE","font_color":"006100"})
        fr = wb.add_format({"bg_color":"#FFC7CE","font_color":"9C0006"})
        fa = wb.add_format({"bg_color":"#FFEB9C","font_color":"9C6500"})
        fi = wb.add_format({"align":"center","num_format":"0"})
        fpa= wb.add_format({"num_format":"0.00%","align":"center","bg_color":"#FFEB9C","font_color":"9C6500"})

        sheet = "All Elevators"
        start = 3
        current_total = len(df)

        df.to_excel(w, sheet_name=sheet, startrow=start, index=False)
        ws = w.sheets[sheet]
        first = start + 1
        last  = start + current_total

        # Autofit & Conditional Formatting
        for i, col in enumerate(df.columns):
            ml = df[col].astype(str).map(len).max() if current_total else len(col)
            ws.set_column(i, i, max(len(col), ml) + 2)
            if col in hist_cols_sorted + [date_col]:
                for crit, fmt in [("Normal", fg), ("Offline", fr), ("OFF", fa)]:
                    ws.conditional_format(first, i, last, i, {
                        "type": "text", "criteria": "containing", "value": crit, "format": fmt
                    })

        # Summary rows (Totals / Working Count / % Working)
        for idx, col in enumerate(df.columns):
            if col in hist_cols_sorted + [date_col]:
                cl = xl_col_to_name(idx)

                # Total row: historic totals for old days; current_total for today's col
                val = hist_totals.get(col, current_total) if col in hist_cols_sorted else current_total
                ws.write_number(0, idx, val, fi)

                # Working count: Normal + OFF + emergency
                crits = ["*Normal*", "*OFF", "*emergency*"]
                parts = [f'COUNTIF({cl}{first}:{cl}{last},"{c}")' for c in crits]
                sf = "+".join(parts)
                ws.write_formula(1, idx, f"={sf}", fi)

                # Percentage working
                ws.write_formula(2, idx, f"=({sf})/{cl}1", fpa)

    print(f"✅ Single-sheet report → {OUT_FILE}")
