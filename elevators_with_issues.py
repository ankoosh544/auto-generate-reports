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
OUT_FILE = f"Mcallinn_Fields_Report_with_issues_{today}.xlsx"

# ─── HISTORY FILE DISCOVERY ─────────────────────────────────────────────────────
history_file = None
pattern = re.compile(r"Mcallinn_Fields_Report_with_issues_(\d{4}-\d{2}-\d{2})\.xlsx$")
candidates = []
for fname in glob.glob("Mcallinn_Fields_Report_with_issues_*.xlsx"):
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
    eid = url.rstrip("/").split("/")[-1]
    api = f"{API_BASE}?locale={LOCALE}&elevatorId={eid}"
    r = session.get(api, headers={"Accept": "application/json", "Referer": url})
    r.raise_for_status()
    return r.json().get("data", {}).get("summary", {}).get("status", "").lower()

def fetch_active_codes(session, url):
    eid = url.rstrip("/").split("/")[-1]
    api = f"{API_BASE}/issues?locale={LOCALE}&elevatorId={eid}"
    r = session.get(api, headers={"Accept": "application/json", "Referer": url})
    r.raise_for_status()
    issues = r.json().get("data", [])
    return [i.get("code", "").upper() for i in issues if i.get("status", "").lower() == "active"]

# ─── MAIN ───────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    # Keys
    metadata_keys = ["Service Company", "No"]
    date_col = today

    # Load static list
    raw = json.load(open(ELEVATORS_FILE, encoding="utf-8"))
    rows = []
    for comp, lifts in raw.items():
        for lift in lifts:
            rows.append({
                "Service Company": comp,
                "No": str(lift.get("number", "")),
                "Elevator Name": lift.get("siteName", ""),
                "Elevator URL": lift.get("url", ""),
                "Modem": lift.get("modem", ""),
                "SoftwareVersion": lift.get("softwareVersion", ""),
            })
    base_df = pd.DataFrame(rows)

    # Fetch statuses
    sess = load_session(COOKIES_FILE)
    status_map = {}
    for _, r in base_df.iterrows():
        uid = r["No"]
        url = r["Elevator URL"].strip()
        try:
            st = fetch_status(sess, url)
            codes = fetch_active_codes(sess, url)
            if st == "normal":
                # If there are active codes, your original logic labeled it as "(CODE) OFF"
                # We keep that behavior, but this will NOT be included by our final filter.
                st = f" ({codes[0]}) OFF" if codes else "Normal"
            elif st == "faulty":
                st = "Offline"
            elif st == "setup":
                st = "Failed to install"
        except Exception:
            st = "error"
        status_map[uid] = st

    # Load history
    hist_cols = []
    hist_totals = {}
    if history_file and os.path.exists(history_file):
        old_df = pd.read_excel(history_file, header=3, engine="openpyxl")
        # identify date cols
        iso = re.compile(r"^\d{4}-\d{2}-\d{2}$")
        hist_cols = [c for c in old_df.columns if isinstance(c, str) and iso.match(c)]
        # calculate totals per historic date (will be recomputed after filtering anyway)
        for d in hist_cols:
            hist_totals[d] = int(old_df[d].notna().sum())
        history = old_df.loc[:, metadata_keys + hist_cols].astype(str)
    else:
        history = pd.DataFrame(columns=metadata_keys)

    # Merge with history and set today's status
    df = base_df.astype({k: str for k in metadata_keys}).merge(history, on=metadata_keys, how="left")
    df[date_col] = df["No"].map(status_map)

    # ── FILTER: keep ONLY rows where today's status is Offline or Emergency ──────
    today_vals = df[date_col].astype(str)
    is_offline = today_vals.str.strip().str.casefold().eq("offline")
    is_emergency = today_vals.str.contains(r"emergency", case=False, na=False)
    df = df[is_offline | is_emergency].copy()

    # Sort by No (safe convert)
    df["No"] = pd.to_numeric(df["No"], errors="coerce")
    df.sort_values(by=["No"], inplace=True, na_position="last")

    # Hyperlink
    df["Elevator Name"] = df.apply(
        lambda r: f'=HYPERLINK("{r["Elevator URL"]}","{r["Elevator Name"]}")',
        axis=1
    )
    df.drop(columns=["Elevator URL"], inplace=True)

    # Reorder
    static = ["Elevator Name", "Modem", "SoftwareVersion"]
    hist_cols_sorted = sorted(hist_cols)
    cols = metadata_keys + static + hist_cols_sorted + [date_col]
    # Ensure missing historic columns exist (in case of empty df)
    for c in cols:
        if c not in df.columns:
            df[c] = pd.Series(dtype="object")
    df = df[cols]

    # Recompute summary totals from the FILTERED dataset
    current_total = len(df)
    hist_totals = {col: int(df[col].notna().sum()) for col in (hist_cols_sorted + [date_col])}

    # Write
    with pd.ExcelWriter(OUT_FILE, engine="xlsxwriter") as w:
        wb = w.book
        fg = wb.add_format({"bg_color": "#C6EFCE", "font_color": "006100"})  # Normal
        fr = wb.add_format({"bg_color": "#FFC7CE", "font_color": "9C0006"})  # Offline
        fa = wb.add_format({"bg_color": "#FFEB9C", "font_color": "9C6500"})  # OFF
        fi = wb.add_format({"align": "center", "num_format": "0"})
        fp = wb.add_format({"num_format": "0.00%", "align": "center"})
        fpa = wb.add_format({"num_format": "0.00%", "align": "center", "bg_color": "#FFEB9C", "font_color": "9C6500"})

        sheet = "All Elevators"
        start = 3

        df.to_excel(w, sheet_name=sheet, startrow=start, index=False)
        ws = w.sheets[sheet]

        # If there are no rows, keep ranges sane
        first = start + 1
        last = start + max(current_total, 1)

        # Autofit & Conditional Formatting
        for i, col in enumerate(df.columns):
            ml = df[col].astype(str).map(len).max() if current_total else len(col)
            ws.set_column(i, i, max(len(col), ml) + 2)
            if col in hist_cols_sorted + [date_col]:
                for crit, fmt in [("Normal", fg), ("Offline", fr), ("OFF", fa)]:
                    ws.conditional_format(
                        first, i, last, i,
                        {"type": "text", "criteria": "containing", "value": crit, "format": fmt}
                    )

        # Summary rows (top 3)
        for idx, col in enumerate(df.columns):
            if col in hist_cols_sorted + [date_col]:
                cl = xl_col_to_name(idx)

                # total (count of non-empty for that column, filtered dataset)
                val = hist_totals.get(col, current_total)
                ws.write_number(0, idx, val, fi)

                # working count (Normal + OFF + emergency)
                # Even though we filtered to Offline/Emergency for TODAY,
                # historic dates might still have Normal/Off/ emergency values.
                crits = ["*Normal*", "*OFF", "*emergency*"]
                parts = [f'COUNTIF({cl}{first}:{cl}{last},"{c}")' for c in crits]
                sf = "+".join(parts)
                ws.write_formula(1, idx, f"={sf}", fi)

                # percentage
                ws.write_formula(2, idx, f"=({sf})/{cl}1", fpa)

    print(f"✅ Single-sheet report (Offline & Emergency only) → {OUT_FILE}")
