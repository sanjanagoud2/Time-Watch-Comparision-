"""Build consolidated Jul–Sep TW vs Manual difference summary Excel."""
from __future__ import annotations

import re
import subprocess
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

JULY = Path(r"c:\Users\Sanjana B\Documents\July Diff\Summary July.xlsx")
AUGUST = Path(
    r"c:\Users\Sanjana B\OneDrive - AlgoLeap Technologies Pvt Ltd\Desktop"
    r"\OneDrive_2026-03-12\VPR Client\Attendance Shift Differences\August\Summary.xlsx"
)
SEPTEMBER = Path(
    r"c:\Users\Sanjana B\OneDrive - AlgoLeap Technologies Pvt Ltd\Desktop"
    r"\OneDrive_2026-03-12\VPR Client\Attendance Shift Differences\September\Summary Sep.xlsx"
)
OUT = Path(
    r"c:\Users\Sanjana B\OneDrive - AlgoLeap Technologies Pvt Ltd\Desktop"
    r"\OneDrive_2026-03-12\VPR Client\Time Watch Comparision"
    r"\Consolidated_Attendance_Difference_Jul_Aug_Sep_2026.xlsx"
)

SITES = ["All Sites", "Talaipally", "Pakur", "Magadh", "Naini"]
SITE_ALIASES = {
    "all sites": "All Sites",
    "all": "All Sites",
    "talaipally": "Talaipally",
    "pakur": "Pakur",
    "magadh": "Magadh",
    "naini": "Naini",
}


def open_excel(path: Path) -> pd.ExcelFile:
    try:
        return pd.ExcelFile(path)
    except PermissionError:
        tmp = Path(tempfile.gettempdir()) / f"safe_{path.name}"
        src = "'" + str(path).replace("'", "''") + "'"
        dst = "'" + str(tmp).replace("'", "''") + "'"
        ps = f"Copy-Item -LiteralPath {src} -Destination {dst} -Force"
        r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
        if r.returncode != 0 or not tmp.exists():
            raise PermissionError(f"Cannot read locked file: {path}") from None
        return pd.ExcelFile(tmp)


def to_num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if s in ("", "-", "nan", "None"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, pd.Timestamp):
        return v.normalize()
    if hasattr(v, "year"):
        return pd.Timestamp(v).normalize()
    s = str(v).strip()
    m = re.search(r"Date:\s*(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", s, re.I)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
        return pd.Timestamp(year=y, month=mo, day=d)
    try:
        ts = pd.to_datetime(v, dayfirst=True, errors="coerce")
        return None if pd.isna(ts) else pd.Timestamp(ts).normalize()
    except Exception:
        return None


def fix_swapped_dmy_dates(rows: list[dict], expected_month: int | None = None) -> list[dict]:
    """
    Some sheets store 01/08/2026 as 2026-01-08 (US order).
    If day is constant and equals expected month (e.g. all day=8 for August),
    treat the month field as the day-of-month.
    """
    if not rows or expected_month is None:
        return rows
    dates = [r["date"] for r in rows if r.get("date") is not None]
    if len(dates) < 5:
        return rows
    days = [d.day for d in dates]
    if len(set(days)) == 1 and days[0] == expected_month:
        fixed = []
        for r in rows:
            d = r["date"]
            if d is None:
                fixed.append(r)
                continue
            try:
                nd = pd.Timestamp(year=d.year, month=expected_month, day=int(d.month))
            except ValueError:
                nd = d
            fixed.append({**r, "date": nd})
        return fixed
    return rows


def filter_month_calendar(df: pd.DataFrame, month_label: str) -> pd.DataFrame:
    month_num = {"July 2026": 7, "August 2026": 8, "September 2026": 9}.get(month_label)
    if month_num is None or df.empty:
        return df
    out = df[df["date"].dt.month == month_num].copy()
    return out.reset_index(drop=True)


def is_corrupt_all_sites_row(r: dict) -> bool:
    tw, man, diff = r.get("time_watch"), r.get("manual"), r.get("difference")
    # Sheet2 shift: TW≈3, Manual≈2556, Diff≈2631
    if tw is not None and man is not None and tw < 50 and man > 500 and diff is not None and diff > 500:
        return True
    return False


def normalize_site(v) -> str | None:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    key = str(v).strip().lower()
    return SITE_ALIASES.get(key)


def extract_day_blocks(df: pd.DataFrame) -> list[dict]:
    """Extract dated SITE/TW/Manual/Diff blocks from Difference Summary style sheets."""
    rows_out = []
    # Find header rows with SITE + TIME WATCH
    for r in range(df.shape[0]):
        for c in range(df.shape[1]):
            cell = df.iloc[r, c]
            if str(cell).strip().upper() != "SITE":
                continue
            # look upward for date
            date_val = None
            for up in range(1, 4):
                if r - up < 0:
                    break
                for dc in range(c, min(c + 4, df.shape[1])):
                    date_val = parse_date(df.iloc[r - up, dc])
                    if date_val is not None:
                        break
                if date_val is not None:
                    break
            # read site rows below
            for rr in range(r + 1, min(r + 8, df.shape[0])):
                site = normalize_site(df.iloc[rr, c])
                if site is None:
                    # blank row ends block
                    if all(pd.isna(df.iloc[rr, cc]) if cc < df.shape[1] else True for cc in range(c, min(c + 4, df.shape[1]))):
                        break
                    continue
                tw = to_num(df.iloc[rr, c + 1] if c + 1 < df.shape[1] else None)
                man = to_num(df.iloc[rr, c + 2] if c + 2 < df.shape[1] else None)
                diff = to_num(df.iloc[rr, c + 3] if c + 3 < df.shape[1] else None)
                if diff is None and tw is not None and man is not None:
                    diff = man - tw
                if date_val is None:
                    continue
                rows_out.append({
                    "date": date_val,
                    "site": site,
                    "time_watch": tw,
                    "manual": man,
                    "difference": diff,
                })
    return rows_out


def extract_wide_daily(df: pd.DataFrame) -> list[dict]:
    """Extract All Sites / Talaipally / Pakur / Magadh / Naini wide daily table (Aug Sheet5 / Sep)."""
    rows_out = []
    # Find header row with DATE and TIME WATCH
    header_row = None
    for r in range(min(5, df.shape[0])):
        vals = [str(x).strip().upper() if pd.notna(x) else "" for x in df.iloc[r].tolist()]
        if "DATE" in vals and any("TIME WATCH" in v for v in vals):
            header_row = r
            break
    if header_row is None:
        return rows_out

    # Site names usually one row above header
    site_row = header_row - 1 if header_row > 0 else None
    # Map column starts: each block DATE, TW, MANUAL, DIFF
    blocks = []
    for c in range(df.shape[1]):
        h = str(df.iloc[header_row, c]).strip().upper() if pd.notna(df.iloc[header_row, c]) else ""
        if h == "DATE":
            site = "All Sites"
            if site_row is not None:
                for back in range(0, 3):
                    cc = c - back
                    if cc < 0:
                        break
                    s = normalize_site(df.iloc[site_row, cc])
                    if s:
                        site = s
                        break
            blocks.append((c, site))

    for r in range(header_row + 1, df.shape[0]):
        for c, site in blocks:
            date_val = parse_date(df.iloc[r, c])
            if date_val is None:
                continue
            tw = to_num(df.iloc[r, c + 1] if c + 1 < df.shape[1] else None)
            man = to_num(df.iloc[r, c + 2] if c + 2 < df.shape[1] else None)
            diff = to_num(df.iloc[r, c + 3] if c + 3 < df.shape[1] else None)
            if tw is None and man is None and (diff is None or diff == 0):
                # skip empty day for site (but keep if all sites has values)
                continue
            if diff is None and tw is not None and man is not None:
                diff = man - tw
            rows_out.append({
                "date": date_val,
                "site": site,
                "time_watch": tw,
                "manual": man,
                "difference": diff,
            })
    return rows_out


def extract_july_overall(df: pd.DataFrame) -> list[dict]:
    rows = []
    seen = set()
    started = False
    for r in range(df.shape[0]):
        site = normalize_site(df.iloc[r, 0])
        if site is None or site == "All Sites":
            if started:
                break
            continue
        tw = to_num(df.iloc[r, 1])
        man = to_num(df.iloc[r, 2])
        diff = to_num(df.iloc[r, 3])
        # Skip junk rows that only have a tiny count in col1
        if man is None and (tw is None or tw < 100):
            continue
        if site in seen:
            continue
        if diff is None and tw is not None and man is not None:
            diff = man - tw
        started = True
        seen.add(site)
        rows.append({
            "month": "July 2026",
            "site": site,
            "time_watch_total": tw,
            "manual_total": man,
            "difference_total": diff,
        })
    return rows


def _block_score(rows: list[dict]) -> tuple:
    if not rows:
        return (0, 0, 0)
    df = pd.DataFrame(rows)
    filled = df[["time_watch", "manual"]].notna().sum().sum()
    return (df["date"].nunique(), df["site"].nunique(), int(filled))


def load_month(path: Path, month_label: str) -> pd.DataFrame:
    xl = open_excel(path)
    expected_month = {"July 2026": 7, "August 2026": 8, "September 2026": 9}.get(month_label)
    best_blocks: list[dict] = []
    best_wide_full: list[dict] = []
    best_wide_allsites: list[dict] = []

    for sheet in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet, header=None)
        blocks = extract_day_blocks(df)
        wide = extract_wide_daily(df)
        wide = fix_swapped_dmy_dates(wide, expected_month)

        if _block_score(blocks) > _block_score(best_blocks):
            best_blocks = blocks

        if wide:
            sites = {r["site"] for r in wide}
            if "All Sites" in sites and len(sites) >= 3:
                if _block_score(wide) > _block_score(best_wide_full):
                    best_wide_full = wide
            all_only = [r for r in wide if r["site"] == "All Sites" and not is_corrupt_all_sites_row(r)]
            if _block_score(all_only) > _block_score(best_wide_allsites):
                best_wide_allsites = all_only

    collected: list[dict] = []
    if best_wide_full and _block_score(best_wide_full) >= _block_score(best_blocks):
        collected = [r for r in best_wide_full if not (r["site"] == "All Sites" and is_corrupt_all_sites_row(r))]
    elif best_blocks:
        collected = list(best_blocks)
        # Prefer recomputed All Sites from sites; only add wide All Sites if clean
        if best_wide_allsites:
            collected.extend(best_wide_allsites)
    elif best_wide_allsites:
        collected = best_wide_allsites

    if not collected:
        return pd.DataFrame(columns=["month", "date", "site", "time_watch", "manual", "difference"])

    out = pd.DataFrame(collected)
    out["month"] = month_label
    # Drop corrupt All Sites before dedupe
    if not out.empty:
        corrupt = out.apply(
            lambda r: r["site"] == "All Sites" and is_corrupt_all_sites_row(r.to_dict()),
            axis=1,
        )
        out = out[~corrupt]
    out["_fill"] = out[["time_watch", "manual", "difference"]].notna().sum(axis=1)
    out = out.sort_values("_fill").drop_duplicates(subset=["date", "site"], keep="last")
    out = out.drop(columns=["_fill"])
    out = out.sort_values(["date", "site"]).reset_index(drop=True)
    return filter_month_calendar(out, month_label)


def ensure_all_sites(daily: pd.DataFrame) -> pd.DataFrame:
    """Always recompute All Sites from the 4 sites when site rows exist."""
    if daily.empty:
        return daily
    site_only = daily[daily["site"] != "All Sites"].copy()
    frames = [site_only]
    for month, mdf in site_only.groupby("month"):
        for dt, ddf in mdf.groupby("date"):
            sites = ddf[ddf["site"].isin(["Talaipally", "Pakur", "Magadh", "Naini"])]
            if sites.empty:
                continue
            tw = sites["time_watch"].sum(min_count=1)
            man = sites["manual"].sum(min_count=1)
            diff = None
            if tw is not None and man is not None and not (pd.isna(tw) or pd.isna(man)):
                diff = man - tw
            elif sites["difference"].notna().any():
                diff = sites["difference"].sum(min_count=1)
            frames.append(pd.DataFrame([{
                "date": dt,
                "site": "All Sites",
                "time_watch": tw,
                "manual": man,
                "difference": diff,
                "month": month,
            }]))
    # Keep original All Sites only for dates/months with no site breakdown
    orig_all = daily[daily["site"] == "All Sites"].copy()
    if not orig_all.empty and not site_only.empty:
        covered = set(zip(site_only["month"], site_only["date"]))
        orig_all = orig_all[~orig_all.apply(lambda r: (r["month"], r["date"]) in covered, axis=1)]
        # drop corrupt leftovers
        if not orig_all.empty:
            orig_all = orig_all[~orig_all.apply(lambda r: is_corrupt_all_sites_row(r.to_dict()), axis=1)]
        frames.append(orig_all)
    elif not orig_all.empty and site_only.empty:
        frames.append(orig_all)

    out = pd.concat(frames, ignore_index=True)
    out = out.drop_duplicates(subset=["month", "date", "site"], keep="last")
    return out.sort_values(["month", "date", "site"]).reset_index(drop=True)


def month_summary(daily: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for month in ["July 2026", "August 2026", "September 2026"]:
        mdf = daily[daily["month"] == month]
        for site in SITES:
            sdf = mdf[mdf["site"] == site]
            # days with any data
            usable = sdf[sdf["time_watch"].notna() | sdf["manual"].notna()]
            if usable.empty:
                rows.append({
                    "Month": month,
                    "Site": site,
                    "Days with Data": 0,
                    "Total Time Watch": None,
                    "Total Manual": None,
                    "Total Difference (Manual-TW)": None,
                    "Avg Daily Difference": None,
                    "Max Daily Difference": None,
                    "Min Daily Difference": None,
                })
                continue
            diffs = usable["difference"].dropna()
            rows.append({
                "Month": month,
                "Site": site,
                "Days with Data": len(usable),
                "Total Time Watch": usable["time_watch"].sum(min_count=1),
                "Total Manual": usable["manual"].sum(min_count=1),
                "Total Difference (Manual-TW)": usable["difference"].sum(min_count=1),
                "Avg Daily Difference": diffs.mean() if len(diffs) else None,
                "Max Daily Difference": diffs.max() if len(diffs) else None,
                "Min Daily Difference": diffs.min() if len(diffs) else None,
            })
    return pd.DataFrame(rows)


def cross_month_compare(monthly: pd.DataFrame) -> pd.DataFrame:
    """Site-wise month comparison of avg daily difference and totals."""
    rows = []
    for site in SITES:
        row = {"Site": site}
        for month, key in [("July 2026", "Jul"), ("August 2026", "Aug"), ("September 2026", "Sep")]:
            m = monthly[(monthly["Month"] == month) & (monthly["Site"] == site)]
            if m.empty:
                row[f"{key} Avg Diff"] = None
                row[f"{key} Total Diff"] = None
                row[f"{key} Total TW"] = None
                row[f"{key} Total Manual"] = None
            else:
                r = m.iloc[0]
                row[f"{key} Avg Diff"] = r["Avg Daily Difference"]
                row[f"{key} Total Diff"] = r["Total Difference (Manual-TW)"]
                row[f"{key} Total TW"] = r["Total Time Watch"]
                row[f"{key} Total Manual"] = r["Total Manual"]
        # Improvement Sep vs Aug (negative means gap reduced)
        if row.get("Aug Avg Diff") is not None and row.get("Sep Avg Diff") is not None:
            row["Sep vs Aug Avg Diff Change"] = row["Sep Avg Diff"] - row["Aug Avg Diff"]
        else:
            row["Sep vs Aug Avg Diff Change"] = None
        if row.get("Jul Avg Diff") is not None and row.get("Sep Avg Diff") is not None:
            row["Sep vs Jul Avg Diff Change"] = row["Sep Avg Diff"] - row["Jul Avg Diff"]
        else:
            row["Sep vs Jul Avg Diff Change"] = None
        rows.append(row)
    return pd.DataFrame(rows)


def style_header(ws, row=1):
    fill = PatternFill("solid", fgColor="1F4E79")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")


def autosize(ws, max_width=22):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = 10
        for cell in col[:40]:
            if cell.value is not None:
                width = max(width, min(max_width, len(str(cell.value)) + 2))
        ws.column_dimensions[letter].width = width


def write_df(ws, df: pd.DataFrame, start_row=1):
    for j, col in enumerate(df.columns, 1):
        ws.cell(start_row, j, col)
    for i, row in enumerate(df.itertuples(index=False), start_row + 1):
        for j, val in enumerate(row, 1):
            if isinstance(val, pd.Timestamp):
                ws.cell(i, j, val.to_pydatetime()).number_format = "DD-MMM-YYYY"
            elif isinstance(val, float):
                ws.cell(i, j, None if pd.isna(val) else round(val, 2))
            else:
                ws.cell(i, j, None if (isinstance(val, float) and pd.isna(val)) else val)
    style_header(ws, start_row)
    autosize(ws)


def main():
    print("Loading July...")
    july_daily = load_month(JULY, "July 2026")
    july_xl = open_excel(JULY)
    july_overall = extract_july_overall(pd.read_excel(july_xl, sheet_name="Overall Summary", header=None))

    print("Loading August...")
    aug_daily = load_month(AUGUST, "August 2026")

    print("Loading September...")
    sep_daily = load_month(SEPTEMBER, "September 2026")

    daily = pd.concat([july_daily, aug_daily, sep_daily], ignore_index=True)
    daily = ensure_all_sites(daily)

    # If July daily is sparse, still keep overall month totals from Overall Summary
    monthly = month_summary(daily)

    # Overlay July overall totals when daily totals weaker / missing
    if july_overall:
        for item in july_overall:
            mask = (monthly["Month"] == "July 2026") & (monthly["Site"] == item["site"])
            if mask.any():
                # Prefer overall sheet totals for July month totals if present
                monthly.loc[mask, "Total Time Watch"] = item["time_watch_total"]
                monthly.loc[mask, "Total Manual"] = item["manual_total"]
                monthly.loc[mask, "Total Difference (Manual-TW)"] = item["difference_total"]
            else:
                monthly = pd.concat([monthly, pd.DataFrame([{
                    "Month": "July 2026",
                    "Site": item["site"],
                    "Days with Data": None,
                    "Total Time Watch": item["time_watch_total"],
                    "Total Manual": item["manual_total"],
                    "Total Difference (Manual-TW)": item["difference_total"],
                    "Avg Daily Difference": None,
                    "Max Daily Difference": None,
                    "Min Daily Difference": None,
                }])], ignore_index=True)

        # July All Sites from overall
        jo = pd.DataFrame(july_overall)
        all_row = {
            "Month": "July 2026",
            "Site": "All Sites",
            "Days with Data": monthly.loc[(monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites"), "Days with Data"].iloc[0]
            if ((monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites")).any() else None,
            "Total Time Watch": jo["time_watch_total"].sum(min_count=1),
            "Total Manual": jo["manual_total"].sum(min_count=1),
            "Total Difference (Manual-TW)": jo["difference_total"].sum(min_count=1),
            "Avg Daily Difference": monthly.loc[(monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites"), "Avg Daily Difference"].iloc[0]
            if ((monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites")).any() else None,
            "Max Daily Difference": monthly.loc[(monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites"), "Max Daily Difference"].iloc[0]
            if ((monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites")).any() else None,
            "Min Daily Difference": monthly.loc[(monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites"), "Min Daily Difference"].iloc[0]
            if ((monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites")).any() else None,
        }
        monthly = monthly[~((monthly["Month"] == "July 2026") & (monthly["Site"] == "All Sites"))]
        monthly = pd.concat([monthly, pd.DataFrame([all_row])], ignore_index=True)

    monthly = monthly.sort_values(["Month", "Site"]).reset_index(drop=True)
    compare = cross_month_compare(monthly)

    # Daily tidy export
    daily_export = daily.copy()
    daily_export["Date"] = daily_export["date"].dt.strftime("%d-%b-%Y")
    daily_export = daily_export.rename(columns={
        "month": "Month",
        "site": "Site",
        "time_watch": "Time Watch (Biometric)",
        "manual": "Manual Attendance",
        "difference": "Difference (Manual - TW)",
    })[
        ["Month", "Date", "Site", "Time Watch (Biometric)", "Manual Attendance", "Difference (Manual - TW)"]
    ]

    # Pivot-like month x site avg diff board
    board = compare[["Site", "Jul Avg Diff", "Aug Avg Diff", "Sep Avg Diff", "Sep vs Aug Avg Diff Change", "Sep vs Jul Avg Diff Change"]].copy()

    wb = Workbook()

    ws0 = wb.active
    ws0.title = "How to Read"
    notes = [
        ["Consolidated Attendance Difference Summary — July / August / September 2026"],
        [""],
        ["Difference formula: Manual Attendance - Time Watch (Biometric)"],
        ["Positive difference = Manual higher than biometric (usual case)."],
        ["Negative difference = Biometric higher than manual."],
        [""],
        ["Sheets in this workbook:"],
        ["1. Month Site Summary - totals and averages by month and site"],
        ["2. Month Comparison - Jul vs Aug vs Sep side-by-side"],
        ["3. Daily Detail - every available day, all sites"],
        ["4. Avg Diff Board - quick avg daily gap by month/site"],
        [""],
        ["Sources:"],
        [str(JULY)],
        [str(AUGUST)],
        [str(SEPTEMBER)],
    ]
    for r, row in enumerate(notes, 1):
        ws0.cell(r, 1, row[0] if row else "")
    ws0["A1"].font = Font(bold=True, size=14, color="1F4E79")
    ws0.column_dimensions["A"].width = 110

    ws1 = wb.create_sheet("Month Site Summary")
    write_df(ws1, monthly)

    ws2 = wb.create_sheet("Month Comparison")
    write_df(ws2, compare)

    ws3 = wb.create_sheet("Daily Detail")
    write_df(ws3, daily_export)

    ws4 = wb.create_sheet("Avg Diff Board")
    write_df(ws4, board)

    # July overall original
    if july_overall:
        ws5 = wb.create_sheet("July Overall (Source)")
        write_df(ws5, pd.DataFrame(july_overall).rename(columns={
            "month": "Month",
            "site": "Site",
            "time_watch_total": "Total Time Watch",
            "manual_total": "Total Manual",
            "difference_total": "Total Difference",
        }))

    wb.save(OUT)
    print("Saved:", OUT)
    print("Daily rows:", len(daily_export))
    print(monthly.to_string(index=False))
    print("\nBOARD:")
    print(board.to_string(index=False))


if __name__ == "__main__":
    main()
