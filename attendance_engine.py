"""
Manual vs Time Watch attendance comparison engine.
Supports per-site manual loaders, daily or monthly Time Watch exports, and Excel/CSV export.
"""

from __future__ import annotations

import io
import re
import subprocess
import tempfile
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl import Workbook

SITE_PREFIX = {
    "Naini": "VPRNN",
    "Talaipally": "VPRTP",
    "Pakur": "VPRPC",
    "Magadh": "VPRMG",
}

# Per-site May folders (current layout). Old single folder also supported as fallback.
SITE_MANUAL_DIRS = {
    "Magadh": "may magadh",
    "Naini": "may Naini",
    "Pakur": "may pakur",
    "Talaipally": "may Talaipally",
}

SITE_MANUAL_FILES = {
    "Magadh": "Attendance of May 2026.xlsx - Magadh.xlsx",
    "Naini": "MAY-2026  ATTENDANCE SHEET (30).xlsx - naini.xlsx",
    "Pakur": "PACHHWARA ATTENDANCE SUMMARY May-2026.xlsx",
    "Talaipally": "AttendanceTCMP MAY'2025.xlsx",
}

LEGACY_MANUAL_DIR = "May Manual Attedance"
TW_DIR_NAME = "May Time Watch"

PRESENT_MARKS = {"P", "D", "2P", "DP", "WO", "W", "H", "PH", "OD", "POW"}
LEAVE_MARKS = {"L", "CL", "SL", "EL", "ML", "PL", "UL"}
ABSENT_MARKS = {"A", "AB"}
TW_PAID_LEAVE_PREFIXES = ("L", "PL", "CL", "SL", "EL", "ML", "WO", "WOFF", "WEEKOFF", "OFF")


def _powershell_literal(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def ensure_readable_path(path: Path) -> Path:
    """
    Return a readable path for Excel files locked by Excel or OneDrive.
    Copies to a temp file when the original cannot be opened.
    """
    lock_err = None
    try:
        with open(path, "rb"):
            return path
    except OSError as exc:
        if getattr(exc, "errno", None) != 13:
            raise
        lock_err = exc

    cache_dir = Path(tempfile.gettempdir()) / "tw_compare_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    tmp = cache_dir / path.name
    ps = (
        f"Copy-Item -LiteralPath {_powershell_literal(str(path))} "
        f"-Destination {_powershell_literal(str(tmp))} -Force"
    )
    result = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps],
        capture_output=True,
        text=True,
    )
    if result.returncode == 0 and tmp.exists() and tmp.stat().st_size > 0:
        return tmp

    raise PermissionError(
        f"Cannot read '{path.name}'. Close it in Excel, wait for OneDrive sync to finish, "
        f"then click **Load / Refresh from folder** in the sidebar."
    ) from lock_err


def read_excel(source: Path | io.BytesIO, **kwargs) -> pd.DataFrame:
    if isinstance(source, Path):
        source = ensure_readable_path(source)
    return pd.read_excel(source, **kwargs)


def open_excel_file(source: Path | io.BytesIO) -> pd.ExcelFile:
    if isinstance(source, Path):
        source = ensure_readable_path(source)
    return pd.ExcelFile(source)


def normalize_emp_id(value) -> str | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    s = str(value).strip().upper()
    if s in ("NAN", "NONE", ""):
        return None
    s = re.sub(r"[\s\-_]", "", s)
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    # VPRMG59 / VPRTP059 → VPRMG0059 / VPRTP0059 (padding fixes sheet vs TW format gaps)
    m = re.match(r"^(VPR[A-Z]{2})(\d+)$", s)
    if m:
        return m.group(1) + m.group(2).zfill(4)
    return s or None


def normalize_name(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return re.sub(r"[^A-Z0-9]", "", str(value).strip().upper())


def reconcile_by_name(manual: pd.DataFrame, bio: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Link manual ↔ TW rows that share the same site + normalized name but different emp IDs.
    Returns (manual, bio, alias_log) where manual emp_id is aligned to TW id when uniquely matched.
    """
    manual = manual.copy()
    bio = bio.copy()
    manual["_name_key"] = manual["name"].map(normalize_name)
    bio["_name_key"] = bio["name"].map(normalize_name)
    alias_rows: list[dict] = []

    for site in manual["site"].dropna().unique():
        m = manual[(manual["site"] == site) & (manual["_name_key"] != "")]
        b = bio[(bio["site"] == site) & (bio["_name_key"] != "")]
        if m.empty or b.empty:
            continue
        m_idx = m.groupby("_name_key")["emp_id"].apply(lambda x: list(x.dropna().unique())).to_dict()
        b_idx = b.groupby("_name_key")["emp_id"].apply(lambda x: list(x.dropna().unique())).to_dict()
        for nk in set(m_idx) & set(b_idx):
            mids, bids = m_idx[nk], b_idx[nk]
            if len(mids) == 1 and len(bids) == 1 and mids[0] != bids[0]:
                manual.loc[manual["emp_id"] == mids[0], "emp_id"] = bids[0]
                alias_rows.append({
                    "site": site,
                    "name_key": nk,
                    "manual_emp_id": mids[0],
                    "tw_emp_id": bids[0],
                    "match_method": "name",
                })

    manual = manual.drop_duplicates(subset=["site", "emp_id"], keep="first")
    manual = manual.drop(columns=["_name_key"], errors="ignore")
    bio = bio.drop(columns=["_name_key"], errors="ignore")
    return manual, bio, pd.DataFrame(alias_rows)


def infer_site_from_id(emp_id) -> str | None:
    if not emp_id:
        return None
    for site, prefix in SITE_PREFIX.items():
        if emp_id.startswith(prefix):
            return site
    return None


def _clean_mark(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip().upper()


def _mark_weight(mark: str) -> float:
    if not mark:
        return 0.0
    if mark.startswith("2P") or mark.startswith("2"):
        return 1.0
    if mark in PRESENT_MARKS or mark.startswith("P"):
        return 1.0
    if mark.startswith("HLF") or mark.startswith("H"):
        return 0.5
    return 0.0


# ---------------------------------------------------------------------------
# Manual loaders (site-specific)
# ---------------------------------------------------------------------------

def load_manual_magadh(source: Path | io.BytesIO, sheet: str = "Attendance of May 26") -> pd.DataFrame:
    df = read_excel(source, sheet_name=sheet, header=1)
    present_col = "No.of Days \nPresent"
    ot_col = "No.of Days \nOT's"
    leave_col = "No.of Leaves \nClaimed in May-26"
    total_col = "Total  Payable \nDays of May-26"
    rest_col = "Rest Days\n(If Any)"
    out = pd.DataFrame({
        "site": "Magadh",
        "emp_id_raw": df.get("Emp ID"),
        "emp_id": df.get("Emp ID", pd.Series(dtype=object)).apply(normalize_emp_id),
        "name": df.get("Employee Name"),
        "designation": df.get("Designation"),
        "department": df.get("Department/\nRelay", df.get("Department/Relay")),
        "manual_present_days": pd.to_numeric(df.get(present_col), errors="coerce"),
        "manual_absent_days": None,
        "manual_leave_days": pd.to_numeric(df.get(leave_col), errors="coerce"),
        "manual_ot_days": pd.to_numeric(df.get(ot_col), errors="coerce"),
        "manual_week_off": pd.to_numeric(df.get(rest_col), errors="coerce"),
        "manual_total_days": pd.to_numeric(df.get(total_col), errors="coerce"),
    })
    return out


def load_manual_naini(source: Path | io.BytesIO) -> pd.DataFrame:
    final = read_excel(source, sheet_name="FINAL ATTENDANCE MAY-2026", header=5)
    daily = read_excel(source, sheet_name="31-MAY-2026", header=1)
    daily["emp_id"] = daily["EMP ID/PAY CODE"].apply(normalize_emp_id)
    bmap = dict(zip(daily.drop_duplicates("B FORM")["B FORM"], daily.drop_duplicates("B FORM")["emp_id"]))
    final = final[final["S.NO"].notna()].copy()
    final["emp_id"] = final["BFORM"].map(bmap)
    out = pd.DataFrame({
        "site": "Naini",
        "emp_id_raw": final["emp_id"],
        "emp_id": final["emp_id"].apply(normalize_emp_id),
        "name": final.get("NAME"),
        "designation": final.get("DESIGNATION"),
        "department": None,
        "manual_present_days": pd.to_numeric(final.get("TOTAL WORKING DAYS"), errors="coerce"),
        "manual_absent_days": None,
        "manual_leave_days": None,
        "manual_ot_days": pd.to_numeric(final.get("OT DAYS"), errors="coerce"),
        "manual_week_off": pd.to_numeric(final.get("REST DAY"), errors="coerce"),
        "manual_total_days": pd.to_numeric(final.get("TOTAL"), errors="coerce"),
    })
    return out


def load_manual_pakur(source: Path | io.BytesIO) -> pd.DataFrame:
    final = read_excel(source, sheet_name="FINAL ATTEDANCE MAY-2026", header=5)
    total = read_excel(source, sheet_name="TOTAL ATTENDANCE MAY-2026", header=12)
    final = final[final["S.NO"].notna()].copy()
    total["emp_id"] = total["EMP CODE"].apply(normalize_emp_id)
    total = total[total["emp_id"].notna()].copy()
    af_map = dict(zip(total.drop_duplicates("A FORM")["A FORM"], total.drop_duplicates("A FORM")["emp_id"]))
    final["emp_id"] = final["A FORM"].map(af_map)
    out = pd.DataFrame({
        "site": "Pakur",
        "emp_id_raw": final["emp_id"],
        "emp_id": final["emp_id"].apply(normalize_emp_id),
        "name": final.get("NAME"),
        "designation": final.get("DESIGNATION"),
        "department": None,
        "manual_present_days": pd.to_numeric(final.get("WORKING DAYS"), errors="coerce"),
        "manual_absent_days": None,
        "manual_leave_days": None,
        "manual_ot_days": pd.to_numeric(final.get("OT DAYS"), errors="coerce"),
        "manual_week_off": pd.to_numeric(final.get("REST DAY"), errors="coerce"),
        "manual_total_days": pd.to_numeric(final.get("TOTAL"), errors="coerce"),
    })
    return out[out["emp_id"].notna()]


def load_manual_talaipally(source: Path | io.BytesIO, sheet: str | None = None) -> pd.DataFrame:
    xl = open_excel_file(source)
    sheet = sheet or next((s for s in xl.sheet_names if "attendance" in s.lower()), xl.sheet_names[-1])
    raw = read_excel(source, sheet_name=sheet, header=None)
    header_row = next(
        (i for i in range(min(10, len(raw))) if "EMP_ID" in " ".join(str(v).upper() for v in raw.iloc[i].values if pd.notna(v))),
        1,
    )
    sub_row = header_row + 2 if header_row + 2 < len(raw) else header_row + 1
    day_cols: dict[int, int] = {}
    ot_cols: dict[int, int] = {}
    for c in range(raw.shape[1]):
        val = raw.iloc[sub_row, c]
        if isinstance(val, (int, float)) and not pd.isna(val) and 1 <= int(val) <= 31:
            day = int(val)
            day_cols[day] = c
            if c + 1 < raw.shape[1]:
                ot_cols[day] = c + 1

    rows = []
    for r in range(sub_row + 1, len(raw)):
        emp_raw = raw.iloc[r, 1] if raw.shape[1] > 1 else None
        emp_id = normalize_emp_id(emp_raw)
        if not emp_id:
            continue
        name = raw.iloc[r, 2] if raw.shape[1] > 2 else None
        present = 0.0
        ot = 0.0
        leave = 0.0
        absent = 0.0
        for _day, col in day_cols.items():
            mark = _clean_mark(raw.iloc[r, col])
            ot_mark = _clean_mark(raw.iloc[r, ot_cols.get(_day, col + 1)]) if ot_cols.get(_day, col + 1) < raw.shape[1] else ""
            present += _mark_weight(mark)
            if mark in LEAVE_MARKS:
                leave += 1.0
            elif mark in ABSENT_MARKS:
                absent += 1.0
            elif ot_mark and ot_mark not in ("", "NAN"):
                ot += 1.0
        rows.append({
            "site": "Talaipally",
            "emp_id_raw": emp_raw,
            "emp_id": emp_id,
            "name": name,
            "designation": raw.iloc[r, 3] if raw.shape[1] > 3 else None,
            "department": raw.iloc[r, 4] if raw.shape[1] > 4 else None,
            "manual_present_days": present,
            "manual_absent_days": absent,
            "manual_leave_days": leave,
            "manual_ot_days": ot,
            "manual_week_off": None,
            "manual_total_days": present + ot,
        })
    return pd.DataFrame(rows)


MANUAL_LOADERS = {
    "Magadh": load_manual_magadh,
    "Naini": load_manual_naini,
    "Pakur": load_manual_pakur,
    "Talaipally": load_manual_talaipally,
}


def load_manual_for_site(site: str, source: Path | io.BytesIO) -> pd.DataFrame:
    loader = MANUAL_LOADERS.get(site)
    if not loader:
        raise ValueError(f"Unknown site: {site}")
    df = loader(source)
    return df[df["emp_id"].notna()].copy()


def resolve_manual_file(base_or_manual_dir: Path, site: str) -> Path | None:
    """
    Find a site's manual attendance file.
    Supports:
      1) New layout: base/may magadh/<file>, base/may Naini/<file>, ...
      2) Legacy layout: base/May Manual Attedance/<file>  OR  manual_dir/<file>
    """
    fname = SITE_MANUAL_FILES[site]
    candidates: list[Path] = []

    # If caller passed project root, try site folders first
    site_subdir = SITE_MANUAL_DIRS.get(site)
    if site_subdir:
        candidates.append(base_or_manual_dir / site_subdir / fname)
        candidates.append(base_or_manual_dir / LEGACY_MANUAL_DIR / fname)

    # If caller passed the legacy manual folder directly
    candidates.append(base_or_manual_dir / fname)

    # Parent of legacy folder → site folders
    parent = base_or_manual_dir.parent
    if site_subdir:
        candidates.append(parent / site_subdir / fname)

    for path in candidates:
        if path.exists():
            return path
    return None


def load_manual_from_folder(base_or_manual_dir: Path) -> pd.DataFrame:
    """Load all site manual attendance files from project root or legacy folder."""
    frames = []
    missing = []
    for site in SITE_MANUAL_FILES:
        path = resolve_manual_file(base_or_manual_dir, site)
        if path is None:
            missing.append(site)
            continue
        frames.append(load_manual_for_site(site, path))
    if not frames:
        raise FileNotFoundError(
            f"No manual attendance files found under {base_or_manual_dir}. "
            f"Expected site folders: {', '.join(SITE_MANUAL_DIRS.values())} "
            f"or legacy folder '{LEGACY_MANUAL_DIR}'. Missing sites: {', '.join(missing)}"
        )
    return pd.concat(frames, ignore_index=True)


# ---------------------------------------------------------------------------
# Time Watch loaders
# ---------------------------------------------------------------------------

def load_timewatch_monthly(source: Path | io.BytesIO) -> pd.DataFrame:
    xl = open_excel_file(source)
    sheet = "Sheet2" if "Sheet2" in xl.sheet_names else xl.sheet_names[0]
    df = read_excel(source, sheet_name=sheet)
    pay_col = next((c for c in df.columns if str(c).upper().replace(" ", "") in ("PAYCODE", "PAY CODE")), "PayCode")
    out = pd.DataFrame({
        "emp_id_raw": df[pay_col],
        "emp_id": df[pay_col].apply(normalize_emp_id),
        "name": df.get("Name"),
        "designation": df.get("Designation"),
        "bio_present_days": pd.to_numeric(df.get("PresentDays"), errors="coerce"),
        "bio_absent_days": pd.to_numeric(df.get("AbsentDays"), errors="coerce"),
        "bio_week_off_days": pd.to_numeric(df.get("WeekOffDays"), errors="coerce"),
        "bio_mis_days": None,
        "bio_half_days": None,
        "bio_total_minutes": pd.to_numeric(df.get("TotalMinutes"), errors="coerce"),
        "bio_total_hours": df.get("TotalWorkingHours").astype(str) if "TotalWorkingHours" in df.columns else None,
        "tw_days_covered": None,
    })
    out["site"] = out["emp_id"].apply(infer_site_from_id)
    return out[out["emp_id"].notna()].copy()


def read_timewatch_daily_excel(src: Path | io.BytesIO, sheet_name: str) -> pd.DataFrame:
    """Read one Time Watch daily export (DailyPerformance or DailyAttendance layout)."""

    def _normalize(df: pd.DataFrame) -> pd.DataFrame:
        rename = {}
        for c in df.columns:
            key = str(c).strip().lower().replace(" ", "")
            if key == "paycode":
                rename[c] = "PayCode"
        out = df.rename(columns=rename)
        if "Status" in out.columns:
            out["Status"] = out["Status"].astype(str).str.strip()
        return out

    df = _normalize(read_excel(src, sheet_name=sheet_name))
    if "PayCode" in df.columns:
        return df
    # Daily Attendance report: title rows then header on row 10 (0-based row 9)
    return _normalize(read_excel(src, sheet_name=sheet_name, header=9))


def load_timewatch_daily_files(sources: list[Path | io.BytesIO]) -> pd.DataFrame:
    frames = []
    for src in sources:
        xl = open_excel_file(src)
        sheet = "DailyPerformance" if "DailyPerformance" in xl.sheet_names else xl.sheet_names[0]
        df = read_timewatch_daily_excel(src, sheet)
        if "PayCode" not in df.columns:
            continue
        if isinstance(src, Path):
            day = int(src.stem.split(".")[0]) if src.stem.replace(".", "").isdigit() else None
        else:
            day = None
        df["tw_day"] = day
        frames.append(df)
    tw = pd.concat(frames, ignore_index=True)
    tw["emp_id"] = tw["PayCode"].apply(normalize_emp_id)
    tw["status_clean"] = tw["Status"].astype(str).str.strip().str.upper()
    tw["is_present"] = (
        tw["status_clean"].str.startswith("P")
        | tw["status_clean"].str.startswith("MIS")
    )
    for prefix in TW_PAID_LEAVE_PREFIXES:
        tw["is_present"] = tw["is_present"] | tw["status_clean"].str.startswith(prefix)
    tw["is_absent"] = tw["status_clean"].str.startswith("A")
    tw["is_mis"] = tw["status_clean"].str.startswith("MIS")
    tw["is_half"] = tw["status_clean"].str.startswith("HLF")
    tw["is_manual_override"] = tw.get("Manual", pd.Series(index=tw.index)).astype(str).str.upper().eq("Y")

    agg = tw.groupby("emp_id").agg(
        bio_present_days=("is_present", "sum"),
        bio_absent_days=("is_absent", "sum"),
        bio_mis_days=("is_mis", "sum"),
        bio_half_days=("is_half", "sum"),
        bio_manual_overrides=("is_manual_override", "sum"),
        tw_days_covered=("tw_day", "nunique"),
        name=("Name", "first"),
        designation=("Designation", "first"),
        emp_id_raw=("PayCode", "first"),
    ).reset_index()
    agg["bio_week_off_days"] = None
    agg["bio_total_minutes"] = None
    agg["bio_total_hours"] = None
    agg["site"] = agg["emp_id"].apply(infer_site_from_id)
    return agg[agg["emp_id"].notna()].copy()


def load_timewatch_from_folder(tw_dir: Path) -> pd.DataFrame:
    files = sorted(
        [p for p in tw_dir.glob("*.xlsx") if p.stem.split(".")[0].isdigit()],
        key=lambda p: int(p.stem.split(".")[0]),
    )
    if not files:
        raise FileNotFoundError(f"No Time Watch daily xlsx files (e.g. 1.05.xlsx) in {tw_dir}")
    return load_timewatch_daily_files(files)


def dedupe_biometric(df: pd.DataFrame) -> pd.DataFrame:
    df = df.sort_values(["emp_id", "bio_present_days"], ascending=[True, False], na_position="last")
    return df.drop_duplicates(subset="emp_id", keep="first").reset_index(drop=True)


# ---------------------------------------------------------------------------
# Comparison
# ---------------------------------------------------------------------------

def assign_difference_reason(row) -> str:
    status = row.get("status") or ""
    ot = 0.0 if pd.isna(row.get("manual_ot_days")) else float(row["manual_ot_days"])
    diff = row.get("present_days_diff")
    core_diff = row.get("core_days_diff")
    tw_days = row.get("tw_days_covered")
    manual_present = row.get("manual_present_days")

    if status == "Manual Only":
        return "Not registered in Time Watch — manual attendance only"
    if status == "Biometric Only":
        return "In Time Watch only — not on manual attendance sheet"
    if status == "Match":
        return "Match — manual and Time Watch present days are equal"

    if status == "Manual Higher":
        reasons = []
        if tw_days and manual_present and not pd.isna(manual_present):
            gap_days = 31 - float(tw_days)
            if gap_days >= 1 and diff and float(diff) <= gap_days + ot + 1:
                reasons.append(f"Time Watch export covers only {int(tw_days)} days (missing end-of-month days)")
        if ot > 0:
            reasons.append(f"Manual includes {ot:g} OT/extra day(s) not counted in Time Watch present")
        if core_diff is not None and not pd.isna(core_diff) and abs(float(core_diff)) <= 0.01:
            return "Fully explained: gap is OT/extra days only (not in Time Watch present count)"
        if reasons:
            remaining = float(diff) - ot if diff is not None and not pd.isna(diff) else None
            msg = "; ".join(reasons)
            if remaining and remaining > 0.5:
                msg += f"; {remaining:.0f} day(s) still to verify"
            return msg
        return "Present days mismatch — check punches, leaves, or manual marks"

    if status == "Biometric Higher":
        mis = row.get("bio_mis_days")
        if mis and not pd.isna(mis) and float(mis) > 0:
            return "Time Watch shows more present — manual may be under-marked; check MIS/missing punches in TW"
        return "Time Watch shows more present days — manual may be under-marked or missing entries"
    return str(status)


def build_comparison(manual: pd.DataFrame, bio: pd.DataFrame) -> pd.DataFrame:
    manual = manual[manual["emp_id"].notna()].copy()
    bio = dedupe_biometric(bio[bio["emp_id"].notna()].copy())
    manual, bio, name_aliases = reconcile_by_name(manual, bio)

    m_cols = {
        "site": "site",
        "emp_id": "emp_id",
        "emp_id_raw": "manual_emp_id",
        "name": "name",
        "designation": "designation",
        "department": "department",
        "manual_present_days": "manual_present_days",
        "manual_absent_days": "manual_absent_days",
        "manual_leave_days": "manual_leave_days",
        "manual_ot_days": "manual_ot_days",
        "manual_week_off": "manual_week_off",
        "manual_total_days": "manual_total_days",
    }
    b_cols = {
        "site": "site",
        "emp_id": "emp_id",
        "emp_id_raw": "biometric_emp_id",
        "name": "bio_name",
        "designation": "bio_designation",
        "bio_present_days": "bio_present_days",
        "bio_absent_days": "bio_absent_days",
        "bio_week_off_days": "bio_week_off_days",
        "bio_mis_days": "bio_mis_days",
        "bio_half_days": "bio_half_days",
        "bio_manual_overrides": "bio_manual_overrides",
        "tw_days_covered": "tw_days_covered",
        "bio_total_minutes": "bio_total_minutes",
        "bio_total_hours": "bio_total_hours",
    }

    m = manual[[c for c in m_cols if c in manual.columns]].rename(columns={k: v for k, v in m_cols.items() if k in manual.columns})
    b = bio[[c for c in b_cols if c in bio.columns]].rename(columns={k: v for k, v in b_cols.items() if k in bio.columns})

    merged = m.merge(b, on=["emp_id", "site"], how="outer", suffixes=("", "_dup"))
    merged["name"] = merged["name"].combine_first(merged.get("bio_name"))
    merged["designation"] = merged["designation"].combine_first(merged.get("bio_designation"))
    if "bio_name" in merged.columns:
        merged = merged.drop(columns=["bio_name"])
    if "bio_designation" in merged.columns:
        merged = merged.drop(columns=["bio_designation"])

    df = merged
    df["manual_core_days"] = df["manual_present_days"] - df["manual_ot_days"].fillna(0)
    df["present_days_diff"] = df["manual_present_days"] - df["bio_present_days"]
    df["core_days_diff"] = df["manual_core_days"] - df["bio_present_days"]
    df["bio_working_days"] = df["bio_present_days"].fillna(0) + df["bio_absent_days"].fillna(0)

    def status_row(row):
        mp, bp = row["manual_present_days"], row["bio_present_days"]
        if pd.isna(bp) and pd.notna(mp):
            return "Manual Only"
        if pd.isna(mp) and pd.notna(bp):
            return "Biometric Only"
        if pd.isna(mp) and pd.isna(bp):
            return "Unknown"
        if abs(float(mp) - float(bp)) < 0.01:
            return "Match"
        return "Manual Higher" if float(mp) > float(bp) else "Biometric Higher"

    df["status"] = df.apply(status_row, axis=1)
    df["difference_reason"] = df.apply(assign_difference_reason, axis=1)

    # Flag rows linked by name (reduces false Manual Only / TW Only)
    if not name_aliases.empty:
        alias_tw = set(name_aliases["tw_emp_id"])
        df["id_match_method"] = df["emp_id"].apply(lambda x: "name+id" if x in alias_tw else "emp_id")
    else:
        df["id_match_method"] = "emp_id"

    return df.sort_values(["site", "emp_id"]).reset_index(drop=True)


def site_summary(comparison: pd.DataFrame) -> pd.DataFrame:
    df = comparison[comparison["site"].notna()].copy()
    in_both = ~df["status"].isin(["Manual Only", "Biometric Only", "Unknown"])
    only_manual = df["status"].eq("Manual Only")
    only_bio = df["status"].eq("Biometric Only")
    both_diff = df["status"].isin(["Manual Higher", "Biometric Higher"])
    ot_expl = both_diff & df["core_days_diff"].notna() & (df["core_days_diff"].abs() < 0.01)
    still = both_diff & ~ot_expl

    out = pd.DataFrame({
        "Site": df["site"],
        "Total Employees": 1,
        "Matched": df["status"].eq("Match").astype(int),
        "In Both": in_both.astype(int),
        "Only Manual (not in TW)": only_manual.astype(int),
        "Only TW (not in manual)": only_bio.astype(int),
        "Differences": both_diff.astype(int),
        "OT Explained": ot_expl.astype(int),
        "Still to Verify": still.astype(int),
    }).groupby("Site", as_index=False).sum(numeric_only=True)

    total = out.drop(columns=["Site"]).sum(numeric_only=True).to_dict()
    total["Site"] = "ALL"
    return pd.concat([pd.DataFrame([total]), out], ignore_index=True)


EXPORT_COLUMNS = [
    "site", "emp_id", "name", "designation", "department",
    "manual_present_days", "manual_absent_days", "manual_leave_days", "manual_ot_days",
    "manual_week_off", "manual_total_days", "manual_core_days",
    "bio_present_days", "bio_absent_days", "bio_week_off_days", "bio_mis_days", "bio_half_days",
    "tw_days_covered", "bio_working_days",
    "present_days_diff", "core_days_diff", "status", "difference_reason",
]

EXPORT_HEADERS = [
    "Site", "Employee ID", "Name", "Designation", "Department",
    "Manual Present", "Manual Absent", "Manual Leave", "Manual OT",
    "Manual Week Off", "Manual Total/Payable", "Manual Core (Present-OT)",
    "TW Present", "TW Absent", "TW Week Off", "TW MIS", "TW Half Day",
    "TW Days in Export", "TW Working (P+A)",
    "Raw Diff", "Core Diff", "Status", "Why Different?",
]


def export_to_excel(comparison: pd.DataFrame, output: Path | io.BytesIO) -> None:
    summary = site_summary(comparison)
    diffs = comparison[~comparison["status"].isin(["Match", "Manual Only", "Biometric Only"])]
    manual_only = comparison[comparison["status"] == "Manual Only"]
    bio_only = comparison[comparison["status"] == "Biometric Only"]

    wb = Workbook()
    wb.remove(wb.active)

    def write_sheet(title, df, banner_lines):
        ws = wb.create_sheet(title)
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=14)
        for i, line in enumerate(banner_lines, start=2):
            ws.cell(row=i, column=1, value=line)
        header_row = len(banner_lines) + 3
        cols = [c for c in EXPORT_COLUMNS if c in df.columns]
        headers = EXPORT_HEADERS[: len(cols)]
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=c, value=h)
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9E1F2")
        sub = df[cols]
        for r_idx, row in enumerate(sub.itertuples(index=False), start=header_row + 1):
            for c_idx, val in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=None if pd.isna(val) else val)

    write_sheet("How to Read", pd.DataFrame(), [])
    ws = wb["How to Read"]
    notes = [
        ("HOW TO READ", ""),
        ("Raw Diff", "= Manual Present - Time Watch Present"),
        ("Core Diff", "= (Manual Present - OT) - Time Watch Present"),
        ("Manual Only", "Employee on manual register but NOT in Time Watch"),
        ("OT Explained", "Difference disappears after removing OT from manual"),
        ("TW Days in Export", "Number of daily files aggregated (e.g. 29 = missing 30-31 May)"),
    ]
    for r, (a, b) in enumerate(notes, start=1):
        ws.cell(row=r, column=1, value=a)
        ws.cell(row=r, column=2, value=b)

    ws_sum = wb.create_sheet("Site Summary")
    ws_sum["A1"] = "Site-wise Summary"
    ws_sum["A1"].font = Font(bold=True, size=12)
    for c, col in enumerate(summary.columns, start=1):
        ws_sum.cell(row=3, column=c, value=col).font = Font(bold=True)
    for r, row in enumerate(summary.itertuples(index=False), start=4):
        for c, val in enumerate(row, start=1):
            ws_sum.cell(row=r, column=c, value=None if pd.isna(val) else val)

    write_sheet("Differences", diffs, [
        "Employees in BOTH manual and Time Watch but present days differ.",
        f"Total: {len(diffs)}",
    ])
    write_sheet("All Employees", comparison, ["Full comparison for all employees."])
    write_sheet("Manual Only", manual_only, [
        "NOT registered in Time Watch.",
        f"Total: {len(manual_only)}",
    ])
    write_sheet("TW Only", bio_only, [
        "In Time Watch but not on manual sheet.",
        f"Total: {len(bio_only)}",
    ])

    wb.save(output)


def run_comparison_from_folder(base_dir: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    tw_dir = base_dir / TW_DIR_NAME
    manual = load_manual_from_folder(base_dir)
    bio = load_timewatch_from_folder(tw_dir)
    comparison = build_comparison(manual, bio)
    summary = site_summary(comparison)
    return comparison, summary
