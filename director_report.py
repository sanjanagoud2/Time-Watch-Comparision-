"""
Director-ready reports: daily & monthly attendance proof + salary validation.
"""

from __future__ import annotations

import io
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from attendance_engine import (
    LEGACY_MANUAL_DIR,
    SITE_MANUAL_DIRS,
    SITE_MANUAL_FILES,
    SITE_PREFIX,
    TW_DIR_NAME,
    _clean_mark,
    _mark_weight,
    build_comparison,
    infer_site_from_id,
    load_manual_from_folder,
    load_timewatch_from_folder,
    normalize_emp_id,
    normalize_name,
    open_excel_file,
    read_excel,
    read_timewatch_daily_excel,
    resolve_manual_file,
    site_summary,
)
from registration_analysis import enrich_salary_matches

SALARY_FILES = {
    "Magadh": ("2026 -05 - VPR Salaries (May 2026).xlsx", "Salary - May 2026", 1),
    "Naini": ("MAY-26 Salaries NAINI.xlsx", "Paysheet", 0),
    "Pakur": ("PACHHWARA SALARY DETAILS May-2026.xlsx", "May-2026", 4),
    "Talaipally": ("Salaries TCMP May-26-1 (1).xlsx", "SALARY-MAY'26", 4),
}


def resolve_project_root(base_or_manual_dir: Path) -> Path:
    """Accept project root or legacy May Manual folder; return project root."""
    name = base_or_manual_dir.name
    if name == LEGACY_MANUAL_DIR or name.lower() in {v.lower() for v in SITE_MANUAL_DIRS.values()}:
        return base_or_manual_dir.parent
    return base_or_manual_dir


def resolve_salary_file(base_or_manual_dir: Path, site: str) -> Path | None:
    fname, _, _ = SALARY_FILES[site]
    root = resolve_project_root(base_or_manual_dir)
    candidates = [
        root / SITE_MANUAL_DIRS[site] / fname,
        root / LEGACY_MANUAL_DIR / fname,
        base_or_manual_dir / fname,
    ]
    for path in candidates:
        if path.exists():
            return path
    return None


LEAVE_MARKS = {"L", "CL", "SL", "EL", "ML", "PL", "UL"}
ABSENT_MARKS = {"A", "AB"}
TW_PAID_LEAVE_PREFIXES = ("L", "PL", "CL", "SL", "EL", "ML", "WO", "WOFF", "WEEKOFF", "OFF")


def _classify_manual_mark(mark: str) -> dict:
    m = _clean_mark(mark)
    if not m:
        return {"present": 0.0, "leave": 0.0, "absent": 0.0, "ot": 0.0, "label": ""}
    if m in LEAVE_MARKS or m.startswith("L"):
        return {"present": 0.0, "leave": 1.0, "absent": 0.0, "ot": 0.0, "label": m}
    if m in ABSENT_MARKS or m.startswith("A"):
        return {"present": 0.0, "leave": 0.0, "absent": 1.0, "ot": 0.0, "label": m}
    w = _mark_weight(m)
    if w > 0:
        ot = 1.0 if m.startswith("2") or "OT" in m else 0.0
        return {"present": w, "leave": 0.0, "absent": 0.0, "ot": ot, "label": m}
    return {"present": 0.0, "leave": 0.0, "absent": 0.0, "ot": 0.0, "label": m}


def _classify_tw_status(status: str) -> dict:
    s = _clean_mark(status)
    if s.startswith("P"):
        return {"present": 1.0, "absent": 0.0, "mis": 0.0, "half": 0.0, "label": s}
    if s.startswith("MIS"):
        # User rule: missed punch should still be treated as present.
        return {"present": 1.0, "absent": 0.0, "mis": 1.0, "half": 0.0, "label": s}
    if any(s.startswith(prefix) for prefix in TW_PAID_LEAVE_PREFIXES):
        # User rule: TW leave/weekoff should be treated as paid/non-absent day.
        return {"present": 1.0, "absent": 0.0, "mis": 0.0, "half": 0.0, "label": s}
    if s.startswith("A"):
        return {"present": 0.0, "absent": 1.0, "mis": 0.0, "half": 0.0, "label": s}
    if s.startswith("HLF"):
        return {"present": 0.5, "absent": 0.0, "mis": 0.0, "half": 1.0, "label": s}
    return {"present": 0.0, "absent": 0.0, "mis": 0.0, "half": 0.0, "label": s}


def load_manual_daily_long(base_or_manual_dir: Path) -> pd.DataFrame:
    rows: list[dict] = []
    root = resolve_project_root(base_or_manual_dir)
    mapping = {
        "Magadh": ("Attendance of May 26", 1, "Emp ID", "Employee Name"),
        "Naini": ("31-MAY-2026", 1, "EMP ID/PAY CODE", "NAME"),
        "Pakur": ("TOTAL ATTENDANCE MAY-2026", 12, "EMP CODE", "NAME"),
    }
    for site, (sheet, header, id_col, name_col) in mapping.items():
        path = resolve_manual_file(root, site)
        if path is None:
            continue
        df = read_excel(path, sheet_name=sheet, header=header)
        df["emp_id"] = df[id_col].apply(normalize_emp_id)
        df = df[df["emp_id"].notna()]
        day_cols = [c for c in df.columns if str(c).strip().isdigit() and 1 <= int(str(c).strip()) <= 31]
        for _, row in df.iterrows():
            for dc in day_cols:
                day = int(str(dc).strip())
                mark = row.get(dc)
                cls = _classify_manual_mark(mark)
                rows.append({
                    "site": site,
                    "emp_id": row["emp_id"],
                    "name": row.get(name_col),
                    "day": day,
                    "manual_mark": cls["label"],
                    "manual_present": cls["present"],
                    "manual_leave": cls["leave"],
                    "manual_absent": cls["absent"],
                    "manual_ot_day": cls["ot"],
                })

    tala_path = resolve_manual_file(root, "Talaipally")
    if tala_path is not None:
        raw = read_excel(tala_path, sheet_name="Attendance-31.05.2025", header=None)
        header_row = 1
        sub_row = 3
        day_cols: dict[int, int] = {}
        ot_cols: dict[int, int] = {}
        for c in range(raw.shape[1]):
            val = raw.iloc[sub_row, c]
            if isinstance(val, (int, float)) and not pd.isna(val) and 1 <= int(val) <= 31:
                day_cols[int(val)] = c
                ot_cols[int(val)] = c + 1
        for r in range(sub_row + 1, len(raw)):
            emp_id = normalize_emp_id(raw.iloc[r, 1])
            if not emp_id:
                continue
            name = raw.iloc[r, 2]
            for day, col in day_cols.items():
                mark = raw.iloc[r, col]
                cls = _classify_manual_mark(mark)
                ot_mark = _clean_mark(raw.iloc[r, ot_cols.get(day, col + 1)]) if ot_cols.get(day, col + 1) < raw.shape[1] else ""
                ot_day = 1.0 if ot_mark and ot_mark not in ("", "NAN") else cls["ot"]
                rows.append({
                    "site": "Talaipally",
                    "emp_id": emp_id,
                    "name": name,
                    "day": day,
                    "manual_mark": cls["label"],
                    "manual_present": cls["present"],
                    "manual_leave": cls["leave"],
                    "manual_absent": cls["absent"],
                    "manual_ot_day": ot_day,
                })

    return pd.DataFrame(rows)


def load_timewatch_daily_long(tw_dir: Path) -> pd.DataFrame:
    rows: list[dict] = []
    files = sorted(
        [p for p in tw_dir.glob("*.xlsx") if p.stem.split(".")[0].isdigit()],
        key=lambda p: int(p.stem.split(".")[0]),
    )
    for f in files:
        day = int(f.stem.split(".")[0]) if f.stem.split(".")[0].isdigit() else None
        xl = open_excel_file(f)
        sheet = "DailyPerformance" if "DailyPerformance" in xl.sheet_names else xl.sheet_names[0]
        df = read_timewatch_daily_excel(f, sheet)
        if "PayCode" not in df.columns:
            continue
        df["emp_id"] = df["PayCode"].apply(normalize_emp_id)
        df = df[df["emp_id"].notna()]
        for _, row in df.iterrows():
            cls = _classify_tw_status(row.get("Status"))
            rows.append({
                "site": infer_site_from_id(row["emp_id"]),
                "emp_id": row["emp_id"],
                "name": row.get("Name"),
                "day": day,
                "tw_status": cls["label"],
                "tw_present": cls["present"],
                "tw_absent": cls["absent"],
                "tw_mis": cls["mis"],
                "tw_half": cls["half"],
                "tw_in": row.get("IN"),
                "tw_out": row.get("OUT"),
                "tw_lunch_out": row.get("Lunch Out"),
                "tw_lunch_in": row.get("Lunch In"),
                "tw_hours_worked": row.get("Hours Worked"),
                "tw_ot_hours": row.get("OT"),
                "tw_manual_override": str(row.get("Manual", "")).upper() == "Y",
            })
    return pd.DataFrame(rows)


def _pick_col(df: pd.DataFrame, *names: str):
    lookup = {str(c).strip().upper().replace("\n", " "): c for c in df.columns}
    for n in names:
        key = n.strip().upper().replace("\n", " ")
        if key in lookup:
            return lookup[key]
    for c in df.columns:
        cu = str(c).upper().replace("\n", " ")
        for n in names:
            if n.upper() in cu:
                return c
    return None


def load_salary_unified(base_or_manual_dir: Path) -> pd.DataFrame:
    frames = []
    root = resolve_project_root(base_or_manual_dir)
    for site, (fname, sheet, header) in SALARY_FILES.items():
        path = resolve_salary_file(root, site)
        if path is None:
            continue
        df = read_excel(path, sheet_name=sheet, header=header)
        df = df[df.iloc[:, 0].notna()].copy()

        if site == "Magadh":
            emp_col = _pick_col(df, "Emp ID")
            out = pd.DataFrame({
                "site": site,
                "emp_id": df[emp_col].apply(normalize_emp_id),
                "name": df[_pick_col(df, "Employee Name")],
                "salary_working_days": pd.to_numeric(df[_pick_col(df, "Working Days", "Working\nDays")], errors="coerce"),
                "salary_present_days": pd.to_numeric(df[_pick_col(df, "Present Days", "Present\nDays")], errors="coerce"),
                "salary_ot_days": pd.to_numeric(df[_pick_col(df, "No.of OT's", "No.of\nOT's")], errors="coerce"),
                "salary_leave_days": pd.to_numeric(df[_pick_col(df, "No.of Leaves")], errors="coerce"),
                "salary_payable_days": pd.to_numeric(df[_pick_col(df, "Total Payable Days", "Total\nPayable Days")], errors="coerce"),
                "wage_per_day": pd.to_numeric(df[_pick_col(df, "Wage/Day", "Wage/\nDay")], errors="coerce"),
                "salary_month": pd.to_numeric(df[_pick_col(df, "Salary/Month", "Salary/\nMonth")], errors="coerce"),
                "working_days_salary": pd.to_numeric(df[_pick_col(df, "Working Days Salary", "Working Days\nSalary")], errors="coerce"),
                "ot_days_salary": pd.to_numeric(df[_pick_col(df, "OT Days Salary", "OT Days\nSalary")], errors="coerce"),
                "gross_earnings": pd.to_numeric(df[_pick_col(df, "Gross Earnings", "Gross\nEarnings")], errors="coerce"),
                "net_payable": pd.to_numeric(df[_pick_col(df, "Net Payable", "Net\nPayable")], errors="coerce"),
            })
        elif site == "Naini":
            bform_map_path = resolve_manual_file(root, "Naini")
            bmap = {}
            if bform_map_path is not None and bform_map_path.exists():
                daily = read_excel(bform_map_path, sheet_name="31-MAY-2026", header=1)
                daily["emp_id"] = daily["EMP ID/PAY CODE"].apply(normalize_emp_id)
                bmap = dict(zip(daily.drop_duplicates("B FORM")["B FORM"], daily.drop_duplicates("B FORM")["emp_id"]))
                try:
                    final = read_excel(bform_map_path, sheet_name="FINAL ATTENDANCE MAY-2026", header=5)
                    final = final[final["S.NO"].notna()]
                    for _, fr in final.iterrows():
                        bf = fr.get("BFORM")
                        eid = bmap.get(bf)
                        if bf is not None and eid and bf not in bmap:
                            bmap[bf] = eid
                except Exception:
                    pass
            aform = pd.to_numeric(df[_pick_col(df, "A FORM")], errors="coerce")
            out = pd.DataFrame({
                "site": site,
                "emp_id": aform.map(bmap),
                "name": df[_pick_col(df, "NAME")],
                "salary_working_days": pd.to_numeric(df[_pick_col(df, "Working days")], errors="coerce"),
                "salary_present_days": pd.to_numeric(df[_pick_col(df, "No. of working days")], errors="coerce"),
                "salary_ot_days": 0,
                "salary_leave_days": None,
                "salary_payable_days": pd.to_numeric(df[_pick_col(df, "No. of working days")], errors="coerce"),
                "wage_per_day": pd.to_numeric(df[_pick_col(df, "WAGE")], errors="coerce"),
                "salary_month": None,
                "working_days_salary": pd.to_numeric(df[_pick_col(df, "Working days salary")], errors="coerce"),
                "ot_days_salary": 0,
                "gross_earnings": pd.to_numeric(df[_pick_col(df, "TOTAL Gross Salary")], errors="coerce"),
                "net_payable": pd.to_numeric(df[_pick_col(df, "Net Payable")], errors="coerce"),
            })
        elif site == "Pakur":
            total_path = resolve_manual_file(root, "Pakur")
            af_map = {}
            if total_path is not None and total_path.exists():
                total = read_excel(total_path, sheet_name="TOTAL ATTENDANCE MAY-2026", header=12)
                total["emp_id"] = total["EMP CODE"].apply(normalize_emp_id)
                af_map = dict(zip(total.drop_duplicates("A FORM")["A FORM"], total.drop_duplicates("A FORM")["emp_id"]))
            aform = pd.to_numeric(df[_pick_col(df, "A FORM")], errors="coerce")
            out = pd.DataFrame({
                "site": site,
                "emp_id": aform.map(af_map),
                "name": df[_pick_col(df, "NAME")],
                "salary_working_days": pd.to_numeric(df[_pick_col(df, "Working days")], errors="coerce"),
                "salary_present_days": pd.to_numeric(df[_pick_col(df, "Working days")], errors="coerce"),
                "salary_ot_days": pd.to_numeric(df[_pick_col(df, "OT DAYS")], errors="coerce"),
                "salary_leave_days": pd.to_numeric(df[_pick_col(df, "LEAVE & LWW")], errors="coerce"),
                "salary_payable_days": pd.to_numeric(df[_pick_col(df, "No. of Pay Day's")], errors="coerce"),
                "wage_per_day": pd.to_numeric(df[_pick_col(df, "WAGE/DAY")], errors="coerce"),
                "salary_month": pd.to_numeric(df[_pick_col(df, "SALARY/MONTH")], errors="coerce"),
                "working_days_salary": pd.to_numeric(df[_pick_col(df, "Working days salary")], errors="coerce"),
                "ot_days_salary": pd.to_numeric(df[_pick_col(df, "OT DAYS SALARY")], errors="coerce"),
                "gross_earnings": pd.to_numeric(df[_pick_col(df, "GROSS EARNINGS")], errors="coerce"),
                "net_payable": pd.to_numeric(df[_pick_col(df, "Net Payable")], errors="coerce"),
            })
        else:  # Talaipally
            out = pd.DataFrame({
                "site": site,
                "emp_id": df[_pick_col(df, "EMP_ID")].apply(normalize_emp_id),
                "name": df[_pick_col(df, "NAME")],
                "salary_working_days": pd.to_numeric(df[_pick_col(df, "Working Days ")], errors="coerce"),
                "salary_present_days": pd.to_numeric(df[_pick_col(df, "Present Days ", "Actual Present Days")], errors="coerce"),
                "salary_ot_days": pd.to_numeric(df[_pick_col(df, "OT")], errors="coerce"),
                "salary_leave_days": pd.to_numeric(df[_pick_col(df, "Leave ", "Leave")], errors="coerce"),
                "salary_payable_days": pd.to_numeric(df[_pick_col(df, "Total Payable Days")], errors="coerce"),
                "wage_per_day": pd.to_numeric(df[_pick_col(df, "WAGE/DAY")], errors="coerce"),
                "salary_month": pd.to_numeric(df[_pick_col(df, "SALARY/MONTH")], errors="coerce"),
                "working_days_salary": pd.to_numeric(df[_pick_col(df, "Working Days Salary")], errors="coerce"),
                "ot_days_salary": pd.to_numeric(df[_pick_col(df, "EXTRA & OT DAYS SALARY")], errors="coerce"),
                "gross_earnings": pd.to_numeric(df[_pick_col(df, "GROSS EARNINGS")], errors="coerce"),
                "net_payable": pd.to_numeric(df[_pick_col(df, "Net Payable")], errors="coerce"),
            })
        frames.append(out)
    if not frames:
        return pd.DataFrame()
    sal = pd.concat(frames, ignore_index=True)
    sal["name_key"] = sal["name"].map(normalize_name)
    return sal


def build_day_mismatch_proof(manual_daily: pd.DataFrame, tw_daily: pd.DataFrame, emp_id: str, max_examples: int = 8) -> str:
    m = manual_daily[manual_daily["emp_id"] == emp_id].set_index("day")
    t = tw_daily[tw_daily["emp_id"] == emp_id].set_index("day")
    days = sorted(set(m.index) | set(t.index))
    proofs = []
    for d in days:
        mm = m.loc[d] if d in m.index else None
        tt = t.loc[d] if d in t.index else None
        if mm is not None and isinstance(mm, pd.DataFrame):
            mm = mm.iloc[0]
        if tt is not None and isinstance(tt, pd.DataFrame):
            tt = tt.iloc[0]
        m_pres = float(mm["manual_present"]) if mm is not None and pd.notna(mm.get("manual_present")) else 0
        t_pres = float(tt["tw_present"]) if tt is not None and pd.notna(tt.get("tw_present")) else 0
        m_mark = mm.get("manual_mark", "") if mm is not None else "—"
        t_stat = tt.get("tw_status", "—") if tt is not None else "NO TW"
        if abs(m_pres - t_pres) >= 0.01 or (m_mark and t_stat == "NO TW"):
            leave_note = " [LEAVE]" if mm is not None and float(mm.get("manual_leave", 0) or 0) > 0 else ""
            ot_note = " [OT]" if mm is not None and float(mm.get("manual_ot_day", 0) or 0) > 0 else ""
            proofs.append(f"Day-{int(d):02d}: Manual={m_mark}{leave_note}{ot_note}, TW={t_stat}")
        if len(proofs) >= max_examples:
            break
    return " | ".join(proofs) if proofs else "No day-level mismatch in available TW export days"


def _salary_verdict(row) -> str:
    gross = row.get("gross_earnings")
    wds = row.get("working_days_salary")
    ots = row.get("ot_days_salary")
    payable = row.get("salary_payable_days")
    manual_total = row.get("manual_total_days")
    manual_pres = row.get("manual_present_days")
    tw_present = row.get("bio_present_days")
    manual_ot = float(row.get("manual_ot_days") or 0)
    sal_ot = float(row.get("salary_ot_days") or 0)

    if row.get("status") == "Manual Only":
        return "Paid on manual — NOT in Time Watch (verify registration)"
    if pd.isna(gross):
        return "No salary record"

    parts = []

    # Payable days vs sources
    if pd.notna(payable) and pd.notna(manual_total) and abs(float(payable) - float(manual_total)) <= 0.5:
        parts.append("Payable days = manual total (salary follows manual register)")
    elif pd.notna(payable) and pd.notna(manual_pres) and abs(float(payable) - float(manual_pres) - sal_ot) <= 1:
        parts.append("Payable days ≈ manual present + salary OT")
    elif pd.notna(payable) and pd.notna(tw_present) and float(payable) > float(tw_present) + manual_ot + 0.5:
        parts.append(
            f"Salary on {payable:g} days but TW only {tw_present:g} present — paid on manual, not TW"
        )

    # TW gap
    if pd.notna(tw_present) and pd.notna(manual_pres) and float(manual_pres) > float(tw_present) + 0.5:
        parts.append(f"Manual present {manual_pres:g} vs TW {tw_present:g} — difference not in TW")

    # OT proof
    if manual_ot > 0 or sal_ot > 0:
        parts.append(f"OT: manual {manual_ot:g}d, salary {sal_ot:g}d")

    # Leave
    ml = row.get("manual_leave_days")
    sl = row.get("salary_leave_days")
    if (pd.notna(ml) and float(ml) > 0) or (pd.notna(sl) and float(sl) > 0):
        parts.append(f"Leave: manual {ml or 0}, salary {sl or 0}")

    # Component check (more reliable than present × wage)
    if pd.notna(wds):
        expected = float(wds) + float(ots or 0)
        if float(gross) > expected + 1000:
            parts.append(f"Gross Rs.{gross:,.0f} > working+OT Rs.{expected:,.0f} — check overpay")
        elif abs(float(gross) - expected) <= 500:
            parts.append(f"Gross matches working+OT salary (Rs.{gross:,.0f})")

    if row.get("status") == "Match" and not parts:
        return "OK — attendance match and salary consistent"
    if not parts:
        return "Review recommended"
    return "; ".join(parts)


def build_director_monthly_report(
    comparison: pd.DataFrame,
    salary: pd.DataFrame,
    manual_daily: pd.DataFrame,
    tw_daily: pd.DataFrame,
    manual_dir: Path | None = None,
) -> pd.DataFrame:
    rep = comparison.copy()
    if not salary.empty:
        rep = enrich_salary_matches(rep, salary, manual_dir)

    rep["expected_gross_from_manual"] = (
        pd.to_numeric(rep["working_days_salary"], errors="coerce").fillna(0)
        + pd.to_numeric(rep["ot_days_salary"], errors="coerce").fillna(0)
    )
    rep.loc[rep["expected_gross_from_manual"] == 0, "expected_gross_from_manual"] = pd.NA
    rep["expected_gross_from_tw"] = (
        pd.to_numeric(rep["bio_present_days"], errors="coerce").fillna(0)
        * pd.to_numeric(rep["wage_per_day"], errors="coerce").fillna(0)
        + pd.to_numeric(rep["ot_days_salary"], errors="coerce").fillna(0)
    ).astype(float).round(0)
    rep.loc[rep["expected_gross_from_tw"] == 0, "expected_gross_from_tw"] = pd.NA
    gross = pd.to_numeric(rep["gross_earnings"], errors="coerce")
    exp_man = pd.to_numeric(rep["expected_gross_from_manual"], errors="coerce")
    exp_tw = pd.to_numeric(rep["expected_gross_from_tw"], errors="coerce")
    rep["salary_vs_manual_diff"] = (gross - exp_man).astype(float).round(0)
    rep["salary_vs_tw_diff"] = (gross - exp_tw).astype(float).round(0)
    rep["payable_days_vs_manual"] = rep["salary_payable_days"] - rep["manual_total_days"]
    rep["payable_days_vs_tw"] = rep["salary_payable_days"] - rep["bio_present_days"]

    proofs = []
    for eid in rep["emp_id"]:
        proofs.append(build_day_mismatch_proof(manual_daily, tw_daily, eid))
    rep["day_mismatch_proof"] = proofs

    ot_proof = []
    for _, row in rep.iterrows():
        ot_d = row.get("manual_ot_days")
        sal_ot = row.get("salary_ot_days")
        ot_sal_amt = row.get("ot_days_salary")
        parts = []
        if pd.notna(ot_d) and float(ot_d) > 0:
            parts.append(f"Manual OT days: {ot_d:g}")
        if pd.notna(sal_ot) and float(sal_ot) > 0:
            parts.append(f"Salary OT days: {sal_ot:g}")
        if pd.notna(ot_sal_amt) and float(ot_sal_amt) > 0:
            parts.append(f"OT salary paid: Rs.{ot_sal_amt:,.0f}")
        ot_proof.append("; ".join(parts) if parts else "No OT recorded")
    rep["ot_proof"] = ot_proof

    leave_proof = []
    for _, row in rep.iterrows():
        ml = row.get("manual_leave_days")
        sl = row.get("salary_leave_days")
        parts = []
        if pd.notna(ml) and float(ml) > 0:
            parts.append(f"Manual leave days: {ml:g}")
        if pd.notna(sl) and float(sl) > 0:
            parts.append(f"Salary leave/LWW: {sl:g}")
        leave_proof.append("; ".join(parts) if parts else "No leave recorded")
    rep["leave_proof"] = leave_proof

    rep["director_verdict"] = rep.apply(_salary_verdict, axis=1)
    return rep


def build_director_daily_report(
    day: int,
    site: str | None,
    manual_daily: pd.DataFrame,
    tw_daily: pd.DataFrame,
    salary: pd.DataFrame | None = None,
) -> pd.DataFrame:
    m = manual_daily[manual_daily["day"] == day].copy()
    t = tw_daily[tw_daily["day"] == day].copy()
    if site and site != "All Sites":
        m = m[m["site"] == site]
        t = t[t["site"] == site]

    merged = m.merge(
        t,
        on=["site", "emp_id"],
        how="outer",
        suffixes=("", "_tw"),
    )
    merged["name"] = merged["name"].combine_first(merged.get("name_tw"))
    merged["day"] = day

    def day_status(row):
        mp, tp = row.get("manual_present"), row.get("tw_present")
        if pd.isna(tp) and pd.notna(mp) and mp > 0:
            return "Manual Present — Not in TW"
        if pd.isna(mp) and pd.notna(tp) and tp > 0:
            return "TW Present — Not in Manual"
        if pd.isna(mp) and pd.isna(tp):
            return "No data"
        if abs(float(mp or 0) - float(tp or 0)) < 0.01:
            return "Match"
        if float(mp or 0) > float(tp or 0):
            return "Manual marked present — TW did not capture"
        return "TW present — Manual absent/leave"

    merged["daily_status"] = merged.apply(day_status, axis=1)
    merged["proof"] = merged.apply(
        lambda r: f"Manual={r.get('manual_mark') or '—'} | TW={r.get('tw_status') or '—'} | IN={r.get('tw_in') or '—'} OUT={r.get('tw_out') or '—'}",
        axis=1,
    )

    if salary is not None and not salary.empty:
        merged = merged.merge(salary[["emp_id", "wage_per_day", "net_payable"]], on="emp_id", how="left")
        merged["daily_wage_value"] = merged["wage_per_day"].fillna(0) * merged["manual_present"].fillna(0)

    return merged.sort_values(["site", "daily_status", "emp_id"]).reset_index(drop=True)


PUNCH_LOG_COLUMNS = [
    "day", "date", "manual_mark", "manual_present", "tw_status",
    "sign_in", "sign_out", "lunch_out", "lunch_in", "hours_worked", "ot", "tw_manual_override",
]
PUNCH_LOG_HEADERS = [
    "Day", "Date", "Manual Mark", "Manual Present", "TW Status",
    "Sign In", "Sign Out", "Lunch Out", "Lunch In", "Hours Worked", "OT", "Manual Override",
]


def build_employee_sign_log(
    emp_id: str,
    tw_daily: pd.DataFrame,
    manual_daily: pd.DataFrame | None = None,
    month_label: str = "May 2026",
) -> pd.DataFrame:
    """Day-wise sign in/out and manual mark for one employee (all available TW days)."""
    eid = normalize_emp_id(emp_id)
    if not eid:
        return pd.DataFrame(columns=PUNCH_LOG_HEADERS)

    tw = tw_daily[tw_daily["emp_id"] == eid].copy()
    if tw.empty:
        return pd.DataFrame(columns=PUNCH_LOG_HEADERS)

    days = sorted(tw["day"].dropna().unique().astype(int).tolist())
    if manual_daily is not None:
        man = manual_daily[manual_daily["emp_id"] == eid].copy()
    else:
        man = pd.DataFrame()

    rows = []
    for day in days:
        t = tw[tw["day"] == day]
        trow = t.iloc[0] if len(t) else None
        mrow = man[man["day"] == day].iloc[0] if len(man) and len(man[man["day"] == day]) else None
        rows.append({
            "day": day,
            "date": f"{day:02d}-{month_label.split()[0][:3]}-2026" if "May" in month_label else f"Day {day}",
            "manual_mark": mrow.get("manual_mark") if mrow is not None else "",
            "manual_present": mrow.get("manual_present") if mrow is not None else None,
            "tw_status": trow.get("tw_status") if trow is not None else "",
            "sign_in": trow.get("tw_in") if trow is not None else "",
            "sign_out": trow.get("tw_out") if trow is not None else "",
            "lunch_out": trow.get("tw_lunch_out") if trow is not None else "",
            "lunch_in": trow.get("tw_lunch_in") if trow is not None else "",
            "hours_worked": trow.get("tw_hours_worked") if trow is not None else "",
            "ot": trow.get("tw_ot_hours") if trow is not None else "",
            "tw_manual_override": "Y" if trow is not None and trow.get("tw_manual_override") else "",
        })

    out = pd.DataFrame(rows)
    rename = dict(zip(PUNCH_LOG_COLUMNS, PUNCH_LOG_HEADERS))
    return out.rename(columns=rename)


def executive_summary(report: pd.DataFrame, summary: pd.DataFrame, report_date: str) -> pd.DataFrame:
    diffs = report[~report["status"].isin(["Match", "Manual Only", "Biometric Only"])]
    overpay = report[report["director_verdict"].astype(str).str.contains("overpay|Gross Rs", case=False, na=False)]
    not_in_tw = report[report["status"] == "Manual Only"]
    salary_mismatch = report[report["salary_vs_manual_diff"].abs() > 500] if "salary_vs_manual_diff" in report.columns else pd.DataFrame()

    rows = [
        {"Metric": "Report Date", "Value": report_date},
        {"Metric": "Total Employees", "Value": len(report)},
        {"Metric": "Attendance Matched", "Value": int((report["status"] == "Match").sum())},
        {"Metric": "Attendance Differences", "Value": len(diffs)},
        {"Metric": "Not Registered in Time Watch", "Value": len(not_in_tw)},
        {"Metric": "Possible Overpay (vs TW)", "Value": len(overpay)},
        {"Metric": "Salary vs Manual Variance > Rs.500", "Value": len(salary_mismatch)},
    ]
    for _, srow in summary[summary["Site"] != "ALL"].iterrows():
        rows.append({"Metric": f"{srow['Site']} — Differences", "Value": int(srow.get("Differences", 0))})
    return pd.DataFrame(rows)


DIRECTOR_EXPORT_COLUMNS = [
    "site", "emp_id", "name", "status", "difference_reason",
    "manual_present_days", "manual_ot_days", "manual_leave_days", "manual_total_days",
    "bio_present_days", "bio_absent_days", "bio_mis_days", "present_days_diff",
    "ot_proof", "leave_proof", "day_mismatch_proof",
    "wage_per_day", "salary_payable_days", "salary_ot_days", "working_days_salary", "ot_days_salary",
    "gross_earnings", "net_payable", "expected_gross_from_manual", "expected_gross_from_tw",
    "salary_vs_manual_diff", "salary_vs_tw_diff", "director_verdict",
]

DIRECTOR_HEADERS = [
    "Site", "Employee ID", "Name", "Attendance Status", "Why Different?",
    "Manual Present", "Manual OT", "Manual Leave", "Manual Total Payable",
    "TW Present", "TW Absent", "TW MIS", "Present Diff",
    "OT Proof", "Leave Proof", "Day Mismatch Proof (sample days)",
    "Wage/Day", "Salary Payable Days", "Salary OT Days", "Working Days Salary", "OT Salary",
    "Gross Paid", "Net Paid", "Expected (Manual days × wage)", "Expected (TW days × wage)",
    "Salary − Expected (Manual)", "Salary − Expected (TW)", "Director Verdict",
]


def export_director_excel(
    monthly_report: pd.DataFrame,
    daily_report: pd.DataFrame | None,
    exec_summary: pd.DataFrame,
    output: Path | io.BytesIO,
    day: int | None = None,
) -> None:
    wb = Workbook()
    wb.remove(wb.active)

    def write_df(title: str, df: pd.DataFrame, cols: list[str], headers: list[str], banner: list[str]):
        ws = wb.create_sheet(title)
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=14)
        for i, line in enumerate(banner, start=2):
            ws.cell(row=i, column=1, value=line)
        hr = len(banner) + 3
        use_cols = [c for c in cols if c in df.columns]
        use_headers = headers[: len(use_cols)]
        for c, h in enumerate(use_headers, start=1):
            cell = ws.cell(row=hr, column=c, value=h)
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9E1F2")
        sub = df[use_cols]
        for ri, row in enumerate(sub.itertuples(index=False), start=hr + 1):
            for ci, val in enumerate(row, start=1):
                ws.cell(row=ri, column=ci, value=None if pd.isna(val) else val)

    write_df(
        "Executive Summary",
        exec_summary,
        ["Metric", "Value"],
        ["Metric", "Value"],
        ["Daily director report — attendance vs Time Watch vs salary"],
    )

    issues = monthly_report[
        ~monthly_report["status"].isin(["Match"])
        | monthly_report["director_verdict"].astype(str).str.contains(
            "overpay|NOT in Time Watch|paid on manual|TW only|Review|mismatch", case=False, na=False
        )
    ]
    write_df(
        "Director Action Items",
        issues,
        DIRECTOR_EXPORT_COLUMNS,
        DIRECTOR_HEADERS,
        [
            "Employees needing director attention: attendance mismatch, salary variance, or not in Time Watch.",
            f"Total action items: {len(issues)}",
        ],
    )

    write_df(
        "Full Monthly Report",
        monthly_report,
        DIRECTOR_EXPORT_COLUMNS,
        DIRECTOR_HEADERS,
        ["Complete monthly comparison with OT/leave proof and salary validation."],
    )

    if daily_report is not None and not daily_report.empty:
        dcols = ["site", "emp_id", "name", "day", "daily_status", "manual_mark", "tw_status", "proof", "wage_per_day", "daily_wage_value"]
        dheaders = ["Site", "Emp ID", "Name", "Day", "Status", "Manual Mark", "TW Status", "Proof (punch details)", "Wage/Day", "Day Wage Value"]
        write_df(
            f"Daily Report Day {day}",
            daily_report,
            dcols,
            dheaders,
            [f"Day {day} comparison — manual register vs Time Watch punches."],
        )

    wb.save(output)


def load_all_for_director(base_dir: Path) -> dict:
    tw_dir = base_dir / TW_DIR_NAME
    manual = load_manual_from_folder(base_dir)
    bio = load_timewatch_from_folder(tw_dir)
    comparison = build_comparison(manual, bio)
    summary = site_summary(comparison)
    salary = load_salary_unified(base_dir)
    manual_daily = load_manual_daily_long(base_dir)
    tw_daily = load_timewatch_daily_long(tw_dir)
    monthly = build_director_monthly_report(comparison, salary, manual_daily, tw_daily, base_dir)
    return {
        "comparison": comparison,
        "summary": summary,
        "salary": salary,
        "manual_daily": manual_daily,
        "tw_daily": tw_daily,
        "monthly_report": monthly,
    }
