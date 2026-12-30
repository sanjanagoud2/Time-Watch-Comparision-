"""
Registration gap analysis — Not in TW + wage, TW Only reasons, name/ID diagnostics.
"""

from __future__ import annotations

import re

import pandas as pd

from attendance_engine import normalize_emp_id, normalize_name, read_excel, resolve_manual_file

SALARY_COLS = [
    "wage_per_day", "salary_payable_days", "salary_ot_days", "working_days_salary",
    "ot_days_salary", "gross_earnings", "net_payable", "salary_working_days",
]

NOT_IN_TW_EXPORT = [
    "site", "emp_id", "name", "manual_present_days", "manual_ot_days", "manual_total_days",
    "wage_per_day", "salary_payable_days", "gross_earnings", "net_payable",
    "salary_match_method", "gap_reason",
]

TW_ONLY_EXPORT = [
    "site", "emp_id", "name", "bio_present_days", "bio_absent_days", "tw_days_covered",
    "name_match_on_manual", "manual_match_id", "gap_reason",
]


def _naini_bform_map(manual_dir) -> dict:
    """Map B FORM → emp_id from Naini attendance sheets."""
    from pathlib import Path
    path = resolve_manual_file(Path(manual_dir), "Naini")
    if path is None or not path.exists():
        return {}
    daily = read_excel(path, sheet_name="31-MAY-2026", header=1)
    daily["emp_id"] = daily["EMP ID/PAY CODE"].apply(normalize_emp_id)
    return dict(zip(daily.drop_duplicates("B FORM")["B FORM"], daily.drop_duplicates("B FORM")["emp_id"]))


def _pakur_aform_map(manual_dir) -> dict:
    from pathlib import Path
    path = resolve_manual_file(Path(manual_dir), "Pakur")
    if path is None or not path.exists():
        return {}
    total = read_excel(path, sheet_name="TOTAL ATTENDANCE MAY-2026", header=12)
    total["emp_id"] = total["EMP CODE"].apply(normalize_emp_id)
    return dict(zip(total.drop_duplicates("A FORM")["A FORM"], total.drop_duplicates("A FORM")["emp_id"]))


def enrich_salary_matches(
    employees: pd.DataFrame,
    salary: pd.DataFrame,
    manual_dir=None,
) -> pd.DataFrame:
    """
    Attach salary columns by emp_id, then site+name, then Naini B-FORM / Pakur A-FORM via attendance forms.
    """
    if salary.empty or employees.empty:
        out = employees.copy()
        out["salary_match_method"] = "no salary file"
        return out

    sal = salary.copy()
    sal["name_key"] = sal["name"].map(normalize_name)
    out = employees.copy()
    out["name_key"] = out["name"].map(normalize_name)

    sal_cols = [c for c in SALARY_COLS if c in sal.columns]
    base = out.merge(sal[["site", "emp_id"] + sal_cols], on=["site", "emp_id"], how="left")
    base["salary_match_method"] = base["gross_earnings"].notna().map({True: "emp_id", False: ""})

    # Name fallback (same site, unique name)
    missing = base[base["salary_match_method"] == ""]
    if len(missing) and "name_key" in sal.columns:
        sal_u = sal[sal["name_key"] != ""].drop_duplicates(subset=["site", "name_key"], keep="first")
        nm = missing[["site", "emp_id", "name_key"]].merge(
            sal_u[["site", "name_key"] + sal_cols],
            on=["site", "name_key"],
            how="left",
        )
        for idx, row in nm.iterrows():
            if pd.notna(row.get("gross_earnings")):
                emp_id = row["emp_id"]
                mask = base["emp_id"] == emp_id
                for c in sal_cols:
                    base.loc[mask, c] = row[c]
                base.loc[mask, "salary_match_method"] = "name"

    # Naini: salary rows may only have A FORM — map via B form sheet
    if manual_dir is not None:
        bmap = _naini_bform_map(manual_dir)
        naini_sal = sal[(sal["site"] == "Naini") & (sal["gross_earnings"].notna())]
        for _, srow in naini_sal.iterrows():
            if pd.notna(srow.get("emp_id")):
                continue
            # try name match for unmapped salary rows already handled above

    still = base[base["salary_match_method"] == ""]
    if len(still) and manual_dir is not None:
        # Match manual-only Naini employees to salary by name from paysheet
        sal_n = sal[sal["site"] == "Naini"]
        for idx, row in still[still["site"] == "Naini"].iterrows():
            nk = row["name_key"]
            hit = sal_n[sal_n["name_key"] == nk]
            if len(hit) == 1:
                for c in sal_cols:
                    base.loc[idx, c] = hit.iloc[0][c]
                base.loc[idx, "salary_match_method"] = "name (Naini paysheet)"

    base.loc[base["salary_match_method"] == "", "salary_match_method"] = "no salary record"
    return base.drop(columns=["name_key"], errors="ignore")


def build_not_in_tw_with_wage(
    comparison: pd.DataFrame,
    salary: pd.DataFrame,
    manual_dir=None,
) -> pd.DataFrame:
    mo = comparison[comparison["status"] == "Manual Only"].copy()
    enriched = enrich_salary_matches(mo, salary, manual_dir)

    reasons = []
    for _, row in enriched.iterrows():
        parts = ["On manual attendance register but not registered in Time Watch."]
        if row.get("salary_match_method", "") == "no salary record":
            parts.append("No matching row on site salary sheet (check ID/name or if employee is unpaid).")
        elif str(row.get("salary_match_method", "")).startswith("name"):
            parts.append(f"Salary linked by {row['salary_match_method']} (ID differed between sheets).")
        mp = row.get("manual_present_days")
        if pd.notna(mp) and float(mp) > 0:
            parts.append(f"Manual present days: {mp:g}.")
        reasons.append(" ".join(parts))
    enriched["gap_reason"] = reasons
    cols = [c for c in NOT_IN_TW_EXPORT if c in enriched.columns]
    return enriched[cols].sort_values(["site", "name"])


def build_tw_only_analysis(
    comparison: pd.DataFrame,
    manual: pd.DataFrame,
    bio: pd.DataFrame,
) -> pd.DataFrame:
    tw = comparison[comparison["status"] == "Biometric Only"].copy()
    manual = manual.copy()
    manual["name_key"] = manual["name"].map(normalize_name)
    tw["name_key"] = tw["name"].map(normalize_name)

    name_hits = []
    manual_ids = []
    for _, row in tw.iterrows():
        site, nk = row["site"], row["name_key"]
        mhit = manual[(manual["site"] == site) & (manual["name_key"] == nk) & (manual["name_key"] != "")]
        if len(mhit) == 1:
            name_hits.append("Yes — same name on manual under different/missing ID")
            manual_ids.append(mhit.iloc[0]["emp_id"])
        elif len(mhit) > 1:
            name_hits.append("Multiple manual name matches")
            manual_ids.append(", ".join(mhit["emp_id"].astype(str).head(3)))
        else:
            name_hits.append("No")
            manual_ids.append("")
    tw["name_match_on_manual"] = name_hits
    tw["manual_match_id"] = manual_ids

    reasons = []
    for _, row in tw.iterrows():
        bp = float(row.get("bio_present_days") or 0)
        site = row.get("site", "")
        if row["name_match_on_manual"].startswith("Yes"):
            reasons.append(
                f"Likely ID/spelling mismatch — same person may exist on manual as {row['manual_match_id'] or '?'}"
            )
        elif bp <= 0:
            reasons.append(
                "Registered in Time Watch but 0 present days — not on manual roster (inactive/new registration)."
            )
        elif site == "Talaipally" and str(row.get("emp_id", "")).startswith("VPRTP"):
            num = re.search(r"(\d+)$", str(row["emp_id"]))
            if num and int(num.group(1)) >= 2300:
                reasons.append(
                    "TW employee ID 2300+ — may be new hire after manual sheet cutoff or missing from manual register."
                )
            else:
                reasons.append("In Time Watch with punches but absent from manual attendance sheet.")
        else:
            reasons.append("In Time Watch with activity but not listed on manual attendance sheet for the month.")
    tw["gap_reason"] = reasons

    cols = [c for c in TW_ONLY_EXPORT if c in tw.columns]
    return tw[cols].sort_values(["site", "bio_present_days"], ascending=[True, False])


def gap_summary_by_site(comparison: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for site in ["Magadh", "Naini", "Pakur", "Talaipally"]:
        sub = comparison[comparison["site"] == site]
        rows.append({
            "Site": site,
            "Not in TW": int((sub["status"] == "Manual Only").sum()),
            "TW Only": int((sub["status"] == "Biometric Only").sum()),
            "Matched": int((sub["status"] == "Match").sum()),
            "Differences": int(sub["status"].isin(["Manual Higher", "Biometric Higher"]).sum()),
        })
    return pd.DataFrame(rows)
