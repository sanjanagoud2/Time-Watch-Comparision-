"""
Data-aware assistant — answers questions from loaded attendance / director report data.
"""

from __future__ import annotations

import re
from typing import Any

import pandas as pd

SITES = ["Magadh", "Naini", "Pakur", "Talaipally"]

STATUS_HELP = {
    "match": "Manual present days equal Time Watch present days for the full month.",
    "manual higher": "Manual register shows more present days than Time Watch. Common causes: OT days, missing TW punches, or TW files missing end-of-month days.",
    "biometric higher": "Time Watch shows more present days than the manual register. Check if manual marks were missed.",
    "tw higher": "Same as Biometric Higher — Time Watch count exceeds manual.",
    "manual only": "Employee is on the manual register but has no Time Watch record (not registered in biometric).",
    "not in time watch": "Same as Manual Only.",
    "biometric only": "Employee appears in Time Watch but is not on the manual attendance sheet.",
    "tw only": "Same as Biometric Only.",
    "ot explained": "Present-day difference disappears when manual OT days are removed from the comparison (core_days_diff ≈ 0).",
    "manual marked present": "On that day, manual shows present but Time Watch did not capture a punch (absent or missing).",
    "tw present": "On that day, Time Watch shows present but manual register shows absent or leave.",
}

HELP_TEXT = """I can answer questions about **your loaded May 2026 data**. Try asking:

- *How many employees matched?* / *Give me an overview*
- *How many differences in Magadh?* / *Naini summary*
- *Why is VPRMG0017 different?* / *Tell me about [employee name]*
- *Day 30 mismatches* / *How many TW missed on day 29?*
- *Who is not in Time Watch?* / *Salary issues* / *OT explained cases*
- *What does Manual Higher mean?* / *Explain the statuses*

Tip: include an employee ID (e.g. VPRMG0017), site name, or day number for specific answers."""


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", s.strip().lower())


def _find_site(q: str) -> str | None:
    for site in SITES:
        if site.lower() in q:
            return site
    return None


def _find_day(q: str) -> int | None:
    m = re.search(r"\bday\s*(\d{1,2})\b", q)
    if m:
        d = int(m.group(1))
        return d if 1 <= d <= 31 else None
    m = re.search(r"\b(\d{1,2})\s*(?:st|nd|rd|th)?\s*(?:of\s*)?(?:may)?\b", q)
    if m:
        d = int(m.group(1))
        return d if 1 <= d <= 31 else None
    return None


def _find_emp_id(q: str) -> str | None:
    m = re.search(r"\b(vpr[a-z]{2}\d+)\b", q, re.I)
    return m.group(1).upper() if m else None


def _find_name_query(q: str, comparison: pd.DataFrame | None) -> str | None:
    if comparison is None or "name" not in comparison.columns:
        return None
    qn = _norm(q)
    for _, row in comparison.iterrows():
        name = str(row.get("name", "")).strip()
        if len(name) >= 4 and _norm(name) in qn:
            return name
    # partial: user typed part of a name after "about" / "for"
    for pat in (r"(?:about|for|employee)\s+([a-z][a-z\s]{3,40})", r"^([a-z][a-z\s]{3,40})$"):
        m = re.search(pat, qn)
        if m:
            fragment = m.group(1).strip()
            hits = comparison[comparison["name"].astype(str).str.lower().str.contains(fragment, na=False)]
            if len(hits) == 1:
                return str(hits.iloc[0]["name"])
    return None


def _fmt_emp(row: pd.Series) -> str:
    lines = [
        f"**{row.get('name', '—')}** ({row.get('emp_id', '—')}) — {row.get('site', '—')}",
        f"- Status: **{row.get('status', '—')}**",
        f"- Reason: {row.get('difference_reason', '—')}",
        f"- Manual present: {row.get('manual_present_days', '—')} | TW present: {row.get('bio_present_days', '—')} | Diff: {row.get('present_days_diff', '—')}",
    ]
    if pd.notna(row.get("manual_ot_days")):
        lines.append(f"- Manual OT days: {row.get('manual_ot_days')} | Core diff (excl. OT): {row.get('core_days_diff', '—')}")
    if pd.notna(row.get("gross_earnings")):
        lines.append(
            f"- Wage/day: Rs.{row.get('wage_per_day', '—')} | Gross paid: Rs.{row.get('gross_earnings', '—')} | Verdict: {row.get('director_verdict', '—')}"
        )
    if str(row.get("day_mismatch_proof", "")).strip() not in ("", "nan", "None"):
        lines.append(f"- Day proof sample: {row.get('day_mismatch_proof')}")
    if str(row.get("ot_proof", "")).strip() not in ("", "nan", "No OT recorded"):
        lines.append(f"- OT proof: {row.get('ot_proof')}")
    return "\n".join(lines)


def _overview(comparison: pd.DataFrame, summary: pd.DataFrame | None, report: pd.DataFrame | None) -> str:
    df = report if report is not None and len(report) else comparison
    matched = int((df["status"] == "Match").sum())
    diffs = df[~df["status"].isin(["Match", "Manual Only", "Biometric Only"])]
    ot_expl = int((diffs["core_days_diff"].abs() < 0.01).sum()) if len(diffs) and "core_days_diff" in diffs.columns else 0
    lines = [
        f"**Overall (May 2026)** — {len(df):,} employees compared",
        f"- **Matched:** {matched:,}",
        f"- **Differences** (both sources, days differ): {len(diffs):,} ({ot_expl:,} fully explained by OT)",
        f"- **Not in Time Watch:** {int((df['status'] == 'Manual Only').sum()):,}",
        f"- **TW only** (not on manual): {int((df['status'] == 'Biometric Only').sum()):,}",
    ]
    if summary is not None and "Site" in summary.columns:
        lines.append("\n**By site:**")
        for _, r in summary[summary["Site"] != "ALL"].iterrows():
            lines.append(
                f"- {r['Site']}: {int(r.get('Total Employees', 0)):,} total, "
                f"{int(r.get('Matched', 0)):,} matched, {int(r.get('Differences', 0)):,} differences"
            )
    return "\n".join(lines)


def _daily_answer(day: int, tw_daily: pd.DataFrame | None, manual_daily: pd.DataFrame | None, site: str | None) -> str:
    if tw_daily is None or manual_daily is None:
        return "Daily punch data is not loaded. Rebuild the Director Report first."
    td = tw_daily[tw_daily["day"] == day]
    md = manual_daily[manual_daily["day"] == day]
    if site:
        td = td[td["site"] == site]
        md = md[md["site"] == site]
    tw_p = int(td["tw_present"].sum()) if len(td) else 0
    man_p = int(md["manual_present"].sum()) if len(md) else 0
    lines = [f"**Day {day}**" + (f" — {site}" if site else " — all sites")]
    lines.append(f"- Manual present marks: {man_p:,} | TW present: {tw_p:,}")
    if len(td) == 0 and len(md) == 0:
        lines.append("- No data found for this day (check Time Watch file exists).")
    return "\n".join(lines)


def _daily_mismatch_answer(
    day: int,
    daily: pd.DataFrame | None,
    build_daily_fn,
    site: str | None,
) -> str:
    if build_daily_fn is None:
        return "Rebuild the Director Report, then select this day in the Daily report view."
    site_filter = site or "All Sites"
    daily_df = build_daily_fn(day, site_filter)
    if daily_df is None or not len(daily_df):
        return f"No daily comparison for day {day}."
    mm = daily_df[~daily_df["daily_status"].isin(["Match", "No data"])]
    tw_missed = int((daily_df["daily_status"] == "Manual marked present — TW did not capture").sum())
    man_missed = int((daily_df["daily_status"] == "TW present — Manual absent/leave").sum())
    lines = [
        f"**Day {day} mismatches**" + (f" ({site})" if site else ""),
        f"- Total records: {len(daily_df):,} | Mismatches: {len(mm):,}",
        f"- Manual present, TW missed: {tw_missed:,}",
        f"- TW present, manual absent/leave: {man_missed:,}",
    ]
    if len(mm):
        lines.append("\n**Sample cases:**")
        for _, r in mm.head(5).iterrows():
            lines.append(f"- {r.get('name')} ({r.get('emp_id')}): {r.get('daily_status')} — {r.get('proof', '')}")
    return "\n".join(lines)


def answer_question(question: str, ctx: dict[str, Any]) -> str:
    q = _norm(question)
    if not q:
        return "Please type a question about the attendance data."

    comparison: pd.DataFrame | None = ctx.get("comparison")
    report: pd.DataFrame | None = ctx.get("director_report")
    summary: pd.DataFrame | None = ctx.get("summary")
    tw_daily: pd.DataFrame | None = ctx.get("tw_daily")
    manual_daily: pd.DataFrame | None = ctx.get("manual_daily")
    build_daily_fn = ctx.get("build_daily_fn")
    current_daily: pd.DataFrame | None = ctx.get("current_daily")
    current_day: int | None = ctx.get("current_day")

    if comparison is None and report is None:
        return "No data loaded yet. Use **Load / Refresh from folder** in the sidebar, then rebuild the Director Report."

    if any(x in q for x in ("help", "what can you", "how do i", "what do you")):
        return HELP_TEXT

    # Status explanations
    for key, text in STATUS_HELP.items():
        if key in q and any(w in q for w in ("mean", "explain", "what is", "what does", "why")):
            return f"**{key.title()}:** {text}"

    site = _find_site(q)
    day = _find_day(q) or current_day
    emp_id = _find_emp_id(q)

    # Employee lookup
    df = report if report is not None and len(report) else comparison
    if emp_id:
        hit = df[df["emp_id"].astype(str).str.upper() == emp_id]
        if len(hit):
            return _fmt_emp(hit.iloc[0])
        return f"No employee found with ID **{emp_id}**."

    name = _find_name_query(q, df)
    if name and any(w in q for w in ("who", "about", "tell", "show", "find", "employee", "detail", "why")):
        hits = df[df["name"].astype(str).str.lower() == name.lower()]
        if not len(hits):
            hits = df[df["name"].astype(str).str.contains(name, case=False, na=False)]
        if len(hits) == 1:
            return _fmt_emp(hits.iloc[0])
        if len(hits) > 1:
            names = ", ".join(f"{r['name']} ({r['emp_id']})" for _, r in hits.head(5).iterrows())
            return f"Multiple matches for **{name}**: {names}. Please use the employee ID."

    # Daily mismatch questions
    if day and any(w in q for w in ("mismatch", "daily", "day", "punch", "capture", "missed")):
        if current_daily is not None and current_day == day:
            mm = current_daily[~current_daily["daily_status"].isin(["Match", "No data"])]
            if site:
                mm = mm[mm["site"] == site]
            return _daily_mismatch_answer(day, current_daily, None, site) if len(mm) == len(current_daily) else _daily_mismatch_answer(
                day, current_daily, build_daily_fn, site
            )
        return _daily_mismatch_answer(day, None, build_daily_fn, site)

    if day and not any(w in q for w in ("salary", "gross", "wage")):
        return _daily_answer(day, tw_daily, manual_daily, site)

    # Not in TW
    if any(p in q for p in ("not in time watch", "not in tw", "manual only", "unregistered", "not registered")):
        sub = df[df["status"] == "Manual Only"]
        if site:
            sub = sub[sub["site"] == site]
        lines = [f"**Not in Time Watch:** {len(sub):,} employees" + (f" at {site}" if site else "")]
        if len(sub):
            for _, r in sub.head(8).iterrows():
                lines.append(f"- {r.get('name')} ({r.get('emp_id')}) — manual present {r.get('manual_present_days', '—')} days")
            if len(sub) > 8:
                lines.append(f"- …and {len(sub) - 8:,} more (see **Not in Time Watch** tab)")
        return "\n".join(lines)

    # TW only analysis
    if any(p in q for p in ("tw only", "biometric only", "only in time watch", "only in tw", "why tw")):
        sub = df[df["status"] == "Biometric Only"]
        if site:
            sub = sub[sub["site"] == site]
        zero_p = int((sub["bio_present_days"].fillna(0) <= 0).sum()) if "bio_present_days" in sub.columns else 0
        lines = [
            f"**TW Only:** {len(sub):,}" + (f" ({site})" if site else ""),
            f"- With **0 present days** (registered in TW, not on manual): **{zero_p:,}**",
            f"- With punches but missing from manual sheet: **{len(sub) - zero_p:,}**",
            "**Main reasons:** not added to manual roster; new TW IDs (Talaipally 2300+); Magadh inactive TW registrations.",
        ]
        if ctx.get("manual_df") is not None and ctx.get("bio_df") is not None:
            from registration_analysis import build_tw_only_analysis
            twa = build_tw_only_analysis(df, ctx["manual_df"], ctx["bio_df"])
            if site:
                twa = twa[twa["site"] == site]
            nm = int(twa["name_match_on_manual"].astype(str).str.startswith("Yes").sum())
            lines.append(f"- Possible **name/ID mismatch** (same name on manual): **{nm}**")
            for _, r in twa.head(4).iterrows():
                lines.append(f"  • {r.get('name')} ({r.get('emp_id')}): {r.get('gap_reason', '')[:100]}")
        return "\n".join(lines)

    # OT explained
    if "ot" in q and any(w in q for w in ("explain", "explained", "how many", "count")):
        diffs = df[~df["status"].isin(["Match", "Manual Only", "Biometric Only"])]
        if site:
            diffs = diffs[diffs["site"] == site]
        ot_expl = diffs[diffs["core_days_diff"].abs() < 0.01] if "core_days_diff" in diffs.columns else pd.DataFrame()
        lines = [f"**OT-explained differences:** {len(ot_expl):,}" + (f" ({site})" if site else "")]
        lines.append("These employees have a present-day gap that disappears when manual OT days are excluded.")
        for _, r in ot_expl.head(5).iterrows():
            lines.append(f"- {r.get('name')} ({r.get('emp_id')}): manual {r.get('manual_present_days')} vs TW {r.get('bio_present_days')}, OT {r.get('manual_ot_days')}")
        return "\n".join(lines)

    # Salary
    if any(w in q for w in ("salary", "gross", "wage", "overpay", "paid", "payable")):
        if report is None:
            return "Salary validation is in the Director Report. Click **Rebuild Director Report** first."
        sub = report.copy()
        if site:
            sub = sub[sub["site"] == site]
        if "overpay" in q or "variance" in q:
            sub = sub[sub["director_verdict"].astype(str).str.contains("overpay|Review|mismatch", case=False, na=False)]
        elif "salary_vs_manual_diff" in sub.columns:
            sub = sub[sub["salary_vs_manual_diff"].abs() > 500]
        lines = [f"**Salary / payment cases:** {len(sub):,}" + (f" ({site})" if site else "")]
        for _, r in sub.head(6).iterrows():
            lines.append(
                f"- {r.get('name')} ({r.get('emp_id')}): gross Rs.{r.get('gross_earnings', '—')} | {r.get('director_verdict', '')}"
            )
        return "\n".join(lines)

    # Site-specific counts
    if site and any(w in q for w in ("how many", "count", "summary", "total", "difference", "status")):
        sub = df[df["site"] == site]
        matched = int((sub["status"] == "Match").sum())
        diffs = len(sub[~sub["status"].isin(["Match", "Manual Only", "Biometric Only"])])
        return (
            f"**{site}:** {len(sub):,} employees | {matched:,} matched | {diffs:,} differences | "
            f"{int((sub['status'] == 'Manual Only').sum()):,} not in TW | "
            f"{int((sub['status'] == 'Biometric Only').sum()):,} TW only"
        )

    # Differences / mismatches monthly
    if any(w in q for w in ("difference", "mismatch", "issue", "problem", "wrong", "gap")):
        sub = df[~df["status"].isin(["Match"])]
        if site:
            sub = sub[sub["site"] == site]
        lines = [f"**Non-matched employees:** {len(sub):,}" + (f" ({site})" if site else "")]
        for _, r in sub.head(6).iterrows():
            lines.append(f"- {r.get('name')} ({r.get('emp_id')}): {r.get('status')} — {r.get('difference_reason', '')[:120]}")
        if len(sub) > 6:
            lines.append(f"- …and {len(sub) - 6:,} more")
        return "\n".join(lines)

    # Overview
    if any(w in q for w in ("overview", "summary", "overall", "how many", "total", "matched", "statistics", "stats")):
        return _overview(comparison, summary, report)

    # Why differences (general)
    if "why" in q and any(w in q for w in ("difference", "different", "gap", "mismatch")):
        return (
            "**Common reasons for differences:**\n"
            "1. **OT days** recorded in manual but not in TW present count.\n"
            "2. **Missing TW files/days** (e.g. end of month).\n"
            "3. **Not registered in Time Watch** (manual only).\n"
            "4. **Missing punches (MIS)** on days manual shows present.\n"
            "5. **TW present but manual absent/leave** on specific days.\n\n"
            + _overview(comparison, summary, report)
        )

    return (
        "I'm not sure how to answer that. " + HELP_TEXT.split("Try asking:")[1]
        if "Try asking:" in HELP_TEXT
        else HELP_TEXT
    )
