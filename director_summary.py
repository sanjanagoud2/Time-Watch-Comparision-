"""
One-page PDF summary and email-ready template for the director.
"""

from __future__ import annotations

import io
from datetime import date

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

SITES = ["Magadh", "Naini", "Pakur", "Talaipally"]


def _fmt_int(v) -> str:
    try:
        if v is None or pd.isna(v):
            return "—"
        return f"{int(round(float(v))):,}"
    except (TypeError, ValueError):
        return str(v)


def _fmt_rs(v) -> str:
    try:
        if v is None or pd.isna(v):
            return "—"
        return f"Rs.{float(v):,.0f}"
    except (TypeError, ValueError):
        return str(v)


def _monthly_kpis(report: pd.DataFrame) -> dict:
    diffs = report[~report["status"].isin(["Match", "Manual Only", "Biometric Only"])]
    ot_expl = int((diffs["core_days_diff"].abs() < 0.01).sum()) if len(diffs) else 0
    kpis = {
        "total": len(report),
        "matched": int((report["status"] == "Match").sum()),
        "differences": len(diffs),
        "ot_explained": ot_expl,
        "not_in_tw": int((report["status"] == "Manual Only").sum()),
        "tw_only": int((report["status"] == "Biometric Only").sum()),
    }
    if "gross_earnings" in report.columns:
        kpis["gross_paid"] = report["gross_earnings"].sum()
        if "salary_vs_manual_diff" in report.columns:
            kpis["salary_variance_cases"] = int(report["salary_vs_manual_diff"].abs().gt(500).sum())
        if "ot_days_salary" in report.columns:
            kpis["ot_paid"] = report["ot_days_salary"].sum()
    return kpis


def _top_issues(report: pd.DataFrame, n: int = 8) -> pd.DataFrame:
    issues = report[~report["status"].isin(["Match"])].copy()
    if "present_days_diff" in issues.columns:
        issues["_rank"] = issues["present_days_diff"].abs().fillna(0)
        # Manual Only rows have no diff; rank them by manual days so genuinely working people surface
        mo = issues["status"] == "Manual Only"
        issues.loc[mo, "_rank"] = issues.loc[mo, "manual_present_days"].fillna(0)
        issues = issues.sort_values("_rank", ascending=False)
    return issues.head(n)


# ---------------------------------------------------------------------------
# One-page PDF
# ---------------------------------------------------------------------------

def export_pdf_summary(
    report: pd.DataFrame,
    summary: pd.DataFrame,
    output: io.BytesIO,
    report_label: str = "May 2026",
    daily: pd.DataFrame | None = None,
    day: int | None = None,
) -> None:
    """Build a one-page A4 PDF director summary."""
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("T", parent=styles["Title"], fontSize=15, spaceAfter=2)
    sub_style = ParagraphStyle("S", parent=styles["Normal"], fontSize=8.5, textColor=colors.grey)
    h_style = ParagraphStyle("H", parent=styles["Heading2"], fontSize=10.5, spaceBefore=6, spaceAfter=3)
    cell_style = ParagraphStyle("C", parent=styles["Normal"], fontSize=7.5, leading=9)

    doc = SimpleDocTemplate(
        output,
        pagesize=A4,
        topMargin=12 * mm,
        bottomMargin=10 * mm,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
    )
    story = []

    story.append(Paragraph("Attendance & Salary — Director Summary", title_style))
    label = f"{report_label}" + (f" · Daily focus: Day {day}" if day else "")
    story.append(Paragraph(
        f"{label} · Generated {date.today().strftime('%d-%b-%Y')} · Sites: Magadh, Naini, Pakur, Talaipally · "
        "Manual register vs Time Watch (biometric) vs salary sheets",
        sub_style,
    ))
    story.append(Spacer(1, 4 * mm))

    # KPI row
    k = _monthly_kpis(report)
    kpi_data = [
        ["Total Employees", "Matched", "Differences", "OT Explained", "Not in Time Watch", "TW Only"],
        [_fmt_int(k["total"]), _fmt_int(k["matched"]), _fmt_int(k["differences"]),
         _fmt_int(k["ot_explained"]), _fmt_int(k["not_in_tw"]), _fmt_int(k["tw_only"])],
    ]
    kpi_table = Table(kpi_data, colWidths=[31 * mm] * 6)
    kpi_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f4e79")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, 0), 7),
        ("FONTSIZE", (0, 1), (-1, 1), 11),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c9d7e8")),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 4),
    ]))
    story.append(kpi_table)
    story.append(Spacer(1, 3 * mm))

    # Site summary table
    story.append(Paragraph("Site-wise Position", h_style))
    site_rows = summary[summary["Site"] != "ALL"] if "Site" in summary.columns else summary
    cols = ["Site", "Total Employees", "Matched", "Differences", "OT Explained",
            "Only Manual (not in TW)", "Only TW (not in manual)"]
    cols = [c for c in cols if c in site_rows.columns]
    header = ["Site", "Total", "Matched", "Diff", "OT Expl.", "Not in TW", "TW Only"][: len(cols)]
    data = [header]
    for _, r in site_rows.iterrows():
        data.append([str(r[cols[0]])] + [_fmt_int(r[c]) for c in cols[1:]])
    t = Table(data, colWidths=[32 * mm] + [25.5 * mm] * (len(cols) - 1))
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#d9e1f2")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c9d7e8")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f7fb")]),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(t)
    story.append(Spacer(1, 3 * mm))

    # Salary line
    if "gross_paid" in k:
        salary_bits = [f"Total gross paid: <b>{_fmt_rs(k['gross_paid'])}</b>"]
        if "ot_paid" in k and pd.notna(k["ot_paid"]) and k["ot_paid"]:
            salary_bits.append(f"OT salary paid: <b>{_fmt_rs(k['ot_paid'])}</b>")
        if "salary_variance_cases" in k:
            salary_bits.append(f"Salary vs manual variance &gt; Rs.500: <b>{_fmt_int(k['salary_variance_cases'])} cases</b>")
        story.append(Paragraph("Salary Check", h_style))
        story.append(Paragraph(" · ".join(salary_bits), styles["Normal"]))
        story.append(Spacer(1, 2 * mm))

    # Daily section (optional)
    if daily is not None and day is not None and len(daily):
        mismatches = daily[~daily["daily_status"].isin(["Match", "No data"])]
        story.append(Paragraph(f"Day {day} Snapshot", h_style))
        story.append(Paragraph(
            f"Records checked: <b>{len(daily):,}</b> · Mismatches: <b>{len(mismatches):,}</b> · "
            f"Manual present but TW missed: <b>{int((daily['daily_status'] == 'Manual marked present — TW did not capture').sum()):,}</b> · "
            f"TW present but manual absent/leave: <b>{int((daily['daily_status'] == 'TW present — Manual absent/leave').sum()):,}</b>",
            styles["Normal"],
        ))
        story.append(Spacer(1, 2 * mm))

    # Top issues table
    story.append(Paragraph("Top Cases Needing Attention (with proof)", h_style))
    issues = _top_issues(report, 8)
    idata = [["Site", "Employee", "Issue", "Proof (OT / Leave / Days)", "Verdict"]]
    for _, r in issues.iterrows():
        proof_parts = []
        if str(r.get("ot_proof", "")) not in ("", "No OT recorded", "nan"):
            proof_parts.append(str(r.get("ot_proof")))
        if str(r.get("leave_proof", "")) not in ("", "No leave recorded", "nan"):
            proof_parts.append(str(r.get("leave_proof")))
        diff = r.get("present_days_diff")
        if pd.notna(diff):
            proof_parts.append(f"Manual {_fmt_int(r.get('manual_present_days'))} vs TW {_fmt_int(r.get('bio_present_days'))} days")
        idata.append([
            Paragraph(str(r.get("site", "")), cell_style),
            Paragraph(f"{r.get('name', '')}<br/>{r.get('emp_id', '')}", cell_style),
            Paragraph(str(r.get("difference_reason", ""))[:110], cell_style),
            Paragraph(("; ".join(proof_parts))[:130] or "—", cell_style),
            Paragraph(str(r.get("director_verdict", ""))[:100], cell_style),
        ])
    it = Table(idata, colWidths=[16 * mm, 32 * mm, 46 * mm, 48 * mm, 44 * mm])
    it.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#d9e1f2")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 7.5),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c9d7e8")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f7fb")]),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(it)
    story.append(Spacer(1, 3 * mm))

    story.append(Paragraph(
        "Key reasons for differences: (1) OT/extra days in manual are not counted in Time Watch present days; "
        "(2) Time Watch export covers fewer days than the full month; (3) employees not registered in Time Watch; "
        "(4) missing punches (MIS) in Time Watch. Salary is paid on the manual register — cases above list where "
        "that differs from Time Watch evidence.",
        ParagraphStyle("F", parent=styles["Normal"], fontSize=7.5, textColor=colors.HexColor("#444444")),
    ))

    doc.build(story)


# ---------------------------------------------------------------------------
# Email-ready template
# ---------------------------------------------------------------------------

def build_email_text(
    report: pd.DataFrame,
    summary: pd.DataFrame,
    report_label: str = "May 2026",
    daily: pd.DataFrame | None = None,
    day: int | None = None,
    max_cases: int = 5,
) -> tuple[str, str]:
    """Return (subject, body) ready to paste into an email."""
    k = _monthly_kpis(report)
    today = date.today().strftime("%d-%b-%Y")

    if day is not None:
        subject = f"Daily Attendance Report — Day {day} ({report_label}) — Manual vs Time Watch"
    else:
        subject = f"Attendance & Salary Reconciliation — {report_label} — Manual vs Time Watch"

    lines: list[str] = []
    lines.append("Dear Sir,")
    lines.append("")
    lines.append(f"Please find below the attendance reconciliation summary for {report_label} (as of {today}).")
    lines.append("")
    lines.append("OVERALL POSITION")
    lines.append(f"- Total employees compared: {k['total']:,}")
    lines.append(f"- Attendance matched (manual = Time Watch): {k['matched']:,}")
    lines.append(f"- Differences (both sources, days differ): {k['differences']:,} (of which {k['ot_explained']:,} fully explained by OT)")
    lines.append(f"- Not registered in Time Watch (manual only): {k['not_in_tw']:,}")
    lines.append(f"- In Time Watch but not on manual register: {k['tw_only']:,}")
    if "gross_paid" in k:
        lines.append(f"- Total gross salary paid: {_fmt_rs(k['gross_paid'])}")
        if "salary_variance_cases" in k:
            lines.append(f"- Salary vs manual register variance above Rs.500: {k['salary_variance_cases']:,} cases")
    lines.append("")

    lines.append("SITE-WISE POSITION")
    site_rows = summary[summary["Site"] != "ALL"] if "Site" in summary.columns else summary
    for _, r in site_rows.iterrows():
        lines.append(
            f"- {r['Site']}: total {_fmt_int(r.get('Total Employees'))}, matched {_fmt_int(r.get('Matched'))}, "
            f"differences {_fmt_int(r.get('Differences'))}, not in TW {_fmt_int(r.get('Only Manual (not in TW)'))}, "
            f"TW only {_fmt_int(r.get('Only TW (not in manual)'))}"
        )
    lines.append("")

    if daily is not None and day is not None and len(daily):
        mismatches = daily[~daily["daily_status"].isin(["Match", "No data"])]
        lines.append(f"DAY {day} SNAPSHOT")
        lines.append(f"- Records checked: {len(daily):,}; mismatches: {len(mismatches):,}")
        lines.append(f"- Manual present but Time Watch did not capture: {int((daily['daily_status'] == 'Manual marked present — TW did not capture').sum()):,}")
        lines.append(f"- Time Watch present but manual shows absent/leave: {int((daily['daily_status'] == 'TW present — Manual absent/leave').sum()):,}")
        lines.append("")
        top_daily = mismatches.head(max_cases)
        if len(top_daily):
            lines.append(f"Sample cases (Day {day}):")
            for _, r in top_daily.iterrows():
                lines.append(f"  • {r.get('name')} ({r.get('emp_id')}, {r.get('site')}): {r.get('daily_status')} — {r.get('proof')}")
            lines.append("")

    issues = _top_issues(report, max_cases)
    if len(issues):
        lines.append("TOP CASES NEEDING ATTENTION (with proof)")
        for _, r in issues.iterrows():
            proof = []
            if str(r.get("ot_proof", "")) not in ("", "No OT recorded", "nan"):
                proof.append(str(r.get("ot_proof")))
            if str(r.get("leave_proof", "")) not in ("", "No leave recorded", "nan"):
                proof.append(str(r.get("leave_proof")))
            if pd.notna(r.get("present_days_diff")):
                proof.append(f"manual {_fmt_int(r.get('manual_present_days'))} vs TW {_fmt_int(r.get('bio_present_days'))} days")
            wage = r.get("wage_per_day")
            gross = r.get("gross_earnings")
            pay = []
            if pd.notna(wage):
                pay.append(f"wage/day {_fmt_rs(wage)}")
            if pd.notna(gross):
                pay.append(f"gross paid {_fmt_rs(gross)}")
            lines.append(
                f"  • {r.get('name')} ({r.get('emp_id')}, {r.get('site')}): {r.get('difference_reason', '')}"
            )
            if proof:
                lines.append(f"      Proof: {'; '.join(proof)}")
            if pay:
                lines.append(f"      Salary: {'; '.join(pay)} — {r.get('director_verdict', '')}")
        lines.append("")

    lines.append("KEY REASONS FOR DIFFERENCES")
    lines.append("1. OT/extra days are recorded in the manual register but not counted in Time Watch present days.")
    lines.append("2. Time Watch export covers fewer days than the full month (end-of-month days missing).")
    lines.append("3. Some employees are not yet registered in Time Watch (manual attendance only).")
    lines.append("4. Missing punches (MIS) in Time Watch on days the manual register marks present.")
    lines.append("")
    lines.append("Salaries are currently paid as per the manual register. The detailed employee-wise report with")
    lines.append("day-wise proof (OT, leave, punches) and salary validation is attached in Excel.")
    lines.append("")
    lines.append("Regards,")
    lines.append("HR / Payroll Team")

    return subject, "\n".join(lines)
