"""
Web UI — Manual vs Time Watch Attendance Comparison
Run: streamlit run attendance_ui.py
"""

from __future__ import annotations

import io
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from attendance_engine import (
    EXPORT_COLUMNS,
    EXPORT_HEADERS,
    MANUAL_LOADERS,
    SITE_MANUAL_DIRS,
    TW_DIR_NAME,
    build_comparison,
    export_to_excel,
    load_manual_for_site,
    load_manual_from_folder,
    load_timewatch_daily_files,
    load_timewatch_from_folder,
    load_timewatch_monthly,
    site_summary,
)
from director_report import (
    DIRECTOR_EXPORT_COLUMNS,
    DIRECTOR_HEADERS,
    build_director_daily_report,
    build_director_monthly_report,
    build_employee_sign_log,
    executive_summary,
    export_director_excel,
    load_all_for_director,
    load_manual_daily_long,
    load_salary_unified,
    load_timewatch_daily_long,
)
from director_summary import build_email_text, export_pdf_summary
from attendance_assistant import HELP_TEXT, answer_question
from registration_analysis import (
    build_not_in_tw_with_wage,
    build_tw_only_analysis,
    gap_summary_by_site,
)

BASE_DIR = Path(__file__).parent
SITES = ["Magadh", "Naini", "Pakur", "Talaipally"]

STATUS_INFO = {
    "Match": ("Match", "Manual and Time Watch present days match."),
    "Manual Higher": ("Manual Higher", "Manual > Time Watch. Often OT or missing TW days (30–31)."),
    "Biometric Higher": ("TW Higher", "Time Watch > manual — check manual marks."),
    "Manual Only": ("Not in Time Watch", "On manual register only — not registered in Time Watch."),
    "Biometric Only": ("TW Only", "In Time Watch but not on manual sheet."),
}

DISPLAY_RENAME = dict(zip(EXPORT_COLUMNS, EXPORT_HEADERS))


def format_load_error(exc: Exception) -> str:
    msg = str(exc)
    if "Permission denied" in msg or "Errno 13" in msg:
        fname = Path(msg.split("'")[-2]).name if "'" in msg else "an Excel file"
        return (
            f"**File locked:** `{fname}`\n\n"
            "1. **Close the file in Excel** (if open)\n"
            "2. Wait for **OneDrive** to finish syncing (cloud icon should be ✓)\n"
            "3. Click **Load / Refresh from folder** again\n\n"
            "Files in OneDrive folders are often locked while Excel or sync has them open."
        )
    return msg


def init_session():
    if "comparison" not in st.session_state:
        st.session_state.comparison = None
    if "summary" not in st.session_state:
        st.session_state.summary = None
    if "data_source" not in st.session_state:
        st.session_state.data_source = ""
    if "director_report" not in st.session_state:
        st.session_state.director_report = None
    if "manual_daily" not in st.session_state:
        st.session_state.manual_daily = None
    if "tw_daily" not in st.session_state:
        st.session_state.tw_daily = None
    if "salary" not in st.session_state:
        st.session_state.salary = None
    if "director_error" not in st.session_state:
        st.session_state.director_error = None
    if "chat_messages" not in st.session_state:
        st.session_state.chat_messages = []
    if "manual_df" not in st.session_state:
        st.session_state.manual_df = None
    if "bio_df" not in st.session_state:
        st.session_state.bio_df = None


def filter_df(df: pd.DataFrame, site, status, search, min_diff) -> pd.DataFrame:
    out = df.copy()
    if site and site != "All Sites":
        out = out[out["site"] == site]
    if status and status != "All Statuses":
        out = out[out["status"] == status]
    if search:
        q = search.strip().upper().replace("-", "").replace("_", "").replace(" ", "")
        mask = (
            out["emp_id"].astype(str).str.upper().str.replace("-", "", regex=False).str.contains(q, na=False)
            | out["name"].astype(str).str.upper().str.contains(search.strip().upper(), na=False)
        )
        out = out[mask]
    if min_diff > 0 and "present_days_diff" in out.columns:
        out = out[out["present_days_diff"].abs() >= min_diff]
    return out


def display_table(df: pd.DataFrame, key_prefix: str):
    sites = ["All Sites"] + sorted(df["site"].dropna().unique().tolist())
    statuses = ["All Statuses"] + sorted(df["status"].dropna().unique().tolist())
    c1, c2, c3, c4 = st.columns([2, 2, 2, 1])
    with c1:
        site = st.selectbox("Site", sites, key=f"{key_prefix}_site")
    with c2:
        status = st.selectbox("Status", statuses, key=f"{key_prefix}_status")
    with c3:
        search = st.text_input("Search ID or name", key=f"{key_prefix}_search")
    with c4:
        min_diff = st.number_input("Min diff", min_value=0, value=0, step=1, key=f"{key_prefix}_mindiff")

    filtered = filter_df(df, site, status, search, min_diff)
    cols = [c for c in EXPORT_COLUMNS if c in filtered.columns]
    st.caption(f"Showing **{len(filtered):,}** of **{len(df):,}** rows")
    st.dataframe(
        filtered[cols].rename(columns=DISPLAY_RENAME),
        use_container_width=True,
        hide_index=True,
        height=480,
    )
    csv = filtered[cols].rename(columns=DISPLAY_RENAME).to_csv(index=False).encode("utf-8")
    st.download_button(
        "Download this view (CSV)",
        csv,
        file_name=f"{key_prefix}_export.csv",
        mime="text/csv",
        key=f"{key_prefix}_csv",
    )
    return filtered



def run_from_uploads(manual_uploads: dict, tw_daily_files, tw_monthly_file):
    manual_frames = []
    for site, uploaded in manual_uploads.items():
        if uploaded is not None:
            manual_frames.append(load_manual_for_site(site, uploaded))
    if not manual_frames:
        raise ValueError("Upload at least one manual attendance file.")

    manual = pd.concat(manual_frames, ignore_index=True)

    if tw_monthly_file is not None:
        bio = load_timewatch_monthly(tw_monthly_file)
    elif tw_daily_files:
        bio = load_timewatch_daily_files(tw_daily_files)
    else:
        raise ValueError("Upload Time Watch daily files or one monthly export.")

    comparison = build_comparison(manual, bio)
    return comparison, site_summary(comparison)


def render_overview(comparison: pd.DataFrame, summary: pd.DataFrame):
    total = int(summary.loc[summary["Site"] == "ALL", "Total Employees"].iloc[0]) if "ALL" in summary["Site"].values else len(comparison)
    matched = int((comparison["status"] == "Match").sum())
    diffs = comparison[~comparison["status"].isin(["Match", "Manual Only", "Biometric Only"])]
    manual_only = int((comparison["status"] == "Manual Only").sum())
    tw_only = int((comparison["status"] == "Biometric Only").sum())
    ot_expl = int((diffs["core_days_diff"].abs() < 0.01).sum()) if len(diffs) else 0

    st.info(
        "**Why differences happen:** (1) OT/extra days in manual but not in TW present count "
        "(2) TW export may miss end-of-month days (3) Employees not registered in Time Watch "
        "(4) MIS / missing punches in Time Watch"
    )

    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Total", f"{total:,}")
    m2.metric("Matched", f"{matched:,}")
    m3.metric("Differences", f"{len(diffs):,}")
    m4.metric("OT Explained", f"{ot_expl:,}")
    m5.metric("Not in TW", f"{manual_only:,}")
    m6.metric("TW Only", f"{tw_only:,}")

    st.subheader("Site Summary")
    st.dataframe(summary, use_container_width=True, hide_index=True)

    chart_df = summary[summary["Site"] != "ALL"].set_index("Site")[
        ["Matched", "Differences", "Only Manual (not in TW)", "Only TW (not in manual)"]
    ]
    if not chart_df.empty:
        st.bar_chart(chart_df, height=360)


def render_employee_lookup(comparison: pd.DataFrame):
    search = st.text_input("Employee ID or name", placeholder="e.g. VPRMG0248 or Sanjay")
    if not search:
        st.info("Search above to see employee details.")
        return
    results = filter_df(comparison, "All Sites", "All Statuses", search, 0)
    if results.empty:
        st.warning("No employee found.")
        return
    for _, row in results.head(8).iterrows():
        label, desc = STATUS_INFO.get(row["status"], (row["status"], ""))
        with st.container(border=True):
            st.markdown(f"### {row.get('name', '—')}  \n**{row.get('emp_id', '—')}** · {row.get('site', '—')}")
            if pd.notna(row.get("difference_reason")):
                st.warning(str(row["difference_reason"]))
            else:
                st.caption(desc)
            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("Manual Present", row.get("manual_present_days", "—"))
            c2.metric("Manual OT", row.get("manual_ot_days", "—"))
            c3.metric("TW Present", row.get("bio_present_days", "—"))
            c4.metric("Raw Diff", f"{row.get('present_days_diff', 0):+.0f}" if pd.notna(row.get("present_days_diff")) else "—")
            c5.metric("Status", label)


def render_upload_panel():
    st.subheader("Upload Manual Attendance (per site)")
    st.caption("Upload one Excel file per site. Supported formats match your May 2026 templates.")
    manual_uploads = {}
    cols = st.columns(2)
    for i, site in enumerate(SITES):
        with cols[i % 2]:
            manual_uploads[site] = st.file_uploader(
                f"{site} manual",
                type=["xlsx", "xls"],
                key=f"manual_{site}",
            )

    st.subheader("Upload Time Watch Data")
    tw_mode = st.radio(
        "Time Watch format",
        ["Daily exports (multiple files)", "Monthly summary (single file)"],
        horizontal=True,
    )
    tw_daily_files = None
    tw_monthly_file = None
    if tw_mode.startswith("Daily"):
        uploaded = st.file_uploader(
            "Daily Time Watch files (1.05.xlsx, 2.05.xlsx, …)",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="upload_tw_daily",
        )
        if uploaded:
            tw_daily_files = [io.BytesIO(f.getvalue()) for f in uploaded]
    else:
        tw_monthly_file = st.file_uploader(
            "Monthly Time Watch export (Sheet2 with PresentDays)",
            type=["xlsx", "xls"],
            key="tw_monthly",
        )
        if tw_monthly_file:
            tw_monthly_file = io.BytesIO(tw_monthly_file.getvalue())

    st.subheader("Optional — Salary Sheets")
    st.file_uploader(
        "Salary files (per site — auto-loaded from folder if present)",
        type=["xlsx", "xls"],
        accept_multiple_files=True,
        key="salary_upload",
    )
    st.caption("Salary files in site folders (`may magadh/`, `may Naini/`, …) are loaded automatically for Director Report.")

    if st.button("Run Comparison from Uploads", type="primary", use_container_width=True):
        try:
            with st.spinner("Processing uploaded files…"):
                comp, summ = run_from_uploads(manual_uploads, tw_daily_files, tw_monthly_file)
                st.session_state.comparison = comp
                st.session_state.summary = summ
                st.session_state.data_source = "Uploaded files"
                st.success(f"Compared **{len(comp):,}** employee records.")
                st.rerun()
        except Exception as e:
            st.error(f"Comparison failed: {e}")


def ensure_punch_data(base_dir: Path) -> bool:
    """Load day-wise TW punches + manual marks if not already in session."""
    if st.session_state.tw_daily is not None and st.session_state.manual_daily is not None:
        return True
    tw_dir = base_dir / TW_DIR_NAME
    if not tw_dir.exists():
        return False
    try:
        st.session_state.manual_daily = load_manual_daily_long(base_dir)
        st.session_state.tw_daily = load_timewatch_daily_long(tw_dir)
        return True
    except Exception as e:
        st.error(format_load_error(e))
        return False


def render_sign_in_out_log(comparison: pd.DataFrame):
    st.subheader("Sign In / Sign Out — All Days")
    st.markdown(
        "Day-wise **Time Watch punch times** (Sign In, Sign Out, Lunch, Hours, OT) "
        "with **manual attendance mark** for comparison."
    )

    if not ensure_punch_data(BASE_DIR):
        st.warning("Load data from folder first (sidebar **Load / Refresh from folder**).")
        if st.button("Load punch data now", type="primary"):
            with st.spinner("Loading daily punches for all employees (~1–2 minutes)…"):
                if ensure_punch_data(BASE_DIR):
                    st.rerun()
        return

    tw_daily = st.session_state.tw_daily
    manual_daily = st.session_state.manual_daily
    days_available = sorted(tw_daily["day"].dropna().unique().astype(int).tolist())
    st.caption(f"Time Watch days loaded: **{len(days_available)}** (Day {min(days_available)} – {max(days_available)})")

    filt1, filt2, filt3 = st.columns([1.2, 1, 1.8])
    with filt1:
        site_filter = st.selectbox("Site", ["All Sites"] + SITES, key="sign_log_site")
    with filt2:
        start_day, end_day = st.select_slider(
            "Day range",
            options=days_available,
            value=(days_available[0], days_available[-1]),
            key="sign_log_range",
        )
    with filt3:
        search = st.text_input("Employee ID or name", placeholder="e.g. VPRMG0017 or Shankar", key="sign_log_search")

    filtered_comparison = comparison.copy()
    if site_filter != "All Sites":
        filtered_comparison = filtered_comparison[filtered_comparison["site"] == site_filter]

    if not search:
        st.info("Enter an employee ID or name above to see all-day sign in/out.")
        return

    hits = filter_df(filtered_comparison, "All Sites", "All Statuses", search, 0)
    if hits.empty:
        st.warning("No employee found.")
        return

    hit_options = hits["emp_id"].drop_duplicates().tolist()
    selected_emp_ids = st.multiselect(
        "Select one or more employees",
        hit_options,
        default=hit_options[:1],
        format_func=lambda e: f"{hits[hits['emp_id'] == e]['name'].iloc[0]} ({e}) — {hits[hits['emp_id'] == e]['site'].iloc[0]}",
        key="sign_log_emps",
    )
    if not selected_emp_ids:
        st.info("Select at least one employee.")
        return

    emp_id = selected_emp_ids[0]
    row = hits[hits["emp_id"] == emp_id].iloc[0]
    log = build_employee_sign_log(emp_id, tw_daily, manual_daily)
    log = log[(log["Day"] >= start_day) & (log["Day"] <= end_day)].reset_index(drop=True)

    if log.empty:
        st.warning(f"No Time Watch punch data found for **{emp_id}** (employee may be manual-only / not in TW).")
        if manual_daily is not None:
            man = manual_daily[manual_daily["emp_id"] == emp_id]
            if len(man):
                st.markdown("**Manual marks only** (no TW punches):")
                st.dataframe(
                    man[["day", "manual_mark", "manual_present"]].rename(columns={
                        "day": "Day", "manual_mark": "Manual Mark", "manual_present": "Present",
                    }),
                    hide_index=True,
                    use_container_width=True,
                )
        return

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Employee", row.get("name", "—")[:20])
    c2.metric("Site", row.get("site", "—"))
    c3.metric("Days with TW data", len(log))
    c4.metric("TW present days", int((log["TW Status"].astype(str).str.strip().str.startswith("P")).sum()))
    c5.metric("Manual present (month)", row.get("manual_present_days", "—"))

    st.dataframe(log, use_container_width=True, hide_index=True, height=520)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        log.to_excel(writer, sheet_name="Sign In Out", index=False)
        meta = pd.DataFrame([
            {"Field": "Employee ID", "Value": emp_id},
            {"Field": "Name", "Value": row.get("name")},
            {"Field": "Site", "Value": row.get("site")},
            {"Field": "Month", "Value": "May 2026"},
            {"Field": "TW days", "Value": len(log)},
        ])
        meta.to_excel(writer, sheet_name="Info", index=False)
    st.download_button(
        "Download Excel — Sign In/Out log",
        buf.getvalue(),
        file_name=f"SignInOut_{emp_id}_May2026.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        key=f"dl_sign_{emp_id}",
    )

    if len(selected_emp_ids) > 1:
        bulk_buf = io.BytesIO()
        with pd.ExcelWriter(bulk_buf, engine="openpyxl") as writer:
            summary_rows = []
            for sel_emp_id in selected_emp_ids:
                sel_row = hits[hits["emp_id"] == sel_emp_id].iloc[0]
                sel_log = build_employee_sign_log(sel_emp_id, tw_daily, manual_daily)
                sel_log = sel_log[(sel_log["Day"] >= start_day) & (sel_log["Day"] <= end_day)].reset_index(drop=True)
                summary_rows.append({
                    "Employee ID": sel_emp_id,
                    "Name": sel_row.get("name"),
                    "Site": sel_row.get("site"),
                    "Rows": len(sel_log),
                })
                sheet_name = sel_emp_id[:31]
                sel_log.to_excel(writer, sheet_name=sheet_name, index=False)
            pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)

        st.download_button(
            "Download Excel — Bulk Sign In/Out",
            bulk_buf.getvalue(),
            file_name=f"SignInOut_Bulk_Day{start_day:02d}_to_{end_day:02d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_sign_bulk",
        )


def load_director_data(base_dir: Path):
    """Load daily detail + salary + build director monthly report."""
    tw_dir = base_dir / TW_DIR_NAME
    if not tw_dir.exists():
        return
    st.session_state.director_error = None
    try:
        manual_daily = load_manual_daily_long(base_dir)
        tw_daily = load_timewatch_daily_long(tw_dir)
        salary = load_salary_unified(base_dir)
        if st.session_state.comparison is not None:
            st.session_state.director_report = build_director_monthly_report(
                st.session_state.comparison, salary, manual_daily, tw_daily, base_dir
            )
        st.session_state.manual_daily = manual_daily
        st.session_state.tw_daily = tw_daily
        st.session_state.salary = salary
        st.session_state.director_error = None
    except Exception as e:
        st.session_state.director_report = None
        st.session_state.director_error = str(e)


def _build_director_artifacts(report, summary, mode_label, daily=None, day=None, action_cols=None, action_df=None):
    """Generate Excel, PDF, email, and summary tables for preview + download."""
    exec_label = f"Daily — Day {day}" if day else "Monthly — May 2026"
    exec_sum = executive_summary(report, summary, exec_label)
    subject, body = build_email_text(report, summary, "May 2026", daily=daily, day=day)

    xbuf = io.BytesIO()
    export_director_excel(report, daily, exec_sum, xbuf, day=day)
    xname = f"Director_Report_Day_{day:02d}.xlsx" if day else "Director_Monthly_Report.xlsx"

    pdf_bytes = None
    pdf_name = f"Director_Summary_Day_{day:02d}.pdf" if day else "Director_Summary_May2026.pdf"
    try:
        pdf_buf = io.BytesIO()
        export_pdf_summary(report, summary, pdf_buf, "May 2026", daily=daily, day=day)
        pdf_bytes = pdf_buf.getvalue()
    except Exception:
        pdf_bytes = None

    csv_bytes = None
    csv_name = "director_action_items.csv"
    if action_df is not None and action_cols is not None:
        csv_bytes = action_df[action_cols].to_csv(index=False).encode("utf-8")

    email_bytes = f"Subject: {subject}\n\n{body}".encode("utf-8")
    email_name = f"Director_Email_Day_{day:02d}.txt" if day else "Director_Email_Monthly.txt"

    preview_df = action_df if action_df is not None else (
        daily[~daily["daily_status"].isin(["Match", "No data"])] if daily is not None else report.head(50)
    )

    return {
        "exec_sum": exec_sum,
        "subject": subject,
        "body": body,
        "excel_bytes": xbuf.getvalue(),
        "excel_name": xname,
        "pdf_bytes": pdf_bytes,
        "pdf_name": pdf_name,
        "csv_bytes": csv_bytes,
        "csv_name": csv_name,
        "email_bytes": email_bytes,
        "email_name": email_name,
        "preview_df": preview_df,
        "mode_label": mode_label,
        "day": day,
    }


def _render_preview_and_download(artifacts: dict):
    """Preview + download row for Director Report."""
    st.markdown("### Preview & Download")
    st.caption("Review the report below, then download Excel, PDF, or email text for your director.")

    tab_sum, tab_pdf, tab_email, tab_data = st.tabs([
        "Summary preview",
        "PDF preview",
        "Email preview",
        "Data preview",
    ])

    with tab_sum:
        st.dataframe(artifacts["exec_sum"], hide_index=True, use_container_width=True)
        st.markdown("**Email subject**")
        st.code(artifacts["subject"])

    with tab_pdf:
        if artifacts["pdf_bytes"]:
            try:
                st.pdf(artifacts["pdf_bytes"], height=600)
            except Exception:
                import base64
                b64 = base64.b64encode(artifacts["pdf_bytes"]).decode()
                st.markdown(
                    f'<iframe src="data:application/pdf;base64,{b64}" width="100%" height="600"></iframe>',
                    unsafe_allow_html=True,
                )
        else:
            st.warning("PDF preview unavailable. Install reportlab: `pip install reportlab`")

    with tab_email:
        st.text_area("Email body (copy-paste)", value=artifacts["body"], height=420)

    with tab_data:
        preview = artifacts["preview_df"]
        if preview is not None and len(preview):
            st.dataframe(preview.head(100), use_container_width=True, hide_index=True, height=400)
            if len(preview) > 100:
                st.caption(f"Showing first 100 of {len(preview):,} rows. Download Excel for full detail.")
        else:
            st.info("No action items to preview for this view.")

    st.markdown("#### Download files")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.download_button(
            "Excel — Full Report",
            artifacts["excel_bytes"],
            file_name=artifacts["excel_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
            key=f"dl_excel_{artifacts['mode_label']}_{artifacts['day'] or 'monthly'}",
        )
    with c2:
        if artifacts["pdf_bytes"]:
            st.download_button(
                "PDF — One-Page Summary",
                artifacts["pdf_bytes"],
                file_name=artifacts["pdf_name"],
                mime="application/pdf",
                use_container_width=True,
                type="primary",
                key=f"dl_pdf_{artifacts['mode_label']}_{artifacts['day'] or 'monthly'}",
            )
        else:
            st.button("PDF unavailable", disabled=True, use_container_width=True)
    with c3:
        st.download_button(
            "Email — Download .txt",
            artifacts["email_bytes"],
            file_name=artifacts["email_name"],
            mime="text/plain",
            use_container_width=True,
            key=f"dl_email_{artifacts['mode_label']}_{artifacts['day'] or 'monthly'}",
        )
    with c4:
        if artifacts["csv_bytes"]:
            st.download_button(
                "CSV — Action Items",
                artifacts["csv_bytes"],
                file_name=artifacts["csv_name"],
                mime="text/csv",
                use_container_width=True,
                key=f"dl_csv_{artifacts['mode_label']}_{artifacts['day'] or 'm'}",
            )
    st.markdown("---")


def _render_data_assistant(ctx: dict):
    """Chat-style assistant grounded in loaded report data."""
    st.markdown("### Ask about this data")
    st.caption("Questions are answered from your loaded comparison and director report — not from the internet.")

    with st.expander("What can I ask?", expanded=False):
        st.markdown(HELP_TEXT)

    for msg in st.session_state.chat_messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    col_a, col_b = st.columns([4, 1])
    with col_b:
        if st.button("Clear chat", use_container_width=True):
            st.session_state.chat_messages = []
            st.rerun()

    if prompt := st.chat_input("e.g. How many mismatches on day 30? Why is VPRMG0017 different?"):
        st.session_state.chat_messages.append({"role": "user", "content": prompt})
        reply = answer_question(prompt, ctx)
        st.session_state.chat_messages.append({"role": "assistant", "content": reply})
        st.rerun()


def _render_export_bar(report, summary, mode_label, daily=None, day=None, action_cols=None, action_df=None):
    """Legacy wrapper — preview + download."""
    artifacts = _build_director_artifacts(report, summary, mode_label, daily, day, action_cols, action_df)
    _render_preview_and_download(artifacts)


def render_director_report():
    st.subheader("Director Report — Daily & Monthly with Proof")
    st.markdown(
        "Use this tab to prepare **daily reports for your director**: attendance differences, "
        "**OT/leave proof**, day-wise punch evidence, and **salary validation** (wage/day, payable days, gross vs expected)."
    )

    if st.session_state.director_report is None:
        if st.session_state.director_error:
            st.error(f"Director report failed: {st.session_state.director_error}")
        else:
            st.info(
                "Building director report automatically… If this is your first visit, wait ~1 min then refresh this tab."
            )
        if st.button("Build Director Report now", type="primary"):
            with st.spinner("Loading daily punches, salary sheets, and building proof…"):
                load_director_data(BASE_DIR)
                st.rerun()
        # Try auto-build in background on tab visit
        elif st.session_state.comparison is not None:
            with st.spinner("Auto-loading director report… (about 2–3 minutes)"):
                load_director_data(BASE_DIR)
                if st.session_state.director_report is not None:
                    st.rerun()
        elif st.session_state.comparison is None:
            st.warning("Load comparison data first (Overview tab or sidebar **Load / Refresh from folder**).")
        return

    report = st.session_state.director_report
    manual_daily = st.session_state.manual_daily
    tw_daily = st.session_state.tw_daily

    st.success("Director report is ready. Preview and download below, or ask the assistant any question about this data.")
    rb1, rb2 = st.columns([1, 4])
    with rb1:
        if st.button("Rebuild Director Report", use_container_width=True):
            with st.spinner("Rebuilding… (about 2–3 minutes)"):
                load_director_data(BASE_DIR)
                st.rerun()

    mode = st.radio("Report type", ["Daily report (single day)", "Monthly summary (full month)"], horizontal=True)

    assistant_ctx = {
        "comparison": st.session_state.comparison,
        "director_report": report,
        "summary": st.session_state.summary,
        "tw_daily": tw_daily,
        "manual_daily": manual_daily,
        "build_daily_fn": lambda d, s: build_director_daily_report(
            d, s, manual_daily, tw_daily, st.session_state.salary
        ),
        "manual_df": st.session_state.manual_df,
        "bio_df": st.session_state.bio_df,
        "current_daily": None,
        "current_day": None,
    }

    if mode.startswith("Daily"):
        available_days = sorted(tw_daily["day"].dropna().unique().astype(int).tolist()) if tw_daily is not None else list(range(1, 32))
        c1, c2 = st.columns(2)
        with c1:
            day = st.selectbox("Select day of month", available_days, index=len(available_days) - 1)
        with c2:
            site = st.selectbox("Site", ["All Sites", "Magadh", "Naini", "Pakur", "Talaipally"])

        daily = build_director_daily_report(day, site, manual_daily, tw_daily, st.session_state.salary)
        mismatches = daily[~daily["daily_status"].isin(["Match", "No data"])]

        assistant_ctx["current_daily"] = daily
        assistant_ctx["current_day"] = day

        _render_export_bar(report, st.session_state.summary, "daily", daily=daily, day=day)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric(f"Day {day} — Total records", len(daily))
        m2.metric("Mismatches", len(mismatches))
        m3.metric("Manual present — TW missed", int((daily["daily_status"] == "Manual marked present — TW did not capture").sum()))
        m4.metric("TW present — Manual absent", int((daily["daily_status"] == "TW present — Manual absent/leave").sum()))

        st.markdown("#### Mismatches only (for director)")
        dcols = ["site", "emp_id", "name", "daily_status", "manual_mark", "tw_status", "proof"]
        st.dataframe(
            mismatches[dcols].rename(columns={
                "site": "Site", "emp_id": "Emp ID", "name": "Name",
                "daily_status": "Issue", "manual_mark": "Manual",
                "tw_status": "Time Watch", "proof": "Proof (IN/OUT)",
            }),
            use_container_width=True,
            hide_index=True,
            height=400,
        )

        st.markdown("#### Narrative for director (copy-paste)")
        for site_name in (["Magadh", "Naini", "Pakur", "Talaipally"] if site == "All Sites" else [site]):
            sm = mismatches[mismatches["site"] == site_name]
            if len(sm):
                st.markdown(f"**{site_name} — Day {day}:** {len(sm)} employees with manual vs Time Watch mismatch.")
                for _, r in sm.head(5).iterrows():
                    st.markdown(f"- **{r['name']}** ({r['emp_id']}): {r['daily_status']}. Proof: {r['proof']}")

    else:
        action = report[
            ~report["status"].isin(["Match"])
            | report["director_verdict"].astype(str).str.contains(
                "overpay|NOT in Time Watch|TW only|paid on manual|Review|mismatch", case=False, na=False
            )
        ]
        cols = [c for c in DIRECTOR_EXPORT_COLUMNS if c in action.columns]
        _render_export_bar(report, st.session_state.summary, "monthly", action_cols=cols, action_df=action)

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total employees", len(report))
        m2.metric("Action items", len(action))
        m3.metric("Not in Time Watch", int((report["status"] == "Manual Only").sum()))
        m4.metric("Salary vs manual gap", int(report["salary_vs_manual_diff"].abs().gt(500).sum()) if "salary_vs_manual_diff" in report.columns else 0)
        m5.metric("With OT proof", int(report["ot_proof"].astype(str).str.contains("Manual OT", na=False).sum()))

        st.markdown("#### Action items — attendance + salary issues")
        cols = [c for c in DIRECTOR_EXPORT_COLUMNS if c in action.columns]
        st.dataframe(
            action[cols].rename(columns=dict(zip(DIRECTOR_EXPORT_COLUMNS, DIRECTOR_HEADERS))),
            use_container_width=True,
            hide_index=True,
            height=450,
        )

        st.markdown("#### Sample director narrative")
        for site_name in ["Magadh", "Naini", "Pakur", "Talaipally"]:
            sa = action[action["site"] == site_name]
            if not len(sa):
                continue
            st.markdown(f"**{site_name}:** {len(sa)} cases need review.")
            sample = sa.head(3)
            for _, r in sample.iterrows():
                st.markdown(
                    f"- **{r.get('name')}** ({r.get('emp_id')}): {r.get('difference_reason', '')} "
                    f"| OT: {r.get('ot_proof', '')} | Leave: {r.get('leave_proof', '')} "
                    f"| Wage/day: Rs.{r.get('wage_per_day', '—')} | Gross paid: Rs.{r.get('gross_earnings', '—')} "
                    f"| Verdict: **{r.get('director_verdict', '')}**"
                )

    st.markdown("---")
    _render_data_assistant(assistant_ctx)


def render_not_in_tw_wage(comparison: pd.DataFrame):
    st.subheader("Not in Time Watch — with wage details")
    st.markdown(
        "Employees on the **manual register** but **not in Time Watch**. "
        "Wage is pulled from **site salary sheets** (emp ID match, then name match)."
    )
    manual_dir = BASE_DIR
    salary = load_salary_unified(manual_dir)
    df = build_not_in_tw_with_wage(comparison, salary, manual_dir)

    with_wage = int(df["gross_earnings"].notna().sum()) if "gross_earnings" in df.columns else 0
    c1, c2, c3 = st.columns(3)
    c1.metric("Not in TW", len(df))
    c2.metric("With salary / wage", with_wage)
    c3.metric("No salary record", len(df) - with_wage)

    st.markdown("#### Site-wise")
    st.dataframe(gap_summary_by_site(comparison), hide_index=True, use_container_width=True)

    site = st.selectbox("Filter site", ["All Sites"] + SITES, key="mo_wage_site")
    view = df if site == "All Sites" else df[df["site"] == site]
    st.dataframe(view, use_container_width=True, hide_index=True, height=450)

    buf = io.BytesIO()
    view.to_excel(buf, index=False, engine="openpyxl")
    st.download_button(
        "Download Excel — Not in TW + Wage",
        buf.getvalue(),
        file_name="Not_in_TimeWatch_with_Wage.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


def render_tw_only_analysis(comparison: pd.DataFrame):
    st.subheader("TW Only — why are they not on manual?")
    st.markdown(
        "These employees appear in **Time Watch** but not on the **manual attendance sheet**. "
        "Common causes: **not added to manual roster**, **new ID (2300+ at Talaipally)**, "
        "**registered in TW with 0 punches**, or **name/ID mismatch** (see name match column)."
    )
    manual = st.session_state.manual_df
    bio = st.session_state.bio_df
    if manual is None or bio is None:
        st.warning("Reload data from sidebar to run TW-only analysis.")
        return

    df = build_tw_only_analysis(comparison, manual, bio)
    st.markdown("#### Site-wise gaps")
    gs = gap_summary_by_site(comparison)
    st.dataframe(gs, hide_index=True, use_container_width=True)

    for site in SITES:
        sub = df[df["site"] == site]
        if not len(sub):
            continue
        zero_p = int((sub["bio_present_days"].fillna(0) <= 0).sum())
        name_m = int(sub["name_match_on_manual"].astype(str).str.startswith("Yes").sum())
        st.markdown(f"**{site}** — TW only: **{len(sub)}** | 0 present days: **{zero_p}** | possible name/ID match: **{name_m}**")

    site = st.selectbox("Filter site", ["All Sites"] + SITES, key="tw_only_site")
    view = df if site == "All Sites" else df[df["site"] == site]
    st.dataframe(view, use_container_width=True, hide_index=True, height=450)

    buf = io.BytesIO()
    view.to_excel(buf, index=False, engine="openpyxl")
    st.download_button(
        "Download Excel — TW Only analysis",
        buf.getvalue(),
        file_name="TW_Only_Analysis.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


def main():
    st.set_page_config(
        page_title="Time Watch vs Manual Attendance",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    init_session()

    st.title("Time Watch vs Manual Attendance")
    st.markdown("Compare manual registers with **Time Watch** across **Magadh, Naini, Pakur, Talaipally**.")

    with st.sidebar:
        st.header("Data source")
        source = st.radio(
            "Choose source",
            ["Use files in project folder", "Upload new files"],
            index=0,
        )

        if source.startswith("Use files"):
            if st.button("Load / Refresh from folder", use_container_width=True, type="primary"):
                try:
                    with st.spinner("Loading site manual folders + May Time Watch…"):
                        manual = load_manual_from_folder(BASE_DIR)
                        bio = load_timewatch_from_folder(BASE_DIR / TW_DIR_NAME)
                        comp = build_comparison(manual, bio)
                        st.session_state.comparison = comp
                        st.session_state.summary = site_summary(comp)
                        st.session_state.manual_df = manual
                        st.session_state.bio_df = bio
                        st.session_state.data_source = "Project folder (May data)"
                        load_director_data(BASE_DIR)
                        st.rerun()
                except Exception as e:
                    st.error(format_load_error(e))
            st.markdown("**Expected paths:**")
            st.code(
                "may magadh/\nmay Naini/\nmay pakur/\nmay Talaipally/\nMay Time Watch/",
                language="text",
            )
        else:
            st.info("Use the **Upload Data** tab to add files, then run comparison.")

        st.markdown("---")
        st.markdown("**Status legend**")
        for _, (label, desc) in STATUS_INFO.items():
            st.markdown(f"**{label}** — {desc}")

        if st.session_state.data_source:
            st.markdown("---")
            st.caption(f"Loaded: {st.session_state.data_source}")

    if st.session_state.comparison is None:
        # Auto-load folder data on first visit
        tw_dir = BASE_DIR / TW_DIR_NAME
        site_dirs_ok = any((BASE_DIR / d).exists() for d in SITE_MANUAL_DIRS.values())
        if site_dirs_ok and tw_dir.exists():
            try:
                manual = load_manual_from_folder(BASE_DIR)
                bio = load_timewatch_from_folder(tw_dir)
                comp = build_comparison(manual, bio)
                st.session_state.comparison = comp
                st.session_state.summary = site_summary(comp)
                st.session_state.manual_df = manual
                st.session_state.bio_df = bio
                st.session_state.data_source = "Project folder (May data)"
                load_director_data(BASE_DIR)
            except Exception as e:
                st.warning(format_load_error(e))
        else:
            missing = []
            if not site_dirs_ok:
                missing.append("site folders (may magadh / may Naini / may pakur / may Talaipally)")
            if not tw_dir.exists():
                missing.append("May Time Watch/")
            st.warning("Missing data folders: " + ", ".join(missing))

    tab_overview, tab_director, tab_signlog, tab_search, tab_diff, tab_all, tab_mo_wage, tab_tw, tab_upload = st.tabs([
        "Overview",
        "Director Report",
        "Sign In/Out",
        "Find Employee",
        "Differences",
        "All Employees",
        "Not in TW + Wage",
        "TW Only (why?)",
        "Upload Data",
    ])

    with tab_upload:
        render_upload_panel()

    if st.session_state.comparison is None:
        st.warning("No comparison loaded. Use **Upload Data** tab or sidebar **Load from folder**.")
        return

    comparison = st.session_state.comparison
    summary = st.session_state.summary

    with tab_overview:
        render_overview(comparison, summary)

    with tab_director:
        render_director_report()

    with tab_signlog:
        render_sign_in_out_log(comparison)

    with tab_search:
        render_employee_lookup(comparison)

    with tab_diff:
        st.warning("Employees in **both** manual and Time Watch where present days **do not match**.")
        diffs = comparison[~comparison["status"].isin(["Match", "Manual Only", "Biometric Only"])]
        display_table(diffs, "differences")

    with tab_all:
        display_table(comparison, "all")

    with tab_mo_wage:
        render_not_in_tw_wage(comparison)

    with tab_tw:
        render_tw_only_analysis(comparison)

    st.markdown("---")
    col1, col2 = st.columns([3, 1])
    with col1:
        st.caption(
            "**Raw Diff** = Manual Present − TW Present · "
            "**Core Diff** = (Manual Present − OT) − TW Present"
        )
    with col2:
        buf = io.BytesIO()
        export_to_excel(comparison, buf)
        st.download_button(
            "Download Excel Report",
            buf.getvalue(),
            file_name="Attendance_Comparison_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


if __name__ == "__main__":
    main()
