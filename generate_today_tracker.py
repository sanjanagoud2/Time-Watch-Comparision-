"""Generate today's daily tracker files (Excel + PDF) into project folder."""
from datetime import date
from pathlib import Path
import io

from director_report import (
    build_director_daily_report,
    load_all_for_director,
)
from director_summary import build_email_text, export_pdf_summary

BASE = Path(__file__).parent
TODAY = date.today()
LABEL = TODAY.strftime("%d-%b-%Y")
OUT_DIR = BASE / "Daily Trackers"
OUT_DIR.mkdir(exist_ok=True)


def main():
    print("Loading data (this takes ~1-2 min)...")
    data = load_all_for_director(BASE)
    tw_daily = data["tw_daily"]
    latest_day = int(tw_daily["day"].max())
    print(f"Latest Time Watch day in folder: {latest_day} (May 2026 data)")

    daily = build_director_daily_report(
        latest_day, "All Sites", data["manual_daily"], tw_daily, data["salary"]
    )
    mismatches = daily[~daily["daily_status"].isin(["Match", "No data"])]

    # Excel
    xlsx_path = OUT_DIR / f"Daily_Tracker_{TODAY.isoformat()}.xlsx"
    summary_rows = []
    for site in ["Magadh", "Naini", "Pakur", "Talaipally"]:
        sd = daily[daily["site"] == site]
        sm = mismatches[mismatches["site"] == site]
        summary_rows.append({
            "Site": site,
            "Total Checked": len(sd),
            "Mismatches": len(sm),
            "Manual Present - TW Missed": int((sd["daily_status"] == "Manual marked present — TW did not capture").sum()),
            "TW Present - Manual Absent": int((sd["daily_status"] == "TW present — Manual absent/leave").sum()),
            "Matched": int((sd["daily_status"] == "Match").sum()),
        })
    import pandas as pd
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)
        mismatches.to_excel(writer, sheet_name="Mismatches", index=False)
        daily.to_excel(writer, sheet_name="All Records", index=False)
        subject, body = build_email_text(
            data["monthly_report"], data["summary"], "May 2026", daily=daily, day=latest_day
        )
        pd.DataFrame([{"Subject": subject, "Body": body}]).to_excel(writer, sheet_name="Email Template", index=False)
    print(f"Excel: {xlsx_path}")

    # PDF
    pdf_path = OUT_DIR / f"Daily_Tracker_{TODAY.isoformat()}.pdf"
    pdf_buf = io.BytesIO()
    export_pdf_summary(
        data["monthly_report"], data["summary"], pdf_buf,
        f"May 2026 (Day {latest_day})", daily=daily, day=latest_day,
    )
    pdf_path.write_bytes(pdf_buf.getvalue())
    print(f"PDF:  {pdf_path}")

    # Email txt
    subject, body = build_email_text(
        data["monthly_report"], data["summary"], "May 2026", daily=daily, day=latest_day
    )
    email_path = OUT_DIR / f"Director_Email_{TODAY.isoformat()}.txt"
    email_path.write_text(f"Subject: {subject}\n\n{body}", encoding="utf-8")
    print(f"Email: {email_path}")

    print(f"\nDay {latest_day} — Total: {len(daily)}, Mismatches: {len(mismatches)}")


if __name__ == "__main__":
    main()
