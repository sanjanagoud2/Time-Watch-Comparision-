# MINUTES OF MEETING (MoM)

**Subject:** Time Watch Follow-up Meeting — Shift Punch Logic, Leave Management & System Customisation  
**Date:** 17 July 2026  
**Time:** ______________________  
**Venue / Mode:** ______________________  

---

## Attendees

| S.No | Name | Designation | Site / Department |
|------|------|-------------|-------------------|
| 1 | | Site HR | |
| 2 | | Site HR | |
| 3 | | Internal HR | |
| 4 | | Time Watch Representative | |
| 5 | Neelima Mam | | Problem Resolution & Regularization |
| 6 | | | |

**Absentees / Regrets:** ______________________  
**Prepared by:** ______________________  
**Reviewed by:** ______________________  

---

## Purpose of Meeting

Follow-up discussion with Site HRs, Internal HR, and the Time Watch team to review unresolved punch capture issues, understand Leave Management configuration, and agree on required system customisations for shift timings and employee group policies.

---

## Points Discussed

### 1. Split-Shift Punch Logic — Morning OUT Not Captured Correctly

A specific shift pattern was discussed where the system is not interpreting punches correctly across day boundaries:

| Time Slot | Activity |
|-----------|----------|
| 05:00 AM | Punch IN |
| 01:00 PM | Punch OUT |
| 01:00 PM – 07:30 PM | Rest / break period |
| 09:00 PM – next day 05:00 AM | Second leg of shift (night span) |

**Issue raised:**
- The **morning OUT punch (01:00 PM)** and the **night-span shift (09:00 PM to next morning 05:00 AM)** are not being mapped as a single continuous shift cycle.
- The **09:00 PM punch IN** is being treated as the **next day’s IN punch**, but the corresponding **OUT punch (next morning 05:00 AM)** is **not being linked or captured as the OUT for that shift**.
- As a result, the employee appears with an **IN punch without a matching OUT punch**, leading to incorrect present-day calculation and mismatch with manual attendance.

**Impact:** Employees on split / extended shifts show incomplete punch pairs in Time Watch, causing false absent or half-day entries during Manual vs TW comparison.

---

### 2. Leave Management Configuration — Manual Entry by Site HRs

- The **Time Watch representative explained the Leave Management module** and how attendance components can be maintained within the system.
- It was clarified that **Site HRs can manually enter** the following in Time Watch:
  - **Leaves**
  - **Comp Offs**
  - **Paid Holidays**
- This will help align Time Watch records with manual/salary attendance and reduce unexplained differences during monthly comparison.
- Site HRs were advised to **use Leave Management regularly** wherever manual attendance reflects leave, comp off, or paid holiday, and TW does not auto-capture the same.

---

### 3. Round Clock Issues

- **Round-the-clock (24-hour) shift operations** were discussed, where employees work across multiple time bands and calendar days.
- Time Watch is **not handling round-the-clock shift transitions correctly**, especially where:
  - Shifts cross midnight
  - Multiple IN/OUT pairs occur within a 24-hour window
  - Rest periods fall between two active work legs
- This contributes to **incorrect day-wise attendance splitting** and affects site-wise comparison totals.

---

### 4. Random Missing OUT Punches

- It was reported that **OUT punches are going missing randomly for some employees** across sites.
- This is not limited to one shift type — it occurs intermittently and affects different employees on different days.
- Possible contributing factors discussed:
  - Biometric/device connectivity issues at punch-out time
  - Shift configuration not matching actual site working hours
  - System not retaining OUT punch when IN of next shift is recorded first
- These random misses directly impact **present day count** and create recurring differences in the comparison sheets.

---

### 5. Request for Customisation — Shift Timings & Employee Group Policies

- Internal HR and Site HRs **requested Time Watch customisation** to align the system with actual site working patterns.
- Specific customisation requirements discussed:

  **A. Shift Timing Customisation**
  - Configure site-specific shift start/end times
  - Support split shifts (e.g., 05:00–13:00 and 21:00–05:00)
  - Correctly treat 12-hour and night-span shifts crossing midnight
  - Define rest/break windows so they are not counted as absent

  **B. Employee Group Policies**
  - Create **employee groups by site, department, and shift type**
  - Apply **group-wise shift rules and punch tolerance**
  - Separate policies for office staff, operators, drivers, and round-the-clock roles

- Time Watch team was requested to **review and confirm feasibility** of these customisations and share a timeline for implementation.

---

## Key Issues Summary

| S.No | Issue | Impact | Proposed Direction |
|------|-------|--------|--------------------|
| 1 | Split shift: 5 AM IN → 1 PM OUT → 9 PM IN → next day 5 AM OUT not linked | IN without OUT; wrong present days | Custom shift configuration with TW team |
| 2 | Leave / Comp Off / Paid Holiday not entered in TW | Comparison gaps with manual records | Site HR to use Leave Management module |
| 3 | Round-the-clock shift handling | Cross-midnight attendance errors | TW configuration for 24-hr shift logic |
| 4 | Random missing OUT punches | Intermittent false absent/half-day | Device check + shift rule correction |
| 5 | No site-wise shift / group policies | One-size-fits-all rules causing mismatches | Request TW customisation for shifts & groups |

---

## Action Items

| S.No | Action | Owner | Target Date | Status |
|------|--------|-------|-------------|--------|
| 1 | Configure **split-shift logic** (05:00 IN → 13:00 OUT → 21:00 IN → 05:00 OUT) in Time Watch | Time Watch Team | | Open |
| 2 | Train **Site HRs on Leave Management** — manual entry of Leaves, Comp Offs, Paid Holidays | Time Watch Team / Internal HR | | Open |
| 3 | Site HRs to **enter Leaves, Comp Offs, PH in TW** wherever applicable | Site HRs | Ongoing | Open |
| 4 | Review and fix **round-the-clock shift configuration** site-wise | Time Watch Team + Site Engineers | | Open |
| 5 | Investigate **random missing OUT punch** cases — device logs + shift mapping | Time Watch Team / Site Engineers | | Open |
| 6 | Share **site-wise shift timing details** (including split & night shifts) with TW for customisation | Site HRs | | Open |
| 7 | Time Watch to confirm **employee group policy customisation** scope and timeline | Time Watch Team | | Open |
| 8 | Continue **Friday weekly review** of Manual vs TW differences | Internal HR | Every Friday | Open |
| 9 | Site HR to **email justification + apply regularization** for unresolved punch gaps | Site HRs | Ongoing | Open |
| 10 | Coordinate follow-up and closure | Neelima Mam | Ongoing | Open |

---

## Decisions Taken

1. Site HRs will **actively use Leave Management in Time Watch** for Leaves, Comp Offs, and Paid Holidays.  
2. Time Watch team will **review split-shift and round-the-clock configuration** based on site inputs.  
3. **Custom shift timings and employee group policies** will be formally requested from Time Watch with site-wise details.  
4. Random missing OUT punch cases will be **tracked site-wise** until root cause is identified.  
5. **Friday weekly review** with Site HRs will continue for difference justification and closure.  

---

## Next Meeting

**Date:** Every Friday (weekly)  
**Agenda:** Site-wise Manual vs Time Watch difference review  

**Follow-up with Time Watch:** Customisation proposal and split-shift configuration — date to be confirmed  

---

## Closing Remarks

Today's meeting with the Time Watch representative provided clarity on **Leave Management manual entry** for Site HRs. However, **core punch logic issues** — particularly split shifts, round-the-clock operations, and random missing OUT punches — remain open and require **system-level customisation**. Site HRs and engineers were requested to share accurate shift patterns so Time Watch can configure site-specific rules and employee group policies accordingly.

---

*End of Minutes*
