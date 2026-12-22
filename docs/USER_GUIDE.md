# User guide

This guide is for team leads, administrators and clinicians using the workbook day to day. No technical knowledge is needed.

> **This is an analysis aid, not your booking system or official waiting-list record.** Compare it with your main system regularly.

## 1. First-time set-up (about 20 minutes)

1. **Save a copy** of `Clinic_Efficiency_Manager.xlsx` to your team's secure shared drive. Give it a clear name, e.g. `Clinic_Efficiency_Manager_SiteA.xlsx`.
2. **Settings sheet**
   * *Service name* and *Organisation*: shown on the dashboard header.
   * *First month of data*: the first month in the Report-month drop-down.
   * *Late cancellation threshold*: a cancellation with less notice than this counts as *late* (default 2 days). A cancellation with no *Date Cancelled* shows *Unknown* and is not counted as late.
   * *Priorities & wait targets*: target weeks from referral to first appointment for each priority.
   * *Team*: every clinician and support worker. These names feed the Clinician and Staff drop-downs.
   * *KPI targets*: review each target and *watch margin* with your service lead. Targets marked *Local choice* have no published source.
3. **Lists sheet**: change clinics / localities, categories, referral sources and reasons to match your service. Don't rename the grey SYSTEM lists.
4. **Delete the EXAMPLE rows** in Referrals, Appointments and Staffing.

## 2. Daily and weekly recording

| When | Where | What |
|---|---|---|
| Referral received | **Referrals** | Referral ID, pseudonymised Patient Ref, referral date, source, category, priority, clinic, age band |
| Appointment booked | **Appointments** | Appt ID, Referral ID, date, clinic, clinician, New/Review, contact mode, slot minutes, Outcome = **Booked** |
| After the appointment | **Appointments** | Change Outcome to Attended / DNA / Cancelled by Patient / Cancelled by Service. For cancellations, add the reason, date cancelled and whether the slot was refilled |
| Discharge or removal | **Discharges** | Referral ID, date, reason, clinical outcome, discharged by |
| Every Monday | **Staffing** | One row per team member for the previous week: contracted hours, leave, sickness, training, other absence, admin/travel, clinics cancelled |

Tips:
* Type only in columns with **teal headers**. Grey columns calculate themselves.
* Start each new record in the **next empty row**. The formulas are already there.
* Drop-downs appear when you click a cell. If Excel rejects a value, pick from the list, or add the value on the Lists sheet first.
* A referral's **Status** updates automatically: *Waiting → Booked → Under Treatment → Discharged*.

## 3. Booking with *Book Next*

*Book Next* lists every patient **not yet booked**, ordered by **target date**. Urgent referrals reach their target sooner, so they rise to the top.

* Red rows are **overdue**: past the target date and still unbooked. Offer them the next available slot.
* Amber rows reach their target within 2 weeks.
* Filter by clinic with the drop-down at the top.
* Once you enter the appointment (Outcome = Booked) on the Appointments sheet, the patient drops off the list.

Good practice that the KPIs will reward:
* Refill cancelled slots from the top of *Book Next* and mark **Slot Refilled? = Yes**.
* Send **two reminders** (SMS or phone), about 3 days and 1 day before, to cut DNAs.
* Hold a short weekly "waiting list huddle" using the Dashboard and Book Next.

## 4. Reading the Dashboard

* Pick the **Report month** and **Clinic / locality** in the yellow boxes at the top right.
* The **Key points** line summarises the month in one sentence.
* Each **tile** shows the value, the target, last month's value and a status:
  * ✔ **On target**, ● **Watch** (within the margin), ✖ **Off target**.
  * **No data** means there was nothing to measure that month. It is not zero and it is not scored. Line charts in Excel draw no point for that month. LibreOffice draws it as zero, so trust the tile.
  * Context-only measures show ▲/▼ change on last month instead.
  * Hover over a tile's title to see its definition.
* **Charts** show the 12 months up to the report month. The "now" charts use the report month's as-at date.
* **Data quality checks** at the bottom flag common recording gaps, such as past appointments still marked *Booked*.

Workforce figures are always team-wide. The clinic filter applies to referrals, appointments and discharges.

## 5. Common questions

**Why is a patient still on the waiting list after being booked?**
Waiting-list rules count everyone who has not yet been *seen*. The clock stops at the first **attended** appointment.

**A patient was removed without being seen. How do I record it?**
Add a Discharges row with the appropriate reason (e.g. *No longer requires service*). This stops their wait clock.

**Can I add more rows?**
Referrals hold 5,000 rows, Appointments 20,000, Discharges 5,000 and Staffing 3,000. For more, a developer can raise `capacity` in `schema/clinic_schema.json` and rebuild. The `clinic-manager upgrade` command carries your data across.

**Can I add my own KPI?**
Yes. See [CONTRIBUTING.md](../CONTRIBUTING.md) → *Adding a KPI*.

**The workbook is slow.**
Set Excel to *Formulas → Calculation Options → Automatic except for Data Tables*, or save and reopen. Performance is best in 64-bit Excel.
