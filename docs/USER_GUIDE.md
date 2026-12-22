# User guide

This guide is for team leads, administrators and clinicians using the workbook day to day. No technical knowledge is needed.

> **This is an analysis aid, not your booking system or official waiting-list record.** Compare it with your main system regularly.

## 1. First-time set-up (about 20 minutes)

1. **Save a copy** of `Clinic_Efficiency_Manager.xlsx` to your team's secure shared drive. Give it a clear name, e.g. `Clinic_Efficiency_Manager_SiteA.xlsx`.
2. **Settings sheet**
   * *Service name* and *Organisation*: shown on the dashboard header.
   * *First month of data*: the first month in the Report-month drop-down.
   * *Late cancellation threshold*: a cancellation with less notice than this counts as *late* (default 2 days). A cancellation with no *Date Cancelled* shows *Unknown* and is not counted as late.
   * *Waiting rules*: **Northern Ireland** (default) or **Referral date only**. See [section 4](#4-waiting-clock-northern-ireland-rules).
   * *Service type*: **Outpatient** (default) or **Therapy (AHP)**. In Therapy the clock stops when treatment starts, not at the first visit.
   * *Priorities & wait targets*: target weeks for each priority, **highest priority first**. Red flag (2 weeks) comes from the Northern Ireland access protocol. Urgent and Routine are a local choice.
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
| Patient cancels a first visit | **Appointments** | Always fill in **Date Cancelled** (the day they told you). Without it the waiting clock cannot move |
| Refused offer or red flag upgrade | **Referrals** | **Clock Date Set By Hand** and **Reason For Hand-Set Clock** (see section 4) |
| Discharged after a missed visit, then accepted back | **Referrals** | **Accepted Back On** (see section 4) |
| Treatment starts (Therapy only) | **Referrals** | **Treatment Started** |
| Discharge or removal | **Discharges** | Referral ID, date, reason, clinical outcome, discharged by |
| Every Monday | **Staffing** | One row per team member for the previous week: contracted hours, leave, sickness, training, other absence, admin/travel, clinics cancelled |

Tips:
* Type only in columns with **teal headers**. Grey columns calculate themselves.
* Start each new record in the **next empty row**. The formulas are already there.
* Drop-downs appear when you click a cell. If Excel rejects a value, pick from the list, or add the value on the Lists sheet first.
* A referral's **Status** updates automatically: *Waiting → Booked → Under Treatment → Discharged*.

## 3. Booking with *Book Next*

*Book Next* lists every patient **not yet booked**. With Northern Ireland rules the order is **priority first, then the oldest clock date**. With *Referral date only* the order is the target date.

* **Set priority**: the priority is missing or not in Settings. These rows go to the top so nobody is lost.
* **Decision needed**: the patient has missed or cancelled a first visit twice. Follow your service's policy. The workbook never discharges anyone.
* Red rows are **overdue**: past the target date and still unbooked. Offer them the next available slot.
* Amber rows reach their target within 2 weeks.
* Filter by clinic with the drop-down at the top.
* Once you enter the appointment (Outcome = Booked) on the Appointments sheet, the patient drops off the list.

Good practice that the KPIs will reward:
* Refill cancelled slots from the top of *Book Next* and mark **Slot Refilled? = Yes**.
* Send **two reminders** (SMS or phone), about 3 days and 1 day before, to cut DNAs.
* Hold a short weekly "waiting list huddle" using the Dashboard and Book Next.

## 4. Waiting clock (Northern Ireland rules)

The clock starts on the **Referral Date**. Some events move it to a later day. The latest event wins. **Current Clock Date** and **Why Clock Moved** on the Referrals sheet show the result.

| What happened | New clock date | What you do |
|---|---|---|
| Patient cancelled a first visit | The day they told you | Fill in *Date Cancelled* on Appointments |
| Patient missed a first visit, or cancelled on the day | The day of the visit | Set the Outcome |
| Your service cancelled | No change | Set the Outcome |
| Patient refused a reasonable offer | The day they refused | Set the clock by hand: *Refused reasonable offer* |
| Patient refused a short-notice offer | No change | Nothing |
| Upgraded to red flag | The day of the upgrade | Change the priority and set the clock by hand: *Upgraded to red flag* |
| Any other priority change | No change | Change the priority. If the patient was red flag, also clear the hand-set date and reason, so the referral date counts again |
| Discharged after missing a visit, then accepted back within four weeks | The day they made contact | Fill in *Accepted Back On*. Leave the old Discharges row |
| Your service agrees to keep the clock | The date you enter | Set the clock by hand: *Clock kept by agreement* |

Good to know:
* **The original wait is never hidden.** *Days Waited* on Referrals and Book Next, the 12-month waiting charts and the tile *52+ weeks from referral* always count from the original referral date.
* **Moves count from the day they happen.** A visit cancelled or missed in July does not change June's figures.
* Four changes do alter earlier months, because the workbook keeps only the latest entry: replacing a hand-set date, changing a priority, *Clock kept by agreement*, and accepting back a patient who was discharged more than once (only the latest gap is left out).
* *Clock kept by agreement* cancels every other move, including *Accepted Back On*. Clock Check says so. If the accepted-back date should count, clear the hand-set date and reason.
* There is one hand-set date per referral. If a second event happens, enter the latest one. *Accepted Back On* is separate, so leave it filled in.
* If a patient is discharged and accepted back twice, enter the latest date. A discharge dated on or before *Accepted Back On* no longer ends the wait. A later one does.
* A visit cancelled or missed on the same day the patient is seen does not move the clock.
* Automatic moves only use appointments typed **New**. The protocol also covers cancelled reviews in therapy. This workbook does not move a waiting clock for those.
* A patient accepted back leaves the list between the discharge and the day they made contact.
* A red flag patient who will be unavailable for up to six weeks, patients suspended for medical reasons, and fixed appointments are **not** worked out here. Follow the protocol.
* To switch all this off: **Settings → Waiting rules → Referral date only**. *Accepted Back On* is then ignored too, so those patients leave the waiting list and Book Next.

The rules come from the [Integrated Elective Access Protocol, October 2026](https://www.health-ni.gov.uk/sites/default/files/2026-11/Integrated%20Elective%20Access%20Protocol%20-%20October%202026.pdf). Section numbers are in [DATA_MODEL.md](DATA_MODEL.md). If this guide and the protocol differ, the protocol is right.

## 5. Reading the Dashboard

* Pick the **Report month** and **Clinic / locality** in the yellow boxes at the top right.
* The **Key points** line summarises the month in one sentence.
* Each **tile** shows the value, the target, last month's value and a status:
  * ✔ **On target**, ● **Watch** (within the margin), ✖ **Off target**.
  * **No data** means there was nothing to measure that month. It is not zero and it is not scored. Line charts in Excel draw no point for that month. LibreOffice draws it as zero, so trust the tile.
  * With Northern Ireland rules, tiles with **clock** in the name count from the current clock date.
  * Context-only measures show ▲/▼ change on last month instead.
  * Hover over a tile's title to see its definition.
* **Charts** show the 12 months up to the report month. The "now" charts use the report month's as-at date.
* **Data quality checks** at the bottom flag common recording gaps, such as past appointments still marked *Booked*.

Workforce figures are always team-wide. The clinic filter applies to referrals, appointments and discharges.

## 6. Common questions

**Why is a patient still on the waiting list after being booked?**
Waiting-list rules count everyone who has not yet been *seen*. The clock stops at the first **attended** appointment (Therapy: when treatment starts).

**A patient was removed without being seen. How do I record it?**
Add a Discharges row with the appropriate reason (e.g. *No longer requires service*). This stops their wait clock.

**Can I add more rows?**
Referrals hold 5,000 rows, Appointments 20,000, Discharges 5,000 and Staffing 3,000. For more, a developer can raise `capacity` in `schema/clinic_schema.json` and rebuild. The `clinic-manager upgrade` command carries your data, Settings and Lists across. It stops, and writes nothing, if a table has more records than the new file has room for.

**I upgraded from an older version. What changed?**
Your records, team, Settings and Lists are copied, and *Red flag* is added to your priorities. Book Next now follows the order of priorities in Settings, so the upgrade puts them in order of target weeks, shortest first. Northern Ireland rules are on, so some waiting figures will differ. *Referral date only* gives the old figures back. The old file is not changed, and the upgrade never writes over a file that already exists. Read the notes it prints: they list rows with no ID, typed formulas (copied as their saved values) and anything it could not copy.

**Can I add my own KPI?**
Yes. See [CONTRIBUTING.md](../CONTRIBUTING.md) → *Adding a KPI*.

**The workbook is slow.**
Set Excel to *Formulas → Calculation Options → Automatic except for Data Tables*, or save and reopen. Performance is best in 64-bit Excel.
