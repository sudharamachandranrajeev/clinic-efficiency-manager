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
   * *Action List checks*: **On** (default) or **Off**. The limits under it can all be changed. A blank limit turns that check off. See [section 5](#5-action-list).
   * *Check referral timers from*: referrals received before this date are not checked for registration, triage and patient-told limits.
   * *Bank holidays*: Northern Ireland dates for 2024 to 2029. Add your own closed days, and new years when they are published.
   * *Real change: months in a row on one side*: how many months count as a real change on the Control Chart (default 7). See [section 7](#7-control-chart).
   * *Priorities & wait targets*: target weeks for each priority, **highest priority first**. Red flag (2 weeks) comes from the Northern Ireland access protocol. Urgent and Routine are a local choice.
   * *Team*: every clinician and support worker. These names feed the Clinician and Staff drop-downs.
   * *KPI targets*: review each target and *watch margin* with your service lead. Targets marked *Local choice* have no published source.
3. **Lists sheet**: change clinics / localities, categories, referral sources and reasons to match your service. Don't rename the grey SYSTEM lists.
4. **Delete the EXAMPLE rows** in Referrals, Appointments and Staffing.

## 2. Daily and weekly recording

| When | Where | What |
|---|---|---|
| Referral received | **Referrals** | Referral ID, pseudonymised Patient Ref, referral date, source, category, priority, clinic, age band |
| Referral registered, triaged, patient told | **Referrals** | **Registered On**, **Triaged On**, **Triage Result**, **Patient Told On** |
| Appointment booked | **Appointments** | Appt ID, Referral ID, date, clinic, clinician, New/Review, contact mode, slot minutes, Outcome = **Booked** |
| After the appointment | **Appointments** | Change Outcome to Attended / DNA / Cancelled by Patient / Cancelled by Service. For cancellations, add the reason, date cancelled and whether the slot was refilled |
| Patient needs a review | **Appointments** | On the visit just finished: **Review Due By** and, if the clinician gives one, **Review Risk** |
| Update sent to a waiting patient | **Referrals** | **Last Update Sent** (type over the old date) |
| List check done | **Referrals** | **Last Checked** and **Check Result** (type over the old ones) |
| Patient cancels a first visit | **Appointments** | Always fill in **Date Cancelled** (the day they told you). Without it the waiting clock cannot move |
| Refused offer or red flag upgrade | **Referrals** | **Clock Date Set By Hand** and **Reason For Hand-Set Clock** (see section 4) |
| Discharged after a missed visit, then accepted back | **Referrals** | **Accepted Back On** (see section 4) |
| Treatment starts (Therapy only) | **Referrals** | **Treatment Started** |
| Discharge or removal | **Discharges** | Referral ID, date, reason, clinical outcome, discharged by |
| Removed after a list check | **Discharges** | **Removed After List Check?** = Yes, then the dates both letters were sent |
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

## 5. Action List

*Action List* shows one line per patient who needs something done, as of today. Work from the top. If a patient has several problems, you see the most serious one and how many others there are.

| Order | Problem | What to do | It clears when you type |
|---|---|---|---|
| 1 | Red flag referral not triaged after 1 working day | Triage now | Triaged On |
| 2 | Review past its date. High risk first, then the longest overdue | See the patient | The visit, with Outcome = Attended |
| 3 | Seen, but no booking, review date or discharge | Decide the next step | Any one of the three |
| 4 | Visit date has passed, still *Booked* | Record the outcome | The Outcome |
| 5 | Triage result is not *Accept*, or the list check says *No longer needed*, but still open | Close the referral | A Discharges row |
| 6 | Triage, registration or patient letter is late | The step that is late | That date |
| 7 | Review due within 6 weeks, not booked | Book the review | The booking |
| 8 | Removed after a list check, a letter is missing | Send the letters | Both letter dates |
| 9 | Waiting 6 months or more with no update for 6 months | Send an update | Last Update Sent |
| 10 | Not checked for 4 weeks | Check the record | Last Checked |
| 11 | Wrong or missing date, or an error | Correct the record | The corrected cell |

Good to know:
* **Problem 11** means the workbook cannot judge the record: the Referral Date is missing, in the future or not a real date, the Discharge Date is in the future, the patient was seen or booked after being discharged, *Accepted Back On* does not fit the discharge, a visit is marked Attended in the future, a visit is booked more than 2 years ahead, a review is due more than 5 years ahead, a review date or risk was typed on a visit with no usable date (for example a cancelled visit with no *Date Cancelled*), or a cell holds an error such as `#N/A`. Look at these early, because they can hide a more serious problem. The line above the list says how many there are. To see them, pick this problem in the filter.
* **Expect a long list at first.** Patients who have been seen but have no next step were not shown anywhere before. This is a one-off tidy-up.
* A review is overdue from the day **after** Review Due By. It stays overdue until the patient is seen, even if a visit is booked. *Next booking* shows the earliest visit booked from today on.
* The date on the **latest** visit counts. For a cancelled visit, the day it was cancelled is what counts, so fill in *Date Cancelled*. If the patient is seen again and no new date is typed, the old date no longer counts and they move to *Decide the next step*.
* A missed or cancelled review keeps its date. If the clinician sets a new one, type it on the missed visit's row.
* **Review Risk** is always the clinician's decision. The workbook never works it out, never closes a referral and never sends a letter.
* Working days leave out weekends and the bank holidays in Settings.
* Type the review date on the visit that has happened. A date typed on a visit still marked *Booked* is not used, and the dashboard's data checks count it.
* Limits must be numbers. If a limit holds words, or is below 0 or over 366, the standard limit is used. A bank holiday that is not a date is left out. Both show a warning at the top of the sheet. To turn a check off, leave its limit blank.
* Therapy: a patient who was assessed but has not started treatment still needs a next step, so they are listed too.
* With *Waiting rules* set to *Referral date only*, *Accepted Back On* is ignored, so those patients count as discharged and leave this list too. If they are booked or seen again, they show as problem 11.
* A registration, triage, letter, update or list-check date before the referral, or in the future, is ignored. The dashboard's data checks count these.
* Someone with a visit booked is not asked for an update. A list check can be a look at the record; it does not have to be a call.
* The list shows 100 patients and says how many more there are. The counts at the top cover everyone.
* A patient with no clinic typed shows only when the clinic filter is *All*. The line above the list says how many there are.
* A referral with no Referral ID is left out everywhere. The dashboard's data checks count these.
* The limits come from the access protocol (2.3.1, 2.3.4, 2.3.5, 2.6.3 and 1.8.3). The six-month update is a [NI Ombudsman recommendation](https://www.nipso.org.uk/sites/default/files/2026-03/NIPSO%20Healthcare%20Waiting%20List%20Communications%20Follow%20Up%20Report%20March%202026_0.pdf). The 4-week check and the 1-day red flag limit are our reading, because the protocol gives no exact figure.

## 6. Reading the Dashboard

* Pick the **Report month** and **Clinic / locality** in the yellow boxes at the top right.
* The **Key points** line summarises the month in one sentence.
* Each **tile** shows the value, the target, last month's value and a status:
  * ✔ **On target**, ● **Watch** (within the margin), ✖ **Off target**.
  * **No data** means there was nothing to measure that month. It is not zero and it is not scored. Line charts in Excel draw no point for that month. LibreOffice draws it as zero, so trust the tile.
  * With Northern Ireland rules, tiles with **clock** in the name count from the current clock date.
  * Context-only measures show ▲/▼ change on last month instead.
  * **Typical & longest waits**: the *median* is the middle patient, so half wait less and half wait more. *95 in 100* is the wait that 95 of every 100 patients fall within. Averages can hide a few very long waits. These two do not.
  * **Too few** means fewer than 20 patients. With so few, "95 in 100" would only repeat the longest wait.
  * Tiles marked **Today** always show today, whatever report month you pick. Their dates are typed over as you work, so past months cannot be rebuilt.
  * Hover over a tile's title to see its definition.
* **Charts** show the 12 months up to the report month. The "now" charts use the report month's as-at date.
* **Data quality checks** at the bottom flag common recording gaps, such as past appointments still marked *Booked*.

Workforce figures are always team-wide. The clinic filter applies to referrals, appointments and discharges.

## 7. Control Chart

Every figure goes up and down from month to month by chance. The *Control Chart* sheet tells you whether a figure has **really changed**.

1. Pick a **measure** and a **clinic** in the yellow boxes.
2. Read the answer at the top.
3. Look at the chart to see when it happened.

| It says | It means |
|---|---|
| **No real change** | The figure is moving as usual. This does not mean the figure is good |
| **Real change, for the better** or **for the worse** | The latest month shows at least one of the four signs below |
| **Too early to say** | There are fewer than 15 months of figures. The chart shows the median and no limits |
| **Will usually meet it** (target) | Even a poor month should be within target, if nothing changes |
| **Will usually miss it** (target) | Even a good month should be outside target. Something has to change to reach it |
| **Hit or miss by chance** (target) | The target is inside the usual range, so some months meet it and some do not |

The four signs of real change:
* a month outside the usual range (the dashed lines)
* 7 or more months in a row on one side of the middle line (you can change the 7 in Settings)
* six months in a row rising, or six falling
* two of three months close to the same edge of the usual range.

Good to know:
* It uses up to 24 months that have ended. The current month is left out until it ends.
* The chart ends at the **Report month** picked on the Dashboard. To see the newest months, pick the latest month there.
* If signs point both ways, the one for the worse decides. For example, a wait that is falling but still above its average for 7 months.
* A clinic's counts (referrals, new patients, change in the list) start at that clinic's first referral. A new clinic says *Too early to say* until it has 15 months.
* If a record holds an error such as `#N/A`, that month is left out and *Please note* says so.
* The newest month can still move while records are being finished.
* ▲ marks an unusual month that is better, ◆ one that is worse, ■ one that is neither.
* The **waiting list** is judged on how much it changes each month. Its size drifts by nature, so its size would raise false alarms.
* **Average wait** and **within target** for patients still waiting carry over from month to month, so read their signs with care.
* A bad month stays in the limits. Nothing is taken out for you.
* Even with no real change, about 2 months in 100 show a sign. With many measures, expect one now and then.
* The method is an XmR chart, as in NHS England's [Making Data Count](https://www.england.nhs.uk/publication/making-data-count/). The limits are the average ± 2.66 × the average change between months ([Mohammed and others, 2008](https://elft.nhs.uk/sites/default/files/import-news/Mohammed-et-al-2008-Plotting-basic-control-charts.pdf)).

## 8. Common questions

**Why is a patient still on the waiting list after being booked?**
Waiting-list rules count everyone who has not yet been *seen*. The clock stops at the first **attended** appointment (Therapy: when treatment starts).

**A patient was removed without being seen. How do I record it?**
Add a Discharges row with the appropriate reason (e.g. *No longer requires service*). This stops their wait clock.

**Can I add more rows?**
Referrals hold 5,000 rows, Appointments 20,000, Discharges 5,000 and Staffing 3,000. For more, a developer can raise `capacity` in `schema/clinic_schema.json` and rebuild. The `clinic-manager upgrade` command carries your data, Settings and Lists across. It stops, and writes nothing, if a table has more records than the new file has room for.

**I upgraded from an older version. What changed?**
Your records, team, Settings and Lists are copied, and *Red flag* is added to your priorities. Book Next now follows the order of priorities in Settings, so the upgrade puts them in order of target weeks, shortest first. Northern Ireland rules are on, so some waiting figures will differ. *Referral date only* gives the old figures back. The old file is not changed, and the upgrade never writes over a file that already exists. Triage, registration and patient-told limits apply only to referrals received from the day you upgrade, so older ones do not flood the Action List. Read the notes it prints: they list rows with no ID, typed formulas (copied as their saved values) and anything it could not copy.

**Can I add my own KPI?**
Yes. See [CONTRIBUTING.md](../CONTRIBUTING.md) → *Adding a KPI*.

**The workbook is slow.**
Set Excel to *Formulas → Calculation Options → Automatic except for Data Tables*, or save and reopen. Performance is best in 64-bit Excel.
