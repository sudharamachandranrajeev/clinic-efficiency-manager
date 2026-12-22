"""Declarative definition of each stand-alone tracker.

Expression placeholders (resolved by engine.py):
  @key   whole column of the primary table, e.g. @outcome -> dc_outcome
  {F}    1/0 flag column: row matches the dashboard filters
  {FP}   same, but for the PRIOR year (drives the "vs last year" arrows)
  {MM}   month criteria pair "month_no_col, month_cell," (empty on total rows)
  {M}    month start date cell (Feed sheet only)
Row formulas in table columns use [key] for a cell on the same row.
Input column ORDER is the paste contract: only ever add new input columns at the end.
"""
from __future__ import annotations

LOCATIONS = ["North Clinic", "South Clinic", "Central Clinic", "East Clinic", "Home Visit"]
STAFF = ["Clinician A", "Clinician B", "Clinician C", "Clinician D", "Admin 1", "Admin 2"]
YES_NO = ["Yes", "No"]
APPT_TYPES = ["New", "Review"]

STATUS_OPEN = {"Open": "watch", "Done": "good", "Actioned": "good", "Resolved": "good", "Closed": "info",
               "Filled": "good", "Active": "watch", "Booked": "good", "Offered": "info"}


def col(key, header, typ="text", width=14, *, list=None, calc=None, fmt=None, help=None, hidden=False):
    d = {"key": key, "header": header, "type": typ, "width": width}
    if list:
        d["list"] = list
    if calc:
        d["calc"] = True
        d["formula"] = calc
    if fmt:
        d["fmt"] = fmt
    if help:
        d["help"] = help
    if hidden:
        d["hidden"] = True
    return d


def kpi(label, icon, expr, fmt="n", good=None):
    return {"label": label, "icon": icon, "expr": expr, "fmt": fmt, "good": good}


def feed(header, expr, fmt="n", better=None, agg="sum"):
    return {"header": header, "expr": expr, "fmt": fmt, "better": better, "agg": agg}


# ------------------------------------------------------------------ 1. DISCHARGES
DISCHARGE = {
    "key": "discharge", "title": "Patient Discharge Tracker", "short": "Discharges", "noun": "discharges",
    "file": "Discharge_Tracker", "prefix": "dc",
    "subtitle": "Every discharge, why, the outcome, and whether the GP letter and follow-up are done.",
    "lists": {
        "locations": LOCATIONS, "staff": STAFF, "yes_no": YES_NO,
        "dis_reasons": ["Treatment complete", "Self-managing", "Did not attend / disengaged", "Declined treatment",
                        "Moved away", "Transferred to other service", "Deceased", "Other"],
        "dis_outcomes": ["Resolved", "Improved", "No change", "Not assessed"],
    },
    "settings": [],
    "tables": [{
        "name": "Log", "table_name": "tblDischarge", "capacity": 3000, "primary": True,
        "columns": [
            col("id", "Discharge ID", width=13, help="Your own reference, e.g. DIS-0001. Must be filled for the row to count."),
            col("patient", "Patient Ref", width=12, help="Pseudonymised reference only. No names or national health ID numbers."),
            col("ref_date", "Referral Date", "date", 12),
            col("date", "Discharge Date", "date", 12, help="Date the patient was discharged."),
            col("location", "Clinic / Locality", "list", 22, list="locations"),
            col("clinician", "Clinician", "list", 15, list="staff"),
            col("reason", "Discharge Reason", "list", 26, list="dis_reasons"),
            col("outcome", "Outcome", "list", 13, list="dis_outcomes"),
            col("gp_letter", "GP Letter Sent?", "list", 10, list="yes_no"),
            col("pt_informed", "Patient Informed?", "list", 10, list="yes_no"),
            col("followup", "Follow-up Needed?", "list", 10, list="yes_no"),
            col("followup_date", "Follow-up Due", "date", 12),
            col("fu_done", "Follow-up Done?", "list", 10, list="yes_no"),
            col("notes", "Notes", width=26),
            col("days_in_service", "Days in Service", "int", 10, fmt="0",
                calc='IF(OR([ref_date]="",[date]=""),"",[date]-[ref_date])'),
            col("letter_out", "Letter Outstanding?", width=11,
                calc='IF([id]="","",IF([gp_letter]="Yes","No","Yes"))'),
            col("fu_overdue", "Follow-up Overdue?", width=11,
                calc='IF([id]="","",IF(AND([followup]="Yes",[fu_done]<>"Yes",[followup_date]<>"",[followup_date]<TODAY()),"Yes","No"))'),
        ],
        "colour": {"outcome": {"Resolved": "good", "Improved": "good", "No change": "watch"},
                   "letter_out": {"Yes": "bad"}, "fu_overdue": {"Yes": "bad"}},
    }],
    "filters": [("location", "Clinic"), ("clinician", "Clinician"), ("reason", "Reason"), ("outcome", "Outcome")],
    "kpis": [
        kpi("Total discharges", "🏁", "COUNTIFS({F},1)"),
        kpi("Avg days in service", "⏱", "IFERROR(AVERAGEIFS(@days_in_service,{F},1),0)", "dec", "down"),
        kpi("Resolved or improved", "✅", 'IFERROR((COUNTIFS({F},1,@outcome,"Resolved")+COUNTIFS({F},1,@outcome,"Improved"))/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("GP letter sent", "✉", 'IFERROR(COUNTIFS({F},1,@gp_letter,"Yes")/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("Patient informed", "🗣", 'IFERROR(COUNTIFS({F},1,@pt_informed,"Yes")/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("Follow-ups overdue", "⚠", 'COUNTIFS({F},1,@fu_overdue,"Yes")', "n", "down"),
    ],
    "tiles": [("GP letters outstanding", 'COUNTIFS({F},1,@letter_out,"Yes")', "red"),
              ("Follow-ups overdue", 'COUNTIFS({F},1,@fu_overdue,"Yes")', "amber"),
              ("Resolved / improved", 'COUNTIFS({F},1,@outcome,"Resolved")+COUNTIFS({F},1,@outcome,"Improved")', "green")],
    "quick": [("All discharges logged", "COUNT(@date)"), ("GP letters outstanding (all)", 'COUNTIFS(@letter_out,"Yes")'),
              ("Follow-ups overdue (all)", 'COUNTIFS(@fu_overdue,"Yes")'), ("Avg days in service (all)", "IFERROR(AVERAGE(@days_in_service),0)")],
    "trend": [("Discharges", "COUNTIFS({MM}{F},1)"),
              ("Resolved / improved", 'COUNTIFS({MM}{F},1,@outcome,"Resolved")+COUNTIFS({MM}{F},1,@outcome,"Improved")')],
    "donut": ("Discharge reasons", "reason"), "bar": ("Outcome", "outcome"),
    "top": ("Top clinics by discharges", "location"), "heat": ("Discharges by weekday", "location"),
    "summary": [("Avg days", "IFERROR(AVERAGEIFS(@days_in_service,{MM}{F},1),0)", "0.0"),
                ("Improved %", 'IFERROR((COUNTIFS({MM}{F},1,@outcome,"Resolved")+COUNTIFS({MM}{F},1,@outcome,"Improved"))/COUNTIFS({MM}{F},1),0)', "0%"),
                ("GP letter %", 'IFERROR(COUNTIFS({MM}{F},1,@gp_letter,"Yes")/COUNTIFS({MM}{F},1),0)', "0%"),
                ("Letters out", 'COUNTIFS({MM}{F},1,@letter_out,"Yes")', "0"),
                ("Overdue f/u", 'COUNTIFS({MM}{F},1,@fu_overdue,"Yes")', "0")],
    "insights": [],
    "feed": [feed("Discharges", "COUNTIFS(@mstart,{M})", "n", None, "sum"),
             feed("Avg days in service", "IFERROR(AVERAGEIFS(@days_in_service,@mstart,{M}),\"\")", "0.0", "down", "avg"),
             feed("Resolved or improved %", 'IFERROR((COUNTIFS(@mstart,{M},@outcome,"Resolved")+COUNTIFS(@mstart,{M},@outcome,"Improved"))/COUNTIFS(@mstart,{M}),"")', "0%", "up", "avg"),
             feed("GP letter sent %", 'IFERROR(COUNTIFS(@mstart,{M},@gp_letter,"Yes")/COUNTIFS(@mstart,{M}),"")', "0%", "up", "avg"),
             feed("Letters outstanding", 'COUNTIFS(@mstart,{M},@letter_out,"Yes")', "n", "down", "sum")],
}

# ------------------------------------------------------------------ 2. WORKQUEUE
WORKQUEUE = {
    "key": "workqueue", "title": "Workqueue Monitoring Tracker", "short": "Workqueue", "noun": "workqueue issues",
    "file": "Workqueue_Tracker", "prefix": "wq",
    "subtitle": "Duplicate referrals (merged or closed) and duplicated waiting list entries found and cleaned.",
    "lists": {
        "locations": LOCATIONS, "staff": STAFF,
        "sources": ["GP", "Hospital", "Self-referral", "District Nursing", "Care Home", "Other"],
        "wq_issues": ["Duplicate referral", "Duplicate waiting list entry", "Referral on wrong list", "Other"],
        "wq_actions": ["Merged", "Closed", "Removed from list", "Escalated", "No action needed"],
        "wq_status": ["Open", "Done"],
    },
    "settings": [("stale_days", "Flag open items older than (days)", 7, "Open items older than this show in the red tile.")],
    "tables": [{
        "name": "Log", "table_name": "tblWorkqueue", "capacity": 3000, "primary": True,
        "columns": [
            col("id", "Log ID", width=11, help="Your own reference, e.g. WQ-0001."),
            col("date", "Date Found", "date", 12),
            col("patient", "Patient Ref", width=12, help="Pseudonymised reference only."),
            col("issue", "Issue Type", "list", 26, list="wq_issues"),
            col("orig_ref", "Original Referral ID", width=14),
            col("dup_ref", "Duplicate Referral ID", width=14),
            col("source", "Referral Source", "list", 16, list="sources"),
            col("location", "Clinic / Locality", "list", 22, list="locations"),
            col("action", "Action Taken", "list", 16, list="wq_actions"),
            col("actioned_by", "Actioned By", "list", 15, list="staff"),
            col("action_date", "Date Actioned", "date", 12),
            col("status", "Status", "list", 9, list="wq_status"),
            col("notes", "Notes", width=26),
            col("days_to_action", "Days to Action", "int", 10, fmt="0",
                calc='IF(OR([date]="",[action_date]=""),"",[action_date]-[date])'),
            col("open_days", "Days Open", "int", 9, fmt="0",
                calc='IF([id]="","",IF([status]="Open",TODAY()-[date],""))'),
        ],
        "colour": {"status": {"Open": "watch", "Done": "good"}},
    }],
    "filters": [("issue", "Issue type"), ("source", "Source"), ("location", "Clinic"), ("actioned_by", "Actioned by")],
    "kpis": [
        kpi("Issues found", "🔎", "COUNTIFS({F},1)"),
        kpi("Duplicates merged", "🔗", 'COUNTIFS({F},1,@action,"Merged")', "n", "up"),
        kpi("Duplicates closed", "🗑", 'COUNTIFS({F},1,@action,"Closed")', "n", "up"),
        kpi("Dup. waiting list entries", "📋", 'COUNTIFS({F},1,@issue,"Duplicate waiting list entry")'),
        kpi("Still open", "⏳", 'COUNTIFS({F},1,@status,"Open")', "n", "down"),
        kpi("Avg days to action", "⏱", "IFERROR(AVERAGEIFS(@days_to_action,{F},1),0)", "dec", "down"),
    ],
    "tiles": [("Open", 'COUNTIFS({F},1,@status,"Open")', "amber"),
              ("Open longer than limit", 'COUNTIFS({F},1,@status,"Open",@open_days,">"&set_stale_days)', "red"),
              ("Done", 'COUNTIFS({F},1,@status,"Done")', "green")],
    "quick": [("All issues logged", "COUNT(@date)"), ("Open now (all)", 'COUNTIFS(@status,"Open")'),
              ("Merged (all)", 'COUNTIFS(@action,"Merged")'), ("Closed (all)", 'COUNTIFS(@action,"Closed")')],
    "trend": [("Issues found", "COUNTIFS({MM}{F},1)"), ("Done", 'COUNTIFS({MM}{F},1,@status,"Done")')],
    "donut": ("Issue types", "issue"), "bar": ("Where duplicates come from", "source"),
    "top": ("Top clinics by issues", "location"), "heat": ("Issues found by weekday", "source"),
    "summary": [("Merged", 'COUNTIFS({MM}{F},1,@action,"Merged")', "0"), ("Closed", 'COUNTIFS({MM}{F},1,@action,"Closed")', "0"),
                ("Dup. WL", 'COUNTIFS({MM}{F},1,@issue,"Duplicate waiting list entry")', "0"),
                ("Open", 'COUNTIFS({MM}{F},1,@status,"Open")', "0"),
                ("Avg days", "IFERROR(AVERAGEIFS(@days_to_action,{MM}{F},1),0)", "0.0")],
    "insights": [],
    "feed": [feed("Issues found", "COUNTIFS(@mstart,{M})", "n", None, "sum"),
             feed("Duplicates merged", 'COUNTIFS(@mstart,{M},@action,"Merged")', "n", None, "sum"),
             feed("Duplicates closed", 'COUNTIFS(@mstart,{M},@action,"Closed")', "n", None, "sum"),
             feed("Dup. waiting list entries", 'COUNTIFS(@mstart,{M},@issue,"Duplicate waiting list entry")', "n", None, "sum"),
             feed("Avg days to action", 'IFERROR(AVERAGEIFS(@days_to_action,@mstart,{M}),"")', "0.0", "down", "avg")],
}

# ------------------------------------------------------------------ 3. PATIENT REQUESTS
REQUESTS = {
    "key": "requests", "title": "Patient Requested Actions Log", "short": "Patient Requests", "noun": "patient requests",
    "file": "Patient_Requests_Log", "prefix": "pr",
    "subtitle": "What patients asked for, what advice was given and what was done. Your record if a claim is made later.",
    "lists": {
        "staff": STAFF, "yes_no": YES_NO,
        "pr_methods": ["Phone", "Letter", "Email", "In person", "Via carer / family", "Via GP", "Text / voicemail"],
        "pr_requests": ["Remove from waiting list", "Delay / defer appointment", "Change appointment", "Cancel appointment",
                        "No phone contact", "Contact via carer only", "Interpreter needed", "Home visit request",
                        "Declined treatment", "Other"],
        "pr_status": ["Open", "Actioned", "Closed"],
    },
    "settings": [("target_days", "Action target (days)", 2, "Requests actioned within this many days count as on time."),
                 ("overdue_days", "Overdue after (days)", 5, "Open requests older than this show as overdue.")],
    "tables": [{
        "name": "Log", "table_name": "tblRequests", "capacity": 3000, "primary": True,
        "columns": [
            col("id", "Log ID", width=11, help="Your own reference, e.g. PR-0001."),
            col("date", "Date of Request", "date", 12),
            col("time", "Time", width=8),
            col("patient", "Patient Ref", width=12, help="Pseudonymised reference only."),
            col("method", "How Request Was Made", "list", 18, list="pr_methods"),
            col("request", "Request Type", "list", 24, list="pr_requests"),
            col("detail", "What Was Asked (patient's words)", width=34, help="Record what the patient actually said, as near word for word as you can."),
            col("advice", "Advice Given", width=30, help="What you told the patient, including risks of the request."),
            col("understood", "Patient Understood?", "list", 11, list="yes_no"),
            col("action", "Action Taken", width=28),
            col("action_date", "Date Actioned", "date", 12),
            col("recorded_by", "Recorded By", "list", 15, list="staff"),
            col("witness", "Second Staff / Witness", "list", 15, list="staff"),
            col("followup", "Follow-up Needed?", "list", 10, list="yes_no"),
            col("fu_done", "Follow-up Done?", "list", 10, list="yes_no"),
            col("status", "Status", "list", 10, list="pr_status"),
            col("notes", "Notes", width=24),
            col("days_to_action", "Days to Action", "int", 10, fmt="0",
                calc='IF(OR([date]="",[action_date]=""),"",[action_date]-[date])'),
            col("advice_ok", "Advice Documented?", width=11,
                calc='IF([id]="","",IF(AND([advice]<>"",[understood]="Yes"),"Yes","No"))'),
            col("overdue", "Overdue?", width=9,
                calc='IF([id]="","",IF(AND([status]="Open",TODAY()-[date]>set_overdue_days),"Yes","No"))'),
        ],
        "colour": {"status": {"Open": "watch", "Actioned": "good", "Closed": "info"}, "overdue": {"Yes": "bad"},
                   "advice_ok": {"No": "bad"}},
    }],
    "filters": [("request", "Request"), ("method", "Method"), ("recorded_by", "Recorded by"), ("status", "Status")],
    "kpis": [
        kpi("Requests logged", "📝", "COUNTIFS({F},1)"),
        kpi("Still open", "⏳", 'COUNTIFS({F},1,@status,"Open")', "n", "down"),
        kpi("Actioned on time", "🎯", 'IFERROR(COUNTIFS({F},1,@days_to_action,"<="&set_target_days)/COUNTIFS({F},1,@action_date,">0"),0)', "pct", "up"),
        kpi("Advice documented", "📑", 'IFERROR(COUNTIFS({F},1,@advice_ok,"Yes")/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("Witnessed / 2nd staff", "👥", 'IFERROR(COUNTIFS({F},1,@witness,"?*")/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("Overdue requests", "⚠", 'COUNTIFS({F},1,@overdue,"Yes")', "n", "down"),
    ],
    "tiles": [("Open", 'COUNTIFS({F},1,@status,"Open")', "amber"),
              ("Overdue", 'COUNTIFS({F},1,@overdue,"Yes")', "red"),
              ("Fully documented", 'COUNTIFS({F},1,@advice_ok,"Yes")', "green")],
    "quick": [("All requests logged", "COUNT(@date)"), ("Open now (all)", 'COUNTIFS(@status,"Open")'),
              ("Overdue (all)", 'COUNTIFS(@overdue,"Yes")'), ("Missing advice record (all)", 'COUNTIFS(@advice_ok,"No")')],
    "trend": [("Requests", "COUNTIFS({MM}{F},1)"), ("Actioned / closed", 'COUNTIFS({MM}{F},1,@status,"Actioned")+COUNTIFS({MM}{F},1,@status,"Closed")')],
    "donut": ("Request types", "request"), "bar": ("How requests arrive", "method"),
    "top": ("Top staff recording requests", "recorded_by"), "heat": ("Requests by weekday", "request"),
    "summary": [("Open", 'COUNTIFS({MM}{F},1,@status,"Open")', "0"),
                ("On time %", 'IFERROR(COUNTIFS({MM}{F},1,@days_to_action,"<="&set_target_days)/COUNTIFS({MM}{F},1,@action_date,">0"),0)', "0%"),
                ("Advice %", 'IFERROR(COUNTIFS({MM}{F},1,@advice_ok,"Yes")/COUNTIFS({MM}{F},1),0)', "0%"),
                ("Witness %", 'IFERROR(COUNTIFS({MM}{F},1,@witness,"?*")/COUNTIFS({MM}{F},1),0)', "0%"),
                ("Avg days", "IFERROR(AVERAGEIFS(@days_to_action,{MM}{F},1),0)", "0.0")],
    "insights": [],
    "feed": [feed("Requests logged", "COUNTIFS(@mstart,{M})", "n", None, "sum"),
             feed("Actioned on time %", 'IFERROR(COUNTIFS(@mstart,{M},@days_to_action,"<="&set_target_days)/COUNTIFS(@mstart,{M},@action_date,">0"),"")', "0%", "up", "avg"),
             feed("Advice documented %", 'IFERROR(COUNTIFS(@mstart,{M},@advice_ok,"Yes")/COUNTIFS(@mstart,{M}),"")', "0%", "up", "avg"),
             feed("Witnessed %", 'IFERROR(COUNTIFS(@mstart,{M},@witness,"?*")/COUNTIFS(@mstart,{M}),"")', "0%", "up", "avg"),
             feed("Avg days to action", 'IFERROR(AVERAGEIFS(@days_to_action,@mstart,{M}),"")', "0.0", "down", "avg")],
}

# ------------------------------------------------------------------ 4. INCOMPLETE MESSAGES
MESSAGES = {
    "key": "messages", "title": "Incomplete Messages Tracker", "short": "Messages", "noun": "incomplete messages",
    "file": "Incomplete_Messages_Tracker", "prefix": "ms",
    "subtitle": "Messages and information left by patients that are incomplete, and whether they were traced and resolved.",
    "lists": {
        "staff": STAFF,
        "ms_via": ["Voicemail", "Answerphone", "Email", "Letter", "Text", "Reception / walk-in", "Other team"],
        "ms_issue": ["Cut off / no content", "No name given", "No contact number", "Unclear request", "Wrong service", "Other"],
        "ms_status": ["Open", "Resolved", "Unable to trace", "Closed - no response"],
    },
    "settings": [("stale_days", "Flag open messages older than (days)", 5, "Open messages older than this show in the red tile.")],
    "tables": [{
        "name": "Log", "table_name": "tblMessages", "capacity": 3000, "primary": True,
        "columns": [
            col("id", "Msg ID", width=11, help="Your own reference, e.g. MSG-0001."),
            col("date", "Date Received", "date", 12),
            col("patient", "Patient Ref (if known)", width=13, help="Pseudonymised reference only. Leave blank if unknown."),
            col("via", "Received Via", "list", 18, list="ms_via"),
            col("issue", "What Was Missing", "list", 20, list="ms_issue"),
            col("detail", "What Was Left (no clinical detail)", width=30),
            col("attempts", "Call-back Attempts", "int", 10),
            col("last_attempt", "Last Attempt", "date", 12),
            col("status", "Status", "list", 18, list="ms_status"),
            col("resolved_date", "Date Resolved / Closed", "date", 13),
            col("handler", "Handled By", "list", 15, list="staff"),
            col("notes", "Notes", width=26),
            col("days_open", "Days Open", "int", 9, fmt="0",
                calc='IF([id]="","",IF([resolved_date]<>"",[resolved_date]-[date],TODAY()-[date]))'),
            col("closed", "Closed?", width=8, calc='IF([id]="","",IF([status]="Open","No","Yes"))'),
            col("stale", "Stale?", width=8,
                calc='IF([id]="","",IF(AND([status]="Open",TODAY()-[date]>set_stale_days),"Yes","No"))'),
        ],
        "colour": {"status": {"Open": "watch", "Resolved": "good", "Unable to trace": "bad", "Closed - no response": "info"},
                   "stale": {"Yes": "bad"}},
    }],
    "filters": [("via", "Received via"), ("issue", "Missing"), ("status", "Status"), ("handler", "Handled by")],
    "kpis": [
        kpi("Messages logged", "📨", "COUNTIFS({F},1)"),
        kpi("Still open", "⏳", 'COUNTIFS({F},1,@status,"Open")', "n", "down"),
        kpi("Resolved", "✅", 'IFERROR(COUNTIFS({F},1,@status,"Resolved")/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("Unable to trace", "❓", 'COUNTIFS({F},1,@status,"Unable to trace")', "n", "down"),
        kpi("Avg days to close", "⏱", 'IFERROR(AVERAGEIFS(@days_open,{F},1,@closed,"Yes"),0)', "dec", "down"),
        kpi("Avg call-back attempts", "📞", "IFERROR(AVERAGEIFS(@attempts,{F},1),0)", "dec"),
    ],
    "tiles": [("Open", 'COUNTIFS({F},1,@status,"Open")', "amber"),
              ("Open longer than limit", 'COUNTIFS({F},1,@stale,"Yes")', "red"),
              ("Resolved", 'COUNTIFS({F},1,@status,"Resolved")', "green")],
    "quick": [("All messages logged", "COUNT(@date)"), ("Open now (all)", 'COUNTIFS(@status,"Open")'),
              ("Unable to trace (all)", 'COUNTIFS(@status,"Unable to trace")'), ("Stale (all)", 'COUNTIFS(@stale,"Yes")')],
    "trend": [("Messages", "COUNTIFS({MM}{F},1)"), ("Resolved", 'COUNTIFS({MM}{F},1,@status,"Resolved")')],
    "donut": ("What was missing", "issue"), "bar": ("How messages arrive", "via"),
    "top": ("Handled by", "handler"), "heat": ("Messages by weekday", "via"),
    "summary": [("Open", 'COUNTIFS({MM}{F},1,@status,"Open")', "0"),
                ("Resolved %", 'IFERROR(COUNTIFS({MM}{F},1,@status,"Resolved")/COUNTIFS({MM}{F},1),0)', "0%"),
                ("No trace", 'COUNTIFS({MM}{F},1,@status,"Unable to trace")', "0"),
                ("Avg days", 'IFERROR(AVERAGEIFS(@days_open,{MM}{F},1,@closed,"Yes"),0)', "0.0"),
                ("Avg tries", "IFERROR(AVERAGEIFS(@attempts,{MM}{F},1),0)", "0.0")],
    "insights": [],
    "feed": [feed("Messages logged", "COUNTIFS(@mstart,{M})", "n", None, "sum"),
             feed("Messages resolved", 'COUNTIFS(@mstart,{M},@status,"Resolved")', "n", "up", "sum"),
             feed("Resolved %", 'IFERROR(COUNTIFS(@mstart,{M},@status,"Resolved")/COUNTIFS(@mstart,{M}),"")', "0%", "up", "avg"),
             feed("Unable to trace", 'COUNTIFS(@mstart,{M},@status,"Unable to trace")', "n", "down", "sum"),
             feed("Avg days to close", 'IFERROR(AVERAGEIFS(@days_open,@mstart,{M},@closed,"Yes"),"")', "0.0", "down", "avg")],
}

# ------------------------------------------------------------------ 5. CANCELLATIONS + RESERVE LIST
CANCELLATIONS = {
    "key": "cancellations", "title": "Cancellation Fill Tracker", "short": "Cancellations", "noun": "cancelled slots",
    "file": "Cancellation_Fill_Tracker", "prefix": "cx",
    "subtitle": "Cancelled slots, who filled them, and the reserve list of patients who like short-notice appointments.",
    "lists": {
        "locations": LOCATIONS, "staff": STAFF, "yes_no": YES_NO, "appt_types": APPT_TYPES,
        "rs_locations": LOCATIONS + ["Any"], "rs_types": APPT_TYPES + ["Any"],
        "rs_avail": ["Mornings", "Afternoons", "Any time"],
        "cx_reasons": ["Patient cancelled", "Patient unwell", "Clinician sick", "Clinician leave", "Clinic closed", "Transport", "Other"],
        "cx_status": ["Open", "Filled", "Not filled - expired", "Not offered"],
        "rs_status": ["Active", "Offered", "Booked", "Declined", "Removed"],
    },
    "settings": [("late_days", "Late cancellation if notice under (days)", 2, "Used for the 'late cancellations' count.")],
    "tables": [
        {
            "name": "Cancellations", "table_name": "tblCancellations", "capacity": 3000, "primary": True,
            "columns": [
                col("id", "Slot ID", width=11, help="Your own reference, e.g. CX-0001."),
                col("cancel_date", "Date Cancelled", "date", 12),
                col("date", "Appt Date", "date", 12, help="Date of the slot that became free."),
                col("time", "Time", width=8),
                col("location", "Clinic / Locality", "list", 22, list="locations"),
                col("clinician", "Clinician", "list", 15, list="staff"),
                col("type", "Slot Type", "list", 9, list="appt_types"),
                col("mins", "Slot (mins)", "int", 9),
                col("reason", "Cancel Reason", "list", 18, list="cx_reasons"),
                col("status", "Fill Status", "list", 18, list="cx_status"),
                col("filled_by", "Filled By (Reserve Ref)", width=14),
                col("filled_date", "Date Filled", "date", 12),
                col("notes", "Notes", width=24),
                col("notice", "Notice (days)", "int", 9, fmt="0", calc='IF(OR([cancel_date]="",[date]=""),"",[date]-[cancel_date])'),
                col("late", "Late Cancel?", width=9, calc='IF([id]="","",IF([notice]="","Unknown",IF([notice]<set_late_days,"Yes","No")))',
                    help="'Unknown' = a date is missing. Not counted as late."),
                col("mins_lost", "Mins Lost", "int", 9, fmt="0", calc='IF([id]="","",IF([status]="Filled",0,[mins]))'),
                col("matches", "Reserve Matches", "int", 10, fmt="0",
                    calc='IF(OR([id]="",[status]<>"Open"),"",'
                         'COUNTIFS(rs_status,"Active",rs_location,[location],rs_type,[type])+COUNTIFS(rs_status,"Active",rs_location,"Any",rs_type,[type])'
                         '+COUNTIFS(rs_status,"Active",rs_location,[location],rs_type,"Any")+COUNTIFS(rs_status,"Active",rs_location,"Any",rs_type,"Any"))',
                    help="How many Active reserve patients could take this open slot."),
            ],
            "colour": {"status": {"Open": "watch", "Filled": "good", "Not filled - expired": "bad"}, "late": {"Yes": "watch"}},
        },
        {
            "name": "Reserve List", "table_name": "tblReserve", "capacity": 1500, "prefix": "rs",
            "columns": [
                col("id", "Reserve Ref", width=13, help="Pseudonymised patient reference only. Never names or phone numbers."),
                col("date_added", "Date Added", "date", 12),
                col("referral", "Referral ID", width=13),
                col("location", "Preferred Clinic", "list", 22, list="rs_locations"),
                col("type", "Appt Type Needed", "list", 12, list="rs_types"),
                col("avail", "Availability", "list", 12, list="rs_avail"),
                col("short_notice", "Short Notice OK?", "list", 10, list="yes_no"),
                col("status", "Status", "list", 10, list="rs_status"),
                col("last_offered", "Last Offered", "date", 12),
                col("offers", "Times Offered", "int", 9),
                col("notes", "Notes (how they like to be contacted)", width=30),
                col("days_on", "Days on Reserve", "int", 10, fmt="0", calc='IF([id]="","",IF([status]="Active",TODAY()-[date_added],""))'),
                col("match_no", "Match No", "int", 8, fmt="0", hidden=True,
                    calc='IF([id]="","",IF(AND([status]="Active",OR([location]=sel_location,[location]="Any"),'
                         'OR([type]=sel_type,[type]="Any")),MAX(%(col)s$4:%(prev)s)+1,""))'),
            ],
            "colour": {"status": {"Active": "watch", "Booked": "good", "Offered": "info"}},
        },
    ],
    "filters": [("location", "Clinic"), ("clinician", "Clinician"), ("reason", "Reason"), ("status", "Fill status")],
    "kpis": [
        kpi("Slots cancelled", "📅", "COUNTIFS({F},1)"),
        kpi("Slots refilled", "🔁", 'IFERROR(COUNTIFS({F},1,@status,"Filled")/COUNTIFS({F},1),0)', "pct", "up"),
        kpi("Open slots to fill", "🕳", 'COUNTIFS({F},1,@status,"Open")', "n", "down"),
        kpi("Minutes recovered", "⌛", 'SUMIFS(@mins,{F},1,@status,"Filled")', "n", "up"),
        kpi("Avg notice (days)", "🔔", "IFERROR(AVERAGEIFS(@notice,{F},1),0)", "dec", "up"),
        kpi("Late cancellations", "⚠", 'COUNTIFS({F},1,@late,"Yes")', "n", "down"),
    ],
    "tiles": [("Open slots", 'COUNTIFS({F},1,@status,"Open")', "red"),
              ("Reserve patients waiting", 'COUNTIFS(rs_status,"Active")', "amber"),
              ("Slots filled", 'COUNTIFS({F},1,@status,"Filled")', "green")],
    "quick": [("All cancellations logged", "COUNT(@date)"), ("Filled (all)", 'COUNTIFS(@status,"Filled")'),
              ("Open now (all)", 'COUNTIFS(@status,"Open")'), ("Reserve list size (active)", 'COUNTIFS(rs_status,"Active")')],
    "trend": [("Cancelled", "COUNTIFS({MM}{F},1)"), ("Refilled", 'COUNTIFS({MM}{F},1,@status,"Filled")')],
    "donut": ("Cancellation reasons", "reason"), "bar": ("Cancelled by clinic", "location"),
    "top": ("Top clinicians affected", "clinician"), "heat": ("Cancellations by weekday", "location"),
    "summary": [("Refilled", 'COUNTIFS({MM}{F},1,@status,"Filled")', "0"),
                ("Refill %", 'IFERROR(COUNTIFS({MM}{F},1,@status,"Filled")/COUNTIFS({MM}{F},1),0)', "0%"),
                ("Open", 'COUNTIFS({MM}{F},1,@status,"Open")', "0"),
                ("Mins back", 'SUMIFS(@mins,{MM}{F},1,@status,"Filled")', "#,##0"),
                ("Late", 'COUNTIFS({MM}{F},1,@late,"Yes")', "0")],
    "insights": [],
    "feed": [feed("Slots cancelled", "COUNTIFS(@mstart,{M})", "n", None, "sum"),
             feed("Slots refilled", 'COUNTIFS(@mstart,{M},@status,"Filled")', "n", "up", "sum"),
             feed("Refill rate %", 'IFERROR(COUNTIFS(@mstart,{M},@status,"Filled")/COUNTIFS(@mstart,{M}),"")', "0%", "up", "avg"),
             feed("Minutes recovered", 'SUMIFS(@mins,@mstart,{M},@status,"Filled")', "n", "up", "sum"),
             feed("Avg notice (days)", 'IFERROR(AVERAGEIFS(@notice,@mstart,{M}),"")', "0.0", "up", "avg")],
    "extras": "match",
}

SPECS = {s["key"]: s for s in (DISCHARGE, WORKQUEUE, REQUESTS, MESSAGES, CANCELLATIONS)}
