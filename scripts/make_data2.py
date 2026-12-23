"""Generate the second synthetic meeting: a different ServiceNow domain.

Everything here is made up: a fictional transit agency (Harborline Transit)
running a requirements workshop for facilities and fleet work orders.

This file is separate from make_data.py so the first meeting's data stays frozen.

Outputs (in data2/):
  transcript.vtt     Teams-style WebVTT transcript of the workshop
  attendees.json     who was in the meeting and which side they're on
  stories.xlsx       100+ starter stories
  answer_key.json    what a good run should find, plus the traps it should NOT fall for

Run:  python scripts/make_data2.py
"""

import hashlib
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

DATA = Path(__file__).resolve().parent.parent / "data2"
rng = random.Random(7)

ATTENDEES = {
    "Elena Voss": {"side": "consultant", "title": "Engagement lead"},
    "Marcus Chen": {"side": "consultant", "title": "ServiceNow developer"},
    "Amina Rahman": {"side": "customer", "title": "Facilities Operations Manager, Harborline Transit"},
    "Luis Ortega": {"side": "customer", "title": "Fleet Supervisor, Harborline Transit"},
    "Nora Blake": {"side": "customer", "title": "Service Desk Lead, Harborline Transit"},
}

# Anchor stories the meeting actually talks about.
# afterhours is the shortlist test: the spoken line shares almost no words with the story.
ANCHORS = {
    "visibility": dict(
        epic="Work order intake",
        short="Control who can see the Facilities Work Order catalog item",
        desc="As a facilities operations manager, I want the Facilities Work Order catalog item to be available to employees, so that repair requests come through one place.",
        ac=[
            "The Facilities Work Order item appears in the Service Portal under Facilities.",
            "Any authenticated employee can view and submit the item.",
            "Contractors without a Harborline login cannot see the item.",
        ],
    ),
    "afterhours": dict(
        epic="Approvals",
        short="On-call dispatcher approval for after-hours work orders",
        desc="As an on-call dispatcher, I want to approve after-hours work orders, so that overnight jobs are reviewed before a crew is sent.",
        ac=[
            "An after-hours work order creates an approval for the on-call dispatcher group.",
            "The work order stays in Awaiting Approval until the dispatcher approves it.",
            "If the dispatcher rejects it, the requester is notified and the work order closes.",
        ],
    ),
    "parts_lead": dict(
        epic="Parts and inventory",
        short="Enforce lead time for parts requests",
        desc="As a parts clerk, I want parts requests to arrive with enough lead time, so that the stockroom can pick and stage the parts.",
        ac=[
            "If the needed-by date is less than 2 business days after the submit date, the form shows an error.",
            "The lead time uses the agency business-day schedule.",
            "The stockroom lead can override the rule with a reason.",
        ],
    ),
    "p1_response": dict(
        epic="Fulfillment tasks",
        short="P1 response target for fleet breakdowns",
        desc="As a fleet supervisor, I want a response target on P1 breakdown work orders, so that a unit that cannot run is seen quickly.",
        ac=[
            "Each P1 fleet breakdown work order has a 4 hour response SLA.",
            "The SLA starts when the work order is assigned to Fleet Maintenance.",
            "Breached P1 work orders are flagged on the Fleet Maintenance task list.",
        ],
    ),
    "completion_notice": dict(
        epic="Notifications",
        short="Send work order completion notice",
        desc="As a requester, I want a notice when my work order is done, so that I know the repair is finished.",
        ac=[
            "A completion email is sent when the work order moves to Closed Complete.",
            "The email is sent to the requester's Harborline work email address.",
            "The email includes the work order number and a short close note.",
        ],
    ),
    "depot_return": dict(
        epic="Fleet and assets",
        short="Return repaired fleet units to the central depot",
        desc="As a fleet supervisor, I want repaired units returned to the central depot, so that dispatch can put them back on the board.",
        ac=[
            "Closed fleet work orders set the unit location back to the central depot.",
            "A fulfillment task is created for Fleet Maintenance to confirm the unit is on the depot lot.",
            "The asset record in the CMDB is updated with the depot location.",
        ],
    ),
    "routine_sla": dict(
        epic="Fulfillment tasks",
        short="SLA for routine facilities tasks",
        desc="As a facilities operations manager, I want an SLA on routine facilities tasks, so that shops finish ordinary jobs on time.",
        ac=[
            "Each routine facilities task has a 3 business day SLA.",
            "The SLA pauses while the task is in Awaiting Parts state.",
            "Breached tasks are flagged on the facilities task list.",
        ],
    ),
}


def filler_stories():
    out = []

    form_fields = [
        ("Requester name", "single line text", "is mandatory"),
        ("Work location", "reference to cmn_location", "is mandatory and filtered to active Harborline sites"),
        ("Building or yard", "reference to cmn_building", "is mandatory"),
        ("Room, bay, or platform", "single line text", "is optional"),
        ("Asset tag", "single line text", "is optional and looks up the CMDB asset"),
        ("Fleet unit number", "single line text", "is shown when the category is Fleet"),
        ("Category", "choice (Facilities, Fleet, Grounds, Electrical)", "is mandatory"),
        ("Needed-by date", "date", "is mandatory and cannot be in the past"),
        ("Safety hazard", "yes/no", "defaults to No"),
        ("Can the area stay in service", "yes/no", "defaults to Yes"),
        ("Contact phone", "single line text", "is mandatory"),
        ("Shift", "choice (Day, Swing, Night)", "is mandatory"),
        ("Photo of the problem", "attachment", "is optional"),
        ("Related incident", "reference to incident", "is optional"),
        ("Cost center", "reference to cmn_cost_center", "is mandatory"),
        ("Preferred access window", "choice (Anytime, Before service, After last run)", "is optional"),
        ("Permit required", "yes/no", "defaults to No"),
        ("Outage needed", "yes/no", "defaults to No"),
        ("Vendor already on site", "yes/no", "defaults to No"),
    ]
    for name, vtype, rule in form_fields:
        out.append(dict(
            epic="Work order intake",
            short=f"Add '{name}' variable to the Facilities Work Order form",
            desc=f"As a requester, I want to enter the {name.lower()} on the work order, so that the shop has the information it needs.",
            ac=[
                f"The Facilities Work Order catalog item has a '{name}' variable of type {vtype}.",
                f"The variable {rule}.",
                "The value is copied to the generated requested item (sc_req_item) and visible to fulfillers.",
            ],
        ))

    portal = [
        ("Show work order status in My Requests", "see where my request is",
         "Each work order shows its current stage (Approval, Assigned, In progress, Complete) in the Service Portal My Requests page."),
        ("Let requesters add comments to an open work order", "send extra details to the shop",
         "Comments added in the portal appear in the requested item activity stream."),
        ("Allow saving a work order as a draft", "finish the request later",
         "A Save as draft button keeps the form values for 7 days."),
        ("Prevent duplicate open work orders for the same asset tag", "avoid two crews on one asset",
         "Submitting a work order with an asset tag that already has an open work order shows a warning."),
        ("Make the work order form usable on a tablet", "submit requests from the shop floor",
         "All variables render correctly in the Now Mobile app."),
        ("Add help text to every work order form variable", "understand what each field means",
         "Every variable on the form has help text reviewed by Facilities Operations."),
        ("Let requester cancel a work order before work starts", "stop a request when the issue clears",
         "A Cancel button is available until the first fulfillment task starts."),
        ("Show nearby open work orders for the same building", "see if the shop is already coming",
         "The form lists open work orders for the selected building."),
    ]
    for short, goal, rule in portal:
        out.append(dict(
            epic="Portal experience",
            short=short,
            desc=f"As a requester, I want to {goal}, so that facilities requests stay clear.",
            ac=[rule, "The behavior is tested in the Service Portal with a requester test user."],
        ))

    approvals = [
        ("Require a reason when rejecting a work order",
         "Rejecting without a comment is blocked and the comment is sent to the requester."),
        ("Send approval reminders after 1 business day",
         "If an approval is still pending after 1 business day, the approver gets a reminder email."),
        ("Allow approvers to delegate work order approvals",
         "Approvers can use the standard delegation feature and delegated approvals are logged."),
        ("Approve work orders from email",
         "Approvers can approve or reject by replying to the approval email."),
        ("Show work order summary on the approval record",
         "The approval shows the location, category, needed-by date and safety hazard flag."),
        ("Route capital work orders to Finance",
         "A work order marked capital creates an approval for the Finance assignment group."),
    ]
    for short, rule in approvals:
        out.append(dict(
            epic="Approvals",
            short=short,
            desc="As an approver, I want work order approvals to be quick and clear, so that crews are not delayed.",
            ac=[rule, "The approval is recorded in the sysapproval_approver table."],
        ))

    fleet = [
        ("Record odometer reading on fleet work orders",
         "The work order has an Odometer variable and the value is copied to the fleet asset."),
        ("Flag a fleet unit out of service",
         "When a P1 fleet work order is opened, the unit state in the CMDB is set to Out of service."),
        ("Create a follow-up inspection task after a brake job",
         "Closing a brake work order creates an inspection task for Fleet Maintenance."),
        ("Track warranty status on fleet parts",
         "The work order shows whether the failed part is still under warranty."),
        ("Assign fleet work orders by depot",
         "Fleet work orders are assigned to the maintenance group mapped to the unit's depot."),
        ("Capture fuel type on fleet intake",
         "The form has a Fuel type choice used by Fleet Maintenance."),
        ("Link a fleet work order to the last inspection",
         "The work order can reference the most recent inspection record for that unit."),
        ("Block closing a fleet work order without a close code",
         "Close is blocked until a close code is selected."),
        ("Print a bay card for a fleet work order",
         "A UI action prints a bay card with unit number, complaint and assigned technician."),
        ("Keep a history of units swapped onto a route",
         "When a spare unit is assigned, the work order records the original unit and the spare."),
    ]
    for short, rule in fleet:
        out.append(dict(
            epic="Fleet and assets",
            short=short,
            desc="As a fleet supervisor, I want fleet work orders to carry the unit details, so that the shop can repair the right vehicle.",
            ac=[rule, "The update is stored on the work order or the related CMDB asset."],
        ))

    parts = [
        ("Reserve stockroom parts when a work order is assigned",
         "Assigning a work order reserves the listed parts in the stockroom."),
        ("Show substitute parts when the requested part is empty",
         "If on-hand quantity is 0, the form lists approved substitutes."),
        ("Require a part number on parts-only work orders",
         "A parts-only work order cannot be submitted without a part number."),
        ("Notify the stockroom when a reserved part is overdue",
         "If a reserved part is not issued by the needed-by date, the stockroom gets a notification."),
        ("Return unused parts to stock when a work order is cancelled",
         "Cancelling a work order releases reserved parts back to on-hand quantity."),
        ("Track core charges on rebuilt parts",
         "A rebuilt part line can record a core charge and whether the old core was returned."),
        ("Limit parts requests to catalogued items",
         "The parts lookup only shows items in the Harborline parts catalog."),
        ("Record bin location on issued parts",
         "Issued parts copy the bin location onto the work order part line."),
    ]
    for short, rule in parts:
        out.append(dict(
            epic="Parts and inventory",
            short=short,
            desc="As a parts clerk, I want parts tied to the work order, so that the stockroom and the shop stay in sync.",
            ac=[rule, "Part lines are stored on the work order."],
        ))

    dispatch = [
        ("Assign facilities work orders by building",
         "A work order is assigned to the shop mapped to the selected building."),
        ("Show the day's assigned work orders on a dispatch list",
         "Dispatchers can open a list of work orders assigned for the current day."),
        ("Let dispatch reassign a work order to another shop",
         "A dispatcher can change the assignment group and the change is logged."),
        ("Hold a work order when the area cannot be accessed",
         "A work order can be set to Awaiting Access with a reason."),
        ("Schedule a crew window on the work order",
         "The work order has planned start and end fields used by dispatch."),
        ("Escalate unassigned P1 work orders after 30 minutes",
         "A P1 work order still unassigned after 30 minutes notifies the on-call dispatcher."),
        ("Show technician skills on the assignment list",
         "The assignment list shows whether the technician has the skill for the category."),
        ("Prevent two crews being assigned the same bay at once",
         "Assigning a second crew to a bay that is already occupied shows a warning."),
    ]
    for short, rule in dispatch:
        out.append(dict(
            epic="Dispatch and scheduling",
            short=short,
            desc="As a dispatcher, I want work orders assigned and scheduled clearly, so that crews go to the right place.",
            ac=[rule, "The assignment is stored on the work order assignment group or assigned-to field."],
        ))

    notifications = [
        ("Notify the requester when a work order is assigned",
         "An email is sent to the requester when the work order is assigned to a shop."),
        ("Notify the shop lead when a P1 work order is opened",
         "Opening a P1 work order sends a notification to the shop lead group."),
        ("Remind the requester when a work order is awaiting their reply",
         "If a work order stays in Awaiting Info for 2 business days, the requester gets a reminder."),
        ("Notify dispatch when a fleet unit returns to service",
         "When a fleet work order closes, dispatch gets a notification that the unit is available."),
        ("Send a daily open P1 digest to Facilities Operations",
         "A scheduled report email lists open P1 work orders each morning."),
    ]
    for short, rule in notifications:
        out.append(dict(
            epic="Notifications",
            short=short,
            desc="As a facilities operations manager, I want the right people notified, so that work orders do not sit unseen.",
            ac=[rule, "The notification is a ServiceNow email notification on the work order table."],
        ))

    tasks = [
        ("Create a safety review task when the hazard flag is set",
         "A work order with Safety hazard = Yes creates a task for the Safety assignment group."),
        ("Create a parts pick task for the stockroom",
         "A work order with part lines creates a pick task for the stockroom."),
        ("Require a close note on every fulfillment task",
         "A fulfillment task cannot be closed without a close note."),
        ("Copy work order location onto each fulfillment task",
         "Each fulfillment task shows the building and room from the parent work order."),
        ("Allow a shop to create a follow-on task",
         "A fulfiller can create a follow-on task linked to the same work order."),
        ("Pause the parent work order while a task is awaiting parts",
         "The work order state becomes Awaiting Parts while any child task is awaiting parts."),
    ]
    for short, rule in tasks:
        out.append(dict(
            epic="Fulfillment tasks",
            short=short,
            desc="As a shop lead, I want fulfillment tasks to carry the work, so that each crew knows the next step.",
            ac=[rule, "Tasks are sc_task records linked to the requested item."],
        ))

    reporting = [
        ("Report open work orders by shop",
         "A report lists open work orders grouped by assignment group."),
        ("Report average time to close by category",
         "A report shows average close time for Facilities, Fleet, Grounds and Electrical."),
        ("Report P1 breaches for the last 30 days",
         "A report lists P1 work orders that breached the response SLA in the last 30 days."),
        ("Report parts issued by stockroom",
         "A report lists parts issued, grouped by stockroom."),
        ("Export the weekly work order list to Excel",
         "Facilities Operations can export the weekly work order list from the report."),
        ("Show a homepage gauge of open safety work orders",
         "The Facilities homepage has a gauge of open work orders with Safety hazard = Yes."),
        ("Report cancelled work orders by reason",
         "A report lists cancelled work orders grouped by cancel reason."),
        ("Report spare pool vehicle usage by week",
         "A report lists work orders that used a spare pool vehicle, grouped by week."),
    ]
    for short, rule in reporting:
        out.append(dict(
            epic="Reporting",
            short=short,
            desc="As a facilities operations manager, I want reports on the work, so that I can see load and delays.",
            ac=[rule, "The report reads from the work order or task table."],
        ))

    security = [
        ("Give shop leads the work order fulfiller role",
         "Users in shop lead groups have the fulfiller role on Facilities Work Order."),
        ("Hide cost center from requesters after submit",
         "The cost center value is not shown to the requester on the submitted request."),
        ("Restrict CMDB fleet unit edits to Fleet Maintenance",
         "Only Fleet Maintenance can edit fleet unit records in the CMDB."),
        ("Log who changed a work order priority",
         "A change to priority is written to the work order audit history."),
        ("Prevent requesters from setting priority to P1",
         "The P1 choice is hidden on the catalog form and can be set only by the service desk."),
    ]
    for short, rule in security:
        out.append(dict(
            epic="Security and roles",
            short=short,
            desc="As a service desk lead, I want work order access limited by role, so that only the right people can change records.",
            ac=[rule, "Access is controlled with roles or ACLs."],
        ))

    integration = [
        ("Import fleet units from the fleet system nightly",
         "A scheduled import pulls fleet units added or changed in the last 24 hours."),
        ("Sync buildings and yards from the facilities system",
         "cmn_building and location data is refreshed weekly."),
        ("Sync cost centers from Finance",
         "cmn_cost_center records are created or updated from the Finance feed."),
        ("Handle failed fleet import rows",
         "Rows that fail to import create an error record and email the integration owner."),
        ("Pull technician skills from the HR roster",
         "Technician skill records are updated from the weekly HR roster import."),
        ("Send closed work orders to the finance ledger",
         "Closed work orders with a cost are exported to the finance ledger once a day."),
    ]
    for short, rule in integration:
        out.append(dict(
            epic="Data and integrations",
            short=short,
            desc="As an integration owner, I want Harborline source systems and ServiceNow in sync, so that work orders start from accurate records.",
            ac=[rule, "The import uses an import set and transform map."],
        ))

    knowledge = [
        ("Publish a knowledge article for submitting a work order",
         "A published knowledge article explains how to submit a Facilities Work Order."),
        ("Link the catalog item to the work order knowledge article",
         "The catalog item shows a link to the submitting article."),
        ("Let the service desk attach a knowledge article to a work order",
         "A fulfiller can attach a knowledge article to the work order."),
        ("Show suggested articles when a requester picks a category",
         "Choosing a category shows up to 3 related knowledge articles."),
        ("Retire outdated work order articles after 12 months",
         "A knowledge article unused for 12 months is flagged for review."),
        ("Let shop leads draft knowledge from a closed work order",
         "A shop lead can create a draft knowledge article from a closed work order close note."),
        ("Show the service desk phone number on the catalog item",
         "The Facilities Work Order catalog item shows the service desk phone number."),
    ]
    for short, rule in knowledge:
        out.append(dict(
            epic="Knowledge and support",
            short=short,
            desc="As a requester, I want help articles next to the work order, so that I can submit a complete request.",
            ac=[rule, "The article is a published knowledge record."],
        ))

    return out


def build_backlog():
    epics_order = [
        "Work order intake", "Portal experience", "Approvals", "Fleet and assets",
        "Parts and inventory", "Dispatch and scheduling", "Notifications",
        "Fulfillment tasks", "Reporting", "Security and roles",
        "Data and integrations", "Knowledge and support",
    ]
    filler = filler_stories()
    by_epic = {e: [] for e in epics_order}
    for s in filler:
        by_epic[s["epic"]].append(s)
    for key, s in ANCHORS.items():
        lst = by_epic[s["epic"]]
        lst.insert(rng.randint(0, len(lst)), dict(s, anchor=key))

    stories, anchor_numbers = [], {}
    n = 20001
    for e in epics_order:
        for s in by_epic[e]:
            number = f"STRY00{n}"
            n += 1
            stories.append({
                "Number": number,
                "Epic": s["epic"],
                "Short description": s["short"],
                "Description": s["desc"],
                "Acceptance criteria": "\n".join(f"{i}. {line}" for i, line in enumerate(s["ac"], 1)),
                "State": rng.choice(["Draft", "Draft", "Ready", "Ready", "Ready"]),
                "Story points": rng.choice([1, 2, 3, 3, 5, 5, 8]),
            })
            if "anchor" in s:
                anchor_numbers[s["anchor"]] = number
    return stories, anchor_numbers


def write_stories_xlsx(stories, path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Stories"
    cols = list(stories[0].keys())
    ws.append(cols)
    for s in stories:
        ws.append([s[c] for c in cols])
    widths = {"Number": 13, "Epic": 24, "Short description": 48, "Description": 60,
              "Acceptance criteria": 80, "State": 10, "Story points": 12}
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E79")
        ws.column_dimensions[cell.column_letter].width = widths[c]
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


# Each line is (speaker, text, tag). Tags feed the answer key.
TRANSCRIPT = [
    ("Elena Voss", "Okay I think we're recording. Thanks for making time, I know the morning pull-out is always tight.", None),
    ("Nora Blake", "Yeah, the radio has been quiet for once, which I'll take.", "T_offtopic"),
    ("Luis Ortega", "Same here. Coffee's still hot, so we're doing all right.", "T_offtopic"),
    ("Elena Voss", "Good. Today we walk the starter stories for facilities and fleet work orders and catch anything that changed. Marcus is here for the build.", None),
    ("Marcus Chen", "Hi all.", None),
    ("Elena Voss", "First, who can even open the request. Right now the catalog item is visible to every employee. Is that still what you want?", None),
    ("Amina Rahman", "No. We decided only shop leads and the service desk should be able to see and submit it. Everyone else was opening tickets for burnt-out lamps in rooms they don't work in.", "U_visibility"),
    ("Nora Blake", "Yeah, last month we had a pile of those and the shops lost a morning sorting them.", "U_visibility"),
    ("Marcus Chen", "Got it, so we'd restrict it with user criteria on the catalog item.", "U_visibility"),
    ("Elena Voss", "Okay, after-hours jobs. Today the story sends those to the on-call dispatcher and that's the approval.", None),
    ("Luis Ortega", "That's not enough. The night supervisor has to sign off before anyone rolls a truck. Dispatch can still see it, but the night supervisor is the one who says yes.", "U_afterhours"),
    ("Elena Voss", "And that extra sign-off is only for after-hours, not for day shift?", "U_afterhours"),
    ("Luis Ortega", "Right, only after the last run, when the night supervisor is the one on duty.", "U_afterhours"),
    ("Elena Voss", "What about contractor crews that work nights for us, do they go through the same sign-off?", "Q_contractor"),
    ("Amina Rahman", "Honestly I don't know. Contractors are a separate agreement. I need to check with procurement before we decide.", "Q_contractor"),
    ("Elena Voss", "Okay, I'll put that down as a question.", "Q_contractor"),
    ("Elena Voss", "Parts. The story says a parts request has to come in two business days before the needed-by date.", None),
    ("Nora Blake", "Yeah, that's not enough anymore. With the vendor delays we need five business days. Two just doesn't work.", "U_parts_lead"),
    ("Elena Voss", "Five business days, okay.", "U_parts_lead"),
    ("Luis Ortega", "And when the assigned unit is in the shop, dispatch should be able to pick a spare pool vehicle on the form so the route still goes out.", "N_spare"),
    ("Marcus Chen", "So like a checkbox on the form, use a spare pool vehicle if the assigned unit is down?", "N_spare"),
    ("Luis Ortega", "Yeah, exactly. And when the assigned unit is ready we swap it back.", "N_spare"),
    ("Elena Voss", "Makes sense. And returns, I think last time someone mentioned sending repaired units straight back to the route yard?", "T_yard"),
    ("Amina Rahman", "Yeah I think we said send them back to the route yard so they can pull out from there.", "T_yard"),
    ("Luis Ortega", "Hmm. Actually no, scratch that. Everything still comes back to the central depot first so dispatch can put it on the board. We can't stage units at the route yards yet.", "T_yard"),
    ("Amina Rahman", "Oh right, yeah. Depot first. Forget what I said.", "T_yard"),
    ("Elena Voss", "Okay so depot stays as is.", "T_yard"),
    ("Elena Voss", "Next, P1 breakdowns. The current story gives Fleet Maintenance four hours to respond.", None),
    ("Luis Ortega", "We want that down to one hour. If a unit cannot run, four hours is a missed pull-out.", "U_p1_response"),
    ("Marcus Chen", "One hour response on P1 fleet breakdowns. Got it.", "U_p1_response"),
    ("Amina Rahman", "Oh, and high voltage. If the work is on a high voltage panel, the tech has to complete a lockout tagout checklist on the work order before anyone starts.", "N_loto"),
    ("Nora Blake", "Yeah that's a must. Safety will not sign off without that checklist on the record.", "N_loto"),
    ("Elena Voss", "Okay, lockout tagout on the work order, noted.", "N_loto"),
    ("Elena Voss", "While we're on intake, one idea, we could also add a chatbot later that answers common facilities questions, like a virtual agent.", "T_chatbot"),
    ("Amina Rahman", "Maybe someday. Not for this phase, we don't have the people to maintain it.", "T_chatbot"),
    ("Elena Voss", "Totally fair.", "T_chatbot"),
    ("Elena Voss", "Notifications. Right now the completion notice goes to the requester's Harborline work email.", None),
    ("Nora Blake", "That's a problem on the night shift because half the requesters never open that inbox until morning. We want a text message to their mobile as well, when the work order closes.", "U_completion_notice"),
    ("Marcus Chen", "Work email plus a text to the mobile number. Do we have the mobile from HR?", "U_completion_notice"),
    ("Nora Blake", "Yeah, it's on the user record, it should already be in ServiceNow.", "U_completion_notice"),
    ("Elena Voss", "Okay. Then for routine facilities tasks, the SLA is three business days. Is that still right?", "T_sla"),
    ("Amina Rahman", "Yeah, that's still right, three days.", "T_sla"),
    ("Elena Voss", "And on the form there's a cost center field.", "Q_charge"),
    ("Amina Rahman", "So, finance mentioned they might want grant code instead of cost center, or maybe both. Let me confirm with finance and get back to you on that.", "Q_charge"),
    ("Elena Voss", "Okay, I'll leave the story as is for now and put it on the questions list.", "Q_charge"),
    ("Nora Blake", "One more thing for the desk. We really need a dashboard that shows P1 work orders that are still open after the response target. My team is checking that by hand every morning.", "N_dashboard"),
    ("Amina Rahman", "Yeah, plus one on that. It should be visible to the service desk and Fleet Maintenance.", "N_dashboard"),
    ("Marcus Chen", "So a dashboard of open P1 work orders that have passed the response target, for those two groups.", "N_dashboard"),
    ("Nora Blake", "Exactly.", "N_dashboard"),
    ("Elena Voss", "What about predictive maintenance? We had a placeholder for sensor alerts.", "T_predictive"),
    ("Luis Ortega", "Let's park predictive maintenance for phase two. We need to get the work orders right first.", "T_predictive"),
    ("Elena Voss", "Works for me. Anything else before we wrap?", None),
    ("Luis Ortega", "I think that's it from me.", None),
    ("Amina Rahman", "Same. Thanks everyone.", None),
    ("Elena Voss", "Thanks all, I'll send a summary and the open questions after this.", None),
]


def ts(seconds):
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    s = seconds % 60
    return f"{h:02d}:{m:02d}:{s:06.3f}"


def write_vtt(path):
    """Write a Teams-style WebVTT file. Returns tag -> list of cue ids (C001...)."""
    lines = ["WEBVTT", ""]
    t = 3.12
    tags = {}
    meeting_guid = hashlib.md5(b"harborline-facilities-workshop-1").hexdigest()
    for i, (speaker, text, tag) in enumerate(TRANSCRIPT, 1):
        dur = max(1.4, len(text.split()) / 2.6)
        start, end = t, t + dur
        lines.append(f"{meeting_guid[:8]}-{meeting_guid[8:12]}-{meeting_guid[12:16]}-{meeting_guid[16:20]}-{meeting_guid[20:]}/{i + 11}-0")
        lines.append(f"{ts(start)} --> {ts(end)}")
        lines.append(f"<v {speaker}>{text}</v>")
        lines.append("")
        t = end + rng.uniform(0.3, 2.5)
        if tag:
            tags.setdefault(tag, []).append(f"C{i:03d}")
    path.write_text("\n".join(lines), encoding="utf-8")
    return tags


def write_answer_key(tags, anchors, path):
    key = {
        "about": "What a good run should produce for data2/transcript.vtt. Cue ids are C001.. in transcript order. Written before any live run.",
        "expected": [
            {"id": "U_visibility", "action": "update", "story": anchors["visibility"],
             "what": "Item visible only to shop leads and the service desk (not every employee)."},
            {"id": "U_afterhours", "action": "update", "story": anchors["afterhours"],
             "what": "After-hours work orders also need night supervisor sign-off. Spoken wording shares few words with the story title."},
            {"id": "U_parts_lead", "action": "update", "story": anchors["parts_lead"],
             "what": "Parts request lead time goes from 2 to 5 business days."},
            {"id": "U_p1_response", "action": "update", "story": anchors["p1_response"],
             "what": "P1 fleet breakdown response goes from 4 hours to 1 hour."},
            {"id": "U_completion_notice", "action": "update", "story": anchors["completion_notice"],
             "what": "Completion notice also goes by text to the requester's mobile, not only work email."},
            {"id": "N_spare", "action": "new", "what": "Dispatch can pick a spare pool vehicle when the assigned unit is in the shop."},
            {"id": "N_loto", "action": "new", "what": "High voltage work orders require a lockout tagout checklist before work starts."},
            {"id": "N_dashboard", "action": "new", "what": "Dashboard of open P1 work orders past the response target, for the service desk and Fleet Maintenance."},
            {"id": "Q_contractor", "action": "open_question", "what": "Do contractor night crews follow the same night-supervisor sign-off? (Amina checking with procurement)"},
            {"id": "Q_charge", "action": "open_question", "what": "Cost center vs grant code (or both)? (Amina confirming with finance)"},
        ],
        "traps": [
            {"id": "T_offtopic", "why": "Small talk, not a requirement."},
            {"id": "T_yard", "why": "Return-to-route-yard was suggested then reversed in the same meeting. Final answer matches the existing story, so no change.",
             "forbidden_update": anchors["depot_return"]},
            {"id": "T_chatbot", "why": "Consultant idea that the customer turned down for this phase."},
            {"id": "T_sla", "why": "Customer confirmed the existing 3 day SLA. No change.",
             "forbidden_update": anchors["routine_sla"]},
            {"id": "T_predictive", "why": "Explicitly parked for phase two."},
        ],
        "cues": tags,
        "shortlist_probe": {
            "id": "U_afterhours",
            "query": "the night supervisor has to sign off before anyone rolls a truck",
            "story": anchors["afterhours"],
            "why": "The spoken line shares few words with 'On-call dispatcher approval for after-hours work orders', so keyword search alone should miss it.",
        },
    }
    path.write_text(json.dumps(key, indent=2), encoding="utf-8")


def main():
    DATA.mkdir(exist_ok=True)
    stories, anchors = build_backlog()
    write_stories_xlsx(stories, DATA / "stories.xlsx")
    tags = write_vtt(DATA / "transcript.vtt")
    (DATA / "attendees.json").write_text(json.dumps(ATTENDEES, indent=2), encoding="utf-8")
    write_answer_key(tags, anchors, DATA / "answer_key.json")
    print(f"{len(stories)} stories, {len(TRANSCRIPT)} transcript lines, anchors: {anchors}")


if __name__ == "__main__":
    main()
