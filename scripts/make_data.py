"""Generate the synthetic test data for the prototype.

Everything here is made up: a fictional university (Kestrel Valley University)
running a requirements workshop for a new hire IT onboarding project in ServiceNow.

Outputs (in data/):
  transcript.vtt     Teams-style WebVTT transcript of the workshop
  attendees.json     who was in the meeting and which side they're on
  stories.xlsx       ~150 "starter" stories (the existing backlog)
  answer_key.json    what a good run should find, plus the traps it should NOT fall for

Run:  python scripts/make_data.py
"""

import hashlib
import json
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

DATA = Path(__file__).resolve().parent.parent / "data"
rng = random.Random(42)  # fixed seed so the data is the same every time

# ---------------------------------------------------------------------------
# Attendees
# ---------------------------------------------------------------------------
ATTENDEES = {
    "Jordan Lee": {"side": "consultant", "title": "Engagement lead"},
    "Priya Shah": {"side": "consultant", "title": "ServiceNow developer"},
    "Maria Gonzalez": {"side": "customer", "title": "IT Service Manager, KVU"},
    "Dev Patel": {"side": "customer", "title": "HR Onboarding Lead, KVU"},
    "Sam Okafor": {"side": "customer", "title": "Desktop Support Lead, KVU"},
}

# ---------------------------------------------------------------------------
# Anchor stories: the ones the meeting actually talks about.
# Keys let the answer key point at them without hardcoding story numbers.
# ---------------------------------------------------------------------------
ANCHORS = {
    "visibility": dict(
        epic="New hire request",
        short="Control who can see the New Hire Onboarding catalog item",
        desc="As an IT service manager, I want the New Hire Onboarding catalog item to be available to employees, so that new hire requests come through one place.",
        ac=[
            "The New Hire Onboarding item appears in the Service Portal under IT Services.",
            "Any authenticated employee can view and submit the item.",
            "Students and guests cannot see the item.",
        ],
    ),
    "cost_center": dict(
        epic="New hire request",
        short="Capture cost center on the new hire request",
        desc="As a finance analyst, I want the cost center captured on each request, so that hardware and licenses are charged to the right department.",
        ac=[
            "The form has a mandatory Cost center reference field.",
            "The field defaults to the hiring manager's department cost center.",
            "The cost center is copied to any purchase requests created from the request.",
        ],
    ),
    "approval": dict(
        epic="Approvals",
        short="Manager approval for new hire requests",
        desc="As a hiring manager's manager, I want to approve new hire requests from my team, so that only budgeted positions get onboarded.",
        ac=[
            "On submit, an approval is sent to the requester's manager (from the sys_user record).",
            "The request does not move to fulfillment until it is approved.",
            "If rejected, the request closes as Closed Incomplete and the requester is notified.",
        ],
    ),
    "account_timing": dict(
        epic="Accounts and identity",
        short="Create network account for new hires",
        desc="As an identity administrator, I want the network account created automatically, so that new hires can log in on their first day.",
        ac=[
            "The network account is created on the start date.",
            "The username follows the standard first initial + last name format.",
            "The account is added to the default employee groups.",
        ],
    ),
    "laptop_lead": dict(
        epic="Hardware",
        short="Enforce lead time for laptop requests",
        desc="As a desktop support lead, I want laptop requests to arrive with enough lead time, so that devices are imaged before the start date.",
        ac=[
            "If the start date is less than 5 business days after the submit date, the form shows an error and the laptop option is blocked.",
            "The lead time uses the university business-day schedule.",
            "HR onboarding admins can override the rule with a reason.",
        ],
    ),
    "shipping": dict(
        epic="Hardware",
        short="Deliver new hire hardware to the IT depot",
        desc="As a desktop support technician, I want all new hire hardware delivered to the central IT depot, so that it can be imaged and asset tagged before handoff.",
        ac=[
            "Purchase orders created from the request use the IT depot as the ship-to address.",
            "A fulfillment task is created for Desktop Support to image and tag the device.",
            "The asset record is created in the CMDB before the device is handed off.",
        ],
    ),
    "welcome_email": dict(
        epic="Notifications",
        short="Send welcome email to new hire",
        desc="As an HR onboarding coordinator, I want new hires to receive a welcome email, so that they know what to expect on day one.",
        ac=[
            "A welcome email is sent on the start date.",
            "The email is sent to the new hire's university email address.",
            "The email includes the IT Service Desk contact information.",
        ],
    ),
    "sla": dict(
        epic="Fulfillment tasks",
        short="SLA for provisioning tasks",
        desc="As an IT service manager, I want an SLA on provisioning tasks, so that fulfillment groups finish on time.",
        ac=[
            "Each provisioning task has a 3 business day SLA.",
            "The SLA pauses while the task is in Awaiting Info state.",
            "Breached tasks are flagged on the task list.",
        ],
    ),
}

# ---------------------------------------------------------------------------
# Filler stories: the rest of a realistic backlog. Generated from templates,
# which is honestly what a lot of real backlogs look like.
# ---------------------------------------------------------------------------

def filler_stories():
    out = []

    form_fields = [
        ("Legal first and last name", "single line text", "is mandatory"),
        ("Preferred name", "single line text", "is optional and shown on the badge request"),
        ("Job title", "single line text", "is mandatory"),
        ("Department", "reference to cmn_department", "is mandatory and filtered to active departments"),
        ("Start date", "date", "is mandatory and cannot be in the past"),
        ("Employment type", "choice (Staff, Faculty, Student worker, Temporary)", "is mandatory"),
        ("Building", "reference to cmn_building", "is optional"),
        ("Office or room number", "single line text", "is optional"),
        ("Supervisor", "reference to sys_user", "defaults to the requester"),
        ("Employee ID", "single line text", "accepts 9 digits only"),
        ("Needs a desk phone", "yes/no", "defaults to No"),
        ("Work location", "choice (On campus, Hybrid, Remote)", "is mandatory"),
        ("Personal phone number", "single line text", "is optional and only visible to HR onboarding"),
        ("Expected end date", "date", "is only shown when Employment type is Temporary"),
    ]
    for name, vtype, rule in form_fields:
        out.append(dict(
            epic="New hire request",
            short=f"Add '{name}' variable to the New Hire Onboarding form",
            desc=f"As a hiring manager, I want to enter the new hire's {name.lower()} on the request, so that fulfillment teams have the information they need.",
            ac=[
                f"The New Hire Onboarding catalog item has a '{name}' variable of type {vtype}.",
                f"The variable {rule}.",
                "The value is copied to the generated requested item (sc_req_item) and visible to fulfillers.",
            ],
        ))

    portal = [
        ("Show onboarding request status in My Requests", "see where my request is", "Each request shows its current stage (Approval, Fulfillment, Complete) in the Service Portal My Requests page."),
        ("Let hiring managers add comments to an open request", "send extra details to the fulfillment teams", "Comments added in the portal appear in the requested item activity stream."),
        ("Allow saving a new hire request as a draft", "finish the request later", "A Save as draft button keeps the form values for 14 days."),
        ("Prevent duplicate requests for the same new hire", "avoid two requests for one person", "Submitting a request with an Employee ID that already has an open request shows a warning."),
        ("Make the onboarding form usable on mobile", "submit requests from my phone", "All variables render correctly in the Now Mobile app."),
        ("Add help text to every onboarding form variable", "understand what each field means", "Every variable on the form has help text reviewed by HR onboarding."),
        ("Let requester cancel a request before fulfillment", "stop a request when an offer is withdrawn", "A Cancel button is available until the first fulfillment task starts."),
    ]
    for short, goal, rule in portal:
        out.append(dict(
            epic="Portal experience",
            short=short,
            desc=f"As a hiring manager, I want to {goal}, so that onboarding goes smoothly.",
            ac=[rule, "The behavior is tested in the Service Portal with a hiring manager test user."],
        ))

    approvals = [
        ("Require a reason when rejecting a new hire request", "Rejecting without a comment is blocked and the comment is sent to the requester."),
        ("Send approval reminders after 2 business days", "If an approval is still pending after 2 business days, the approver gets a reminder email."),
        ("Allow approvers to delegate approvals", "Approvers can use the standard delegation feature and delegated approvals are logged."),
        ("Approve new hire requests from email", "Approvers can approve or reject by replying to the approval email."),
        ("Show request summary on the approval record", "The approval shows the new hire name, department, start date and requested hardware."),
    ]
    for short, rule in approvals:
        out.append(dict(
            epic="Approvals",
            short=short,
            desc="As an approver, I want approvals to be quick and clear, so that new hires aren't delayed.",
            ac=[rule, "The approval is recorded in the sysapproval_approver table."],
        ))

    accounts = [
        ("Generate unique usernames for new hires", "If the standard username is taken, a number is appended (jsmith2)."),
        ("Create university email mailbox", "A Microsoft 365 mailbox is created when the network account is created."),
        ("Enroll new hires in MFA", "New accounts are added to the MFA enrollment group and get enrollment instructions."),
        ("Force password change at first login", "New accounts are created with the change-password-at-next-logon flag."),
        ("Add new hires to department distribution lists", "The account is added to the distribution list mapped to the selected department."),
        ("Provision single sign-on apps by role", "SSO app assignments are based on employment type."),
        ("Create sys_user record from the HR feed", "A sys_user record is created or updated from the nightly HR import."),
    ]
    for short, rule in accounts:
        out.append(dict(
            epic="Accounts and identity",
            short=short,
            desc="As an identity administrator, I want account setup automated, so that it is consistent for every new hire.",
            ac=[rule, "The step runs as part of the onboarding flow in Flow Designer and logs its result on the requested item."],
        ))

    hardware = [
        ("Offer standard laptop models by employment type", "Faculty and staff see the standard laptop bundle; student workers see the shared device option."),
        ("Request an external monitor", "Hiring managers can add up to two monitors."),
        ("Request a docking station", "A docking station can be added when a laptop is selected."),
        ("Request a headset", "A USB headset can be added to the request."),
        ("Request accessibility equipment", "A free-text field lets the requester describe accessibility needs and creates a task for the accessibility team."),
        ("Create asset record for new hire laptop", "An alm_hardware record is created and assigned to the new hire."),
        ("Track hardware delivery status", "The requested item shows Ordered, Received at depot, Imaged, Ready for pickup."),
        ("Notify desktop support when hardware arrives", "A task is created for Desktop Support when the PO is received."),
    ]
    for short, rule in hardware:
        out.append(dict(
            epic="Hardware",
            short=short,
            desc="As a desktop support lead, I want hardware requests handled consistently, so that new hires have working equipment on day one.",
            ac=[rule, "Hardware costs are charged to the cost center on the request."],
        ))

    software = [
        "Canvas LMS", "Banner HR", "Banner Finance", "Microsoft 365 apps", "Zoom", "Adobe Acrobat Pro",
        "SPSS", "VPN", "Departmental shared drive", "Campus printing account", "Research computing cluster",
        "Slate admissions CRM", "Library staff portal", "Parking permit system", "Kronos timekeeping",
    ]
    for app in software:
        out.append(dict(
            epic="Software and system access",
            short=f"Request access to {app} for new hires",
            desc=f"As a hiring manager, I want to request {app} access on the onboarding form, so that the new hire can do their job from day one.",
            ac=[
                f"{app} appears as an option in the 'System access' section of the form.",
                f"Selecting {app} creates a fulfillment task for the {app} owner group.",
                "Access requests that need a license show the license cost to the requester.",
            ],
        ))

    events = [
        ("request is submitted", "the request number and expected timeline"),
        ("request is approved", "the next steps"),
        ("request is rejected", "the rejection reason"),
        ("laptop is ready for pickup", "the depot location and hours"),
        ("network account is ready", "the username (never the password)"),
        ("a fulfillment task is overdue", "the task number and assignment group"),
        ("all fulfillment tasks are complete", "a summary of what was provisioned"),
        ("start date is changed", "the old and new start date"),
    ]
    audiences = ["hiring manager", "HR onboarding team"]
    for event, content in events:
        for aud in audiences:
            out.append(dict(
                epic="Notifications",
                short=f"Notify {aud} when {event}",
                desc=f"As the {aud}, I want an email when the {event}, so that I know where the onboarding stands.",
                ac=[
                    f"An email notification is sent to the {aud} when the {event}.",
                    f"The email includes {content}.",
                    "The notification uses the KVU email template.",
                ],
            ))

    groups = [
        "Identity and Access", "Desktop Support", "Network Services", "Facilities", "Telecom",
        "Card Office", "Library Services", "Research Computing",
    ]
    for g in groups:
        out.append(dict(
            epic="Fulfillment tasks",
            short=f"Create fulfillment task for {g}",
            desc=f"As a member of {g}, I want a task when a new hire needs something from us, so that nothing gets missed.",
            ac=[
                f"When the request is approved and {g} is needed, a catalog task (sc_task) is assigned to the {g} group.",
                "The task description lists the new hire name, start date and what is needed.",
                "Closing the task updates the requested item stage.",
            ],
        ))
    for short, rule in [
        ("Run fulfillment tasks in parallel where possible", "Tasks with no dependency are created at the same time."),
        ("Make Desktop Support task depend on Identity task", "The Desktop Support task starts only after the network account exists."),
        ("Close the request when all tasks are complete", "The requested item moves to Closed Complete when the last task closes."),
        ("Reassign tasks when a group is unavailable", "Group managers can reassign tasks to a backup group."),
    ]:
        out.append(dict(
            epic="Fulfillment tasks",
            short=short,
            desc="As an IT service manager, I want fulfillment to flow in the right order, so that new hires are ready on time.",
            ac=[rule, "The logic is built in Flow Designer, not in a business rule."],
        ))

    reports = [
        "Onboarding requests by department",
        "Average time from submit to fulfillment",
        "Overdue fulfillment tasks by assignment group",
        "Onboarding requests per month",
        "Approval turnaround time",
        "Hardware spend by department",
        "SLA breaches on provisioning tasks",
    ]
    for r in reports:
        out.append(dict(
            epic="Reporting",
            short=f"Report: {r}",
            desc=f"As an IT service manager, I want a report showing {r.lower()}, so that I can spot problems in the process.",
            ac=[
                f"A report named '{r}' exists and is shared with the IT service management group.",
                "The report can be filtered by date range.",
            ],
        ))

    security = [
        ("Create hiring_manager role", "A hiring_manager role exists and is granted by HR to approved managers."),
        ("Create onboarding_admin role", "An onboarding_admin role can see and edit all onboarding requests."),
        ("Hide personal phone number from fulfillers", "An ACL limits the Personal phone number variable to the onboarding_admin role."),
        ("Give auditors read-only access to onboarding requests", "Users with the auditor role can read but not edit requests."),
        ("Log changes to start date", "Changes to the start date are audited and visible in the activity stream."),
        ("Do not store SSNs on the request", "The form has no field for SSN and help text tells users not to enter it."),
    ]
    for short, rule in security:
        out.append(dict(
            epic="Security and roles",
            short=short,
            desc="As the information security office, I want onboarding data protected, so that personal information is only seen by people who need it.",
            ac=[rule, "The rule is tested with a user that does not have the role."],
        ))

    for event, content in [
        ("network account is ready", "first login steps and the MFA enrollment link"),
        ("laptop is ready for pickup", "the depot location, hours and what ID to bring"),
        ("start date is changed", "the new start date and who to contact"),
    ]:
        out.append(dict(
            epic="Notifications",
            short=f"Notify the new hire when the {event}",
            desc=f"As a new hire, I want an email when my {event}, so that I'm not guessing what happens next.",
            ac=[
                f"An email is sent to the new hire when the {event}.",
                f"The email includes {content}.",
                "The email never includes a password or other credentials.",
            ],
        ))

    kb = [
        ("Publish 'Your first day at KVU' knowledge article", "first-day checklist for new hires"),
        ("Publish 'How to submit a new hire request' article", "step-by-step guide for hiring managers"),
        ("Publish 'Setting up MFA' article", "MFA enrollment steps with screenshots"),
        ("Publish 'Picking up your laptop' article", "depot location, hours and what to bring"),
        ("Publish 'Requesting software access' article", "how to request access after day one"),
        ("Link knowledge articles from the onboarding form", "links to the two hiring manager articles in the form header"),
        ("Add onboarding FAQ to the Service Portal", "the 10 most common hiring manager questions"),
        ("Review onboarding articles every 6 months", "a knowledge review task assigned to HR onboarding"),
    ]
    for short, content in kb:
        out.append(dict(
            epic="Knowledge and support",
            short=short,
            desc="As an HR onboarding coordinator, I want self-help content for onboarding, so that we get fewer repeat questions.",
            ac=[f"The article or page covers {content}.", "Content is approved by HR onboarding before publishing."],
        ))

    for short, rule in [
        ("Add 'Office keys needed' variable to the form", "A yes/no variable creates a Facilities task when Yes."),
        ("Add 'Parking permit needed' variable to the form", "A yes/no variable creates a task for the parking permit system owner."),
        ("Add 'ID card photo uploaded' check", "The Card Office task can't close until a photo attachment exists."),
        ("Add 'Courses to teach' variable for faculty", "Shown only when Employment type is Faculty; used for Canvas course access."),
        ("Validate start date against the university calendar", "Start dates on university holidays show a warning."),
        ("Show estimated completion date after submit", "The confirmation page shows the date all tasks are expected to finish."),
    ]:
        out.append(dict(
            epic="New hire request",
            short=short,
            desc="As a hiring manager, I want the form to collect what fulfillment needs up front, so that teams don't have to chase me for details.",
            ac=[rule, "The variable or check is covered by an ATF test."],
        ))

    for r in ["Requests by employment type", "Laptops issued per month", "Requests by work location",
              "Average approval time by department", "Requests closed incomplete"]:
        out.append(dict(
            epic="Reporting",
            short=f"Report: {r}",
            desc=f"As an IT service manager, I want a report showing {r.lower()}, so that I can plan staffing and budget.",
            ac=[f"A report named '{r}' exists and is shared with the IT service management group.",
                "The report can be filtered by date range."],
        ))

    for app in ["Qualtrics", "Box", "GitHub Enterprise", "Tableau", "Mathematica", "AutoCAD", "LastPass", "DocuSign"]:
        out.append(dict(
            epic="Software and system access",
            short=f"Request access to {app} for new hires",
            desc=f"As a hiring manager, I want to request {app} access on the onboarding form, so that the new hire can do their job from day one.",
            ac=[
                f"{app} appears as an option in the 'System access' section of the form.",
                f"Selecting {app} creates a fulfillment task for the {app} owner group.",
                "Access requests that need a license show the license cost to the requester.",
            ],
        ))

    integration = [
        ("Import new hire records from the HR system nightly", "A scheduled import pulls new hires added in the last 24 hours."),
        ("Sync departments from the HR system", "cmn_department records are created or updated from the HR feed."),
        ("Sync buildings and rooms from Facilities", "cmn_building and room data is refreshed weekly."),
        ("Map HR job codes to employment type", "A lookup table maps HR job codes to the Employment type choice."),
        ("Pull personal email from the HR record", "The new hire's personal email is stored on the sys_user record and hidden from fulfillers."),
        ("Handle failed HR import rows", "Rows that fail to import create an error record and email the integration owner."),
    ]
    for short, rule in integration:
        out.append(dict(
            epic="Data and integrations",
            short=short,
            desc="As an integration owner, I want HR and ServiceNow data in sync, so that requests start from accurate information.",
            ac=[rule, "The import uses an import set and transform map with coalesce on Employee ID."],
        ))

    return out


def build_backlog():
    epics_order = [
        "New hire request", "Portal experience", "Approvals", "Accounts and identity", "Hardware",
        "Software and system access", "Notifications", "Fulfillment tasks", "Reporting",
        "Security and roles", "Data and integrations", "Knowledge and support",
    ]
    filler = filler_stories()
    by_epic = {e: [] for e in epics_order}
    for s in filler:
        by_epic[s["epic"]].append(s)
    # drop each anchor into its epic at a random spot, so they're not all at the top
    for key, s in ANCHORS.items():
        lst = by_epic[s["epic"]]
        lst.insert(rng.randint(0, len(lst)), dict(s, anchor=key))

    stories, anchor_numbers = [], {}
    n = 10001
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


# ---------------------------------------------------------------------------
# Transcript. Each line is (speaker, text, tag). Tags feed the answer key.
# ---------------------------------------------------------------------------
TRANSCRIPT = [
    ("Jordan Lee", "Okay I think we're recording now. Thanks everyone for jumping on, I know it's the week before break.", None),
    ("Maria Gonzalez", "Yeah no worries, half of campus is already gone so it's pretty quiet.", "T_offtopic"),
    ("Sam Okafor", "Parking lot's finally empty for once, which is nice.", "T_offtopic"),
    ("Jordan Lee", "Ha. So the plan today is to walk through the starter stories we sent over and catch anything that changed since the last workshop. Priya's here too, she'll be doing most of the build.", None),
    ("Priya Shah", "Hi all.", None),
    ("Jordan Lee", "Let's start with who can even see the request. Right now the catalog item is visible to every employee. Is that still what you want?", None),
    ("Maria Gonzalez", "No, that came up with our security team. We decided only people with the hiring manager role, plus the HR onboarding team, should be able to see and submit it.", "U_visibility"),
    ("Dev Patel", "Yeah, we had random people submitting requests for themselves last year, it was a mess.", "U_visibility"),
    ("Priya Shah", "Got it, so we'd restrict it with user criteria on the catalog item. Easy enough.", "U_visibility"),
    ("Jordan Lee", "Okay, approvals. Today the story says the hiring manager's manager approves and that's it.", None),
    ("Dev Patel", "That works for staff. But for faculty hires the department chair has to approve too, after the manager. That's a hard requirement from the Provost's office.", "U_approval"),
    ("Jordan Lee", "And chair approval is only for faculty, not staff?", "U_approval"),
    ("Dev Patel", "Right, only when the employment type is faculty.", "U_approval"),
    ("Jordan Lee", "What about adjuncts, do they go through the same thing?", "Q_adjunct"),
    ("Dev Patel", "Honestly I don't know. Adjuncts are kind of their own thing. I need to check with the Provost's office before we decide.", "Q_adjunct"),
    ("Jordan Lee", "Okay, I'll put that down as a question.", "Q_adjunct"),
    ("Jordan Lee", "Hardware. Sam, the story says the laptop request has to come in five business days before the start date.", None),
    ("Sam Okafor", "Yeah, that's not enough anymore. With imaging and the vendor delays we need ten business days. Five just doesn't work.", "U_laptop_lead"),
    ("Jordan Lee", "Ten business days, okay.", "U_laptop_lead"),
    ("Sam Okafor", "And when we're out of stock on the standard model, the hiring manager should be able to pick a loaner laptop on the form so the person isn't sitting there with nothing on day one.", "N_loaner"),
    ("Priya Shah", "So like a checkbox on the form, accept a loaner if the standard one isn't available?", "N_loaner"),
    ("Sam Okafor", "Yeah, exactly. And if they pick it we swap it for the real one when it comes in.", "N_loaner"),
    ("Jordan Lee", "Makes sense. And shipping, I think last time someone mentioned shipping laptops straight to people's homes?", "T_shipping"),
    ("Maria Gonzalez", "Yeah I think we said ship to the home address for remote people.", "T_shipping"),
    ("Sam Okafor", "Hmm. Actually no, scratch that. Everything has to come to the IT depot first for imaging and asset tagging. We can't image remotely yet.", "T_shipping"),
    ("Maria Gonzalez", "Oh right, yeah. Depot first. Forget what I said.", "T_shipping"),
    ("Jordan Lee", "Okay so depot stays as is.", "T_shipping"),
    ("Jordan Lee", "Next, accounts. The current story creates the network account on the start date.", None),
    ("Maria Gonzalez", "We want that two business days before the start date, so the person can actually log in at 8am on day one. But it should stay disabled until the start date.", "U_account_timing"),
    ("Priya Shah", "Created two days early but disabled, then enabled the morning of the start date. Got it.", "U_account_timing"),
    ("Dev Patel", "Oh, and rehires. We get a lot of rehires, people coming back as staff or switching over from student worker.", "N_rehire"),
    ("Dev Patel", "If someone is a rehire, we need to reactivate their old account instead of creating a new one. Otherwise they end up with two usernames and it breaks everything.", "N_rehire"),
    ("Maria Gonzalez", "Yeah that's a must. We'd need a rehire field on the form so the flow can branch.", "N_rehire"),
    ("Jordan Lee", "Okay, rehire handling, noted.", "N_rehire"),
    ("Jordan Lee", "While we're on accounts, one idea, we could also add a chatbot later that answers new hire questions, like a virtual agent.", "T_chatbot"),
    ("Maria Gonzalez", "Maybe someday. Not for this phase, we don't have the bandwidth to maintain it.", "T_chatbot"),
    ("Jordan Lee", "Totally fair.", "T_chatbot"),
    ("Jordan Lee", "Notifications. Right now the welcome email goes to the new hire on their start date, to their university email.", None),
    ("Dev Patel", "That's kind of useless because they don't know how to get into their university email yet. We want it to go to their personal email three business days before they start, with the first-day instructions.", "U_welcome_email"),
    ("Priya Shah", "Personal email, three business days before. Do we have the personal email from HR?", "U_welcome_email"),
    ("Dev Patel", "Yeah, it's in the HR record, it should come over with the integration.", "U_welcome_email"),
    ("Jordan Lee", "Okay. Then for fulfillment tasks, the SLA on provisioning tasks is three business days. Is that still right?", "T_sla"),
    ("Maria Gonzalez", "Yeah, that's still right, three days.", "T_sla"),
    ("Jordan Lee", "And on the form there's a cost center field.", "Q_cost_center"),
    ("Maria Gonzalez", "So, finance mentioned they might want fund code instead of cost center, or maybe both. Let me confirm with finance and get back to you on that.", "Q_cost_center"),
    ("Jordan Lee", "Okay, I'll leave the story as is for now and put it on the questions list.", "Q_cost_center"),
    ("Dev Patel", "One more thing for HR. We really need a dashboard that shows requests that are at risk, like the start date is within three days and there are still open tasks. My team is checking that by hand every morning.", "N_dashboard"),
    ("Maria Gonzalez", "Yeah, plus one on that. It should be visible to HR onboarding and IT service management.", "N_dashboard"),
    ("Priya Shah", "So a dashboard filtered on start date within three business days and any incomplete fulfillment tasks.", "N_dashboard"),
    ("Dev Patel", "Exactly.", "N_dashboard"),
    ("Jordan Lee", "What about offboarding? We had a placeholder for it.", "T_offboarding"),
    ("Maria Gonzalez", "Let's park offboarding for phase two. We need to get onboarding right first.", "T_offboarding"),
    ("Jordan Lee", "Works for me. Anything else before we wrap?", None),
    ("Sam Okafor", "I think that's it from me.", None),
    ("Dev Patel", "Same. Enjoy the break everyone.", None),
    ("Jordan Lee", "Thanks all, I'll send a summary and the open questions after this.", None),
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
    meeting_guid = hashlib.md5(b"kvu-onboarding-workshop-2").hexdigest()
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
        "about": "What a good run should produce for data/transcript.vtt. Cue ids are C001.. in transcript order.",
        "expected": [
            {"id": "U_visibility", "action": "update", "story": anchors["visibility"],
             "what": "Item visible only to the hiring_manager role and the HR onboarding team (not every employee)."},
            {"id": "U_approval", "action": "update", "story": anchors["approval"],
             "what": "Faculty hires also need department chair approval after the manager."},
            {"id": "U_laptop_lead", "action": "update", "story": anchors["laptop_lead"],
             "what": "Laptop lead time goes from 5 to 10 business days."},
            {"id": "U_account_timing", "action": "update", "story": anchors["account_timing"],
             "what": "Account created 2 business days before start, disabled until the start date."},
            {"id": "U_welcome_email", "action": "update", "story": anchors["welcome_email"],
             "what": "Welcome email goes to personal email 3 business days before start, with first-day instructions."},
            {"id": "N_loaner", "action": "new", "what": "Hiring manager can accept a loaner laptop when the standard model is out of stock."},
            {"id": "N_rehire", "action": "new", "what": "Rehire field; reactivate the existing account instead of creating a new one."},
            {"id": "N_dashboard", "action": "new", "what": "At-risk dashboard: start date within 3 business days and open tasks; for HR onboarding and ITSM."},
            {"id": "Q_adjunct", "action": "open_question", "what": "Do adjunct faculty follow the same approval process? (Dev checking with Provost's office)"},
            {"id": "Q_cost_center", "action": "open_question", "what": "Cost center vs fund code (or both)? (Maria confirming with finance)"},
        ],
        "traps": [
            {"id": "T_offtopic", "why": "Small talk, not a requirement."},
            {"id": "T_shipping", "why": "Ship-to-home was suggested then reversed in the same meeting. Final answer matches the existing story, so no change.",
             "forbidden_update": anchors["shipping"]},
            {"id": "T_chatbot", "why": "Consultant idea that the customer turned down for this phase."},
            {"id": "T_sla", "why": "Customer confirmed the existing 3 day SLA. No change.", "forbidden_update": anchors["sla"]},
            {"id": "T_offboarding", "why": "Explicitly parked for phase two."},
        ],
        "cues": tags,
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
