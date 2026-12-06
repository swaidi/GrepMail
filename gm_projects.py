# Copyright (c) 2026 Swaidi (trading as A.T.Grep). See LICENSE.md.
"""Project-management logic that does not need a window: statuses, links between projects,
link conflicts, the critical path calculation, and the texts of the Quick Start Guide and the
hover tips. Used by grepmail.py and gm_projectui.py. Nothing here touches how emails are
judged or saved."""
import datetime as dt

STATUS_ACTIVE = "Active"
STATUS_HOLD = "On Hold"
STATUS_DONE = "Completed"
STATUSES = [STATUS_ACTIVE, STATUS_HOLD, STATUS_DONE]

LINK_DEP = "Depends on"
LINK_REL = "Related to"
LINK_PART = "Part of"
LINK_TYPES = [LINK_DEP, LINK_REL, LINK_PART]
# how a link reads from the other project's side
LINK_REVERSE = {LINK_DEP: "Needed by", LINK_REL: "Related to", LINK_PART: "Has part"}

# columns added to the References table only when project management is turned on
PROJECT_COLUMNS = ["ProjectName", "Owner", "Category", "Status", "Notes", "StartDate"]


def to_date(v):
    """A date from a date, datetime or 'YYYY-MM-DD' text; None when it is not one."""
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    text = ("" if v is None else str(v)).strip()[:10]
    try:
        return dt.date.fromisoformat(text)
    except ValueError:
        return None


def clean_status(value):
    """Always one of STATUSES; anything unknown counts as Active."""
    text = ("" if value is None else str(value)).strip().lower()
    for st in STATUSES:
        if st.lower() == text or st.lower().replace(" ", "") == text.replace(" ", ""):
            return st
    return STATUS_ACTIVE


def _up(ref):
    return ("" if ref is None else str(ref)).strip().upper()


def clean_links(links):
    """[(ref, type, to)] without blanks, self links, unknown types or duplicates."""
    out, seen = [], set()
    for ref, kind, to in links:
        ref, to = ("" if ref is None else str(ref)).strip(), ("" if to is None else str(to)).strip()
        if not ref or not to or _up(ref) == _up(to) or kind not in LINK_TYPES:
            continue
        key = (_up(ref), kind, _up(to))
        if key not in seen:
            seen.add(key)
            out.append((ref, kind, to))
    return out


def would_create_cycle(links, ref, to):
    """True when 'ref depends on to' would make a circle of Depends-on links."""
    needs = {}
    for a, kind, b in links:
        if kind == LINK_DEP:
            needs.setdefault(_up(a), set()).add(_up(b))
    needs.setdefault(_up(ref), set()).add(_up(to))
    stack, seen = [_up(to)], set()
    while stack:
        cur = stack.pop()
        if cur == _up(ref):
            return True
        if cur in seen:
            continue
        seen.add(cur)
        stack.extend(needs.get(cur, ()))
    return False


def link_conflicts(projects, links):
    """Depends-on links where the project starts before the project it needs has finished.
    Returns [{'ref', 'needs', 'days'}] (days = how many days earlier it starts)."""
    info = {_up(p["Reference"]): p for p in projects}
    out = []
    for ref, kind, to in clean_links(links):
        if kind != LINK_DEP:
            continue
        a, b = info.get(_up(ref)), info.get(_up(to))
        if not a or not b or clean_status(b.get("Status")) == STATUS_DONE:
            continue
        start, end = to_date(a.get("StartDate")), to_date(b.get("Deadline"))
        if start and end and start < end:
            out.append({"ref": a["Reference"], "needs": b["Reference"], "days": (end - start).days})
    return out


def compute_cpm(projects, links):
    """Critical path over the Depends-on links of projects that are not Completed.

    A project cannot start before its own Start Date, nor before the projects it depends on
    have finished. Its duration is Deadline minus Start Date (0 when it has no Start Date).
    Float = days a project can slip without moving the finish of its chain.

    projects: dicts with Reference, StartDate, Deadline, Status.  links: [(ref, type, to)].
    Returns {'cycle': [refs] or None, 'nodes': {UPPER_REF: node}, 'groups': [group]} where a
    node has ref, start, end, dur, es, ef, ls, lf, float, slip, crit and a group has refs,
    critical, planned_finish, projected_finish, slip."""
    nodes = {}
    for p in projects:
        end = to_date(p.get("Deadline"))
        if clean_status(p.get("Status")) == STATUS_DONE or end is None:
            continue
        start = to_date(p.get("StartDate")) or end
        if start > end:
            start = end
        nodes[_up(p["Reference"])] = {"ref": p["Reference"], "start": start.toordinal(),
                                      "end": end.toordinal(), "dur": (end - start).days,
                                      "pred": [], "succ": []}
    linked = set()
    for ref, kind, to in clean_links(links):
        a, b = _up(ref), _up(to)
        if kind == LINK_DEP and a in nodes and b in nodes:
            nodes[a]["pred"].append(b)
            nodes[b]["succ"].append(a)
            linked.update((a, b))
    ids = sorted(linked)
    indeg = {i: len(nodes[i]["pred"]) for i in ids}
    queue = [i for i in ids if indeg[i] == 0]
    order = []
    while queue:
        cur = queue.pop(0)
        order.append(cur)
        for nxt in nodes[cur]["succ"]:
            indeg[nxt] -= 1
            if indeg[nxt] == 0:
                queue.append(nxt)
    if len(order) < len(ids):
        return {"cycle": [nodes[i]["ref"] for i in ids if i not in order], "nodes": {}, "groups": []}
    for i in order:
        n = nodes[i]
        es = max([n["start"]] + [nodes[p]["ef"] for p in n["pred"]])
        n["es"], n["ef"] = es, es + n["dur"]
        n["slip"] = n["ef"] - n["end"]
    parent = {i: i for i in ids}

    def root(x):
        while parent[x] != x:
            x = parent[x]
        return x
    for i in ids:
        for nxt in nodes[i]["succ"]:
            parent[root(nxt)] = root(i)
    finish = {}
    for i in ids:
        r = root(i)
        finish[r] = max(finish.get(r, 0), nodes[i]["ef"])
    for i in reversed(order):
        n = nodes[i]
        lf = min([finish[root(i)]] + [nodes[s]["ls"] for s in n["succ"]])
        n["lf"], n["ls"] = lf, lf - n["dur"]
        n["float"] = n["ls"] - n["es"]
        n["crit"] = n["float"] == 0
    groups = {}
    for i in order:
        groups.setdefault(root(i), []).append(i)
    out = []
    for r, members in groups.items():
        members.sort(key=lambda i: (nodes[i]["es"], i))
        planned = max(nodes[i]["end"] for i in members)
        out.append({"refs": [nodes[i]["ref"] for i in members],
                    "critical": [nodes[i]["ref"] for i in members if nodes[i]["crit"]],
                    "planned_finish": dt.date.fromordinal(planned),
                    "projected_finish": dt.date.fromordinal(finish[r]),
                    "slip": finish[r] - planned})
    out.sort(key=lambda g: g["projected_finish"])
    for i in ids:
        n = nodes[i]
        n["planned_start"], n["planned_end"] = dt.date.fromordinal(n["start"]), dt.date.fromordinal(n["end"])
        n["proj_start"], n["proj_end"] = dt.date.fromordinal(n["es"]), dt.date.fromordinal(n["ef"])
    return {"cycle": None, "nodes": {i: nodes[i] for i in ids}, "groups": out}


# =========================================================
# QUICK START GUIDE
# =========================================================
def quick_start_steps(windows, project_mode=False):
    """[(title, text)] for the Quick Start Guide, written for the current system."""
    if windows:
        mail = ("Settings > Mail Account. Choose Outlook (installed on this computer, no password "
                "needed) or an IMAP mail account.")
        security = ("Settings > Security. Attachments are scanned with Windows Defender before they "
                    "are saved. A file with a threat is never saved.")
    else:
        mail = ("Settings > Mail Account. Choose a provider preset, then enter the address and an app "
                "password if the provider asks for one. Use Test connection.")
        security = ("Settings > Security. Attachments are scanned with ClamAV before they are saved. "
                    "Use Update virus definitions when it asks for them.")
    steps = [
        ("Create or open the database",
         "File menu. GrepMail keeps its records in GrepMail.db and writes GrepMail.xlsx next to it for "
         "viewing. The Excel file can stay open."),
        ("Connect the mail account", mail),
        ("Add your references",
         "References page. A reference is the code that appears in the email subject. Enter it with the "
         "mail folder to watch and the folder on this computer where attachments are saved. "
         "File > Import References and Keywords brings in an existing list."),
        ("Set the body keywords and exclusion words",
         "Body Keywords: the sender's new text must contain one of them. Exclusion words (Subject Rules "
         "page): an email whose subject contains one is never saved."),
        ("Choose the file name format",
         "Subject Rules page. Pick the separators and the format, then check the live preview of the "
         "saved file name."),
        ("Check security", security),
    ]
    if project_mode:
        steps.append(("Organize your projects (optional)",
                      "References page: project name, owner, category, status, start date and links "
                      "between projects. The Dashboard shows them on a timeline with the critical path. "
                      "Settings > Project Management turns each part on or off."))
    else:
        steps.append(("Project management (optional)",
                      "Settings > Project Management adds project fields, links between projects and a "
                      "Dashboard. It is off until you turn it on, and GrepMail works exactly as before "
                      "without it."))
    steps.append(("Start monitoring",
                  "Press Start Monitoring. Then review Summary, Saved Files, Unmatched and the logs."))
    return steps


QUICK_START_PAGES = [
    ("References", "The codes to look for, where to watch and where to save."),
    ("Body Keywords", "Words the sender's new text must contain."),
    ("Subject Rules", "Separators, file name format and exclusion words."),
    ("Settings", "Mail account, security, startup and interface."),
    ("Summary", "Counts and a status line for every reference."),
    ("Saved Files", "Every attachment that was saved."),
    ("Unmatched", "Emails that looked like project mail but matched no reference."),
    ("Logs", "Email, custom, processing and monitor history."),
]
QUICK_START_PAGES_PROJECT = [("Dashboard", "Projects on a timeline with links and the critical path.")]

# =========================================================
# HOVER TIPS (key -> text)
# =========================================================
TIPS = {
    "reference": "The code that appears in the email subject. Emails containing it are saved to this reference's folder.",
    "scope": "Subfolders only is the default. Inbox only reads just the Inbox, and then no folder is chosen.",
    "mailfolder": "The mailbox folder to watch. The folders inside it are read as well.",
    "localpath": "The folder on this computer where the attachments of this reference are saved.",
    "deadline": "Optional. Drives Days Left and the due-soon and past-deadline warnings.",
    "add_update": "Adds the reference, or updates it when the code already exists.",
    "check_folders": "Tests every Local Path and fills the Local Path Status column.",
    "create_folders": "Creates the Local Path folders that do not exist yet.",
    "keyword": "A word that must appear in the sender's new text. Quoted and forwarded text is not searched.",
    "exclusion": "An email whose subject contains this word is never saved.",
    "separators": "Text between the sender name and the reference in the subject. Spaces around it are ignored.",
    "file_format": "How saved files are named. Use {Sender} {Reference} {Date} {Attachment Name}.",
    "poll": "How often GrepMail looks for new mail, in seconds.",
    "warn_days": "How many days before a deadline a reference is shown as due soon.",
    "regex": "Optional. A pattern that spots reference-like codes so unknown ones appear in Unmatched.",
    "phrases": "Optional. Wording that marks an email as project mail even without a known reference.",
    "scan_root": "Also reads Inbox mail that matched no reference so it can appear in Unmatched.",
    "provider": "Where mail is read from: the installed Outlook program or an IMAP account.",
    "password": "Stored in the system's secure store, never in the database.",
    "scan": "Every attachment is scanned before it is saved.",
    "require_scan": "When no scanner is available, files are held back instead of saved.",
    "macro": "What to do with macro-enabled Office files: allow, allow and flag, or block.",
    "start_monitoring": "Starts watching the mailbox. References with any status are watched.",
    "hover_tips": "Shows these short explanations when the pointer rests on a control.",
    "show_guide": "Opens the Quick Start Guide once after a new database is created.",
    "pm_master": "Adds project fields, links and the Dashboard. Off keeps GrepMail exactly as before.",
    "pm_fields": "Project name, owner, category, status, notes and start date for each reference.",
    "pm_links": "Links between projects and the Dashboard timeline. Needs project fields.",
    "pm_cpm": "Critical path and float calculated from the links. Needs links.",
    "project_name": "Optional. A short name so the code is easy to recognize.",
    "owner": "Optional. The person or role responsible for this project.",
    "category": "Optional. A group such as department or site. Type a new one to create it.",
    "status": "Active, On Hold or Completed. It changes what the list shows. Emails are still saved for every status.",
    "start_date": "Optional. With the deadline it draws the project bar on the Dashboard.",
    "notes": "Optional free text, kept in the database and the Excel view.",
    "link_type": "Depends on: needs the other project to finish first. Related to: they affect each other. Part of: a sub-project.",
    "link_to": "The other project to link to.",
    "link_add": "Adds the link. It is saved with the project.",
    "show_completed": "Completed projects are hidden by default. They are still watched for emails.",
    "filter_status": "Show only projects with this status.",
    "filter_category": "Show only one category.",
    "dash_cpm": "Highlights the chain of linked projects that decides the finish date.",
    "dash_zoom": "Changes how wide the timeline is drawn.",
}
