"""
Follow-up reminders: a week after each email you're reminded (macOS notification + a banner on
the page) to follow up with anyone who hasn't replied. Nothing is sent until you click Send.

Stored in followups/followups.json (one item per person) with copies of the attachments in
followups/files/<batch id>/. When you send, the History reply status and the Outlook inbox are
checked first, so anyone who wrote back is skipped.
"""

import json
import re
import shutil
import subprocess
import threading
import time
import uuid
from datetime import datetime
from pathlib import Path

from send_emails import body_to_html

HERE = Path(__file__).parent
FOLLOWUP_DIR = HERE / "followups"
STORE = FOLLOWUP_DIR / "followups.json"
FILES_DIR = FOLLOWUP_DIR / "files"
FOLLOWUP_SECONDS = 7 * 24 * 3600        # exactly one week

DEFAULT_TEMPLATE = """Hi {first_name},

I wanted to follow up on my email below about the {position} opportunity at {company}. I'm still very interested and would really appreciate the chance to connect, even briefly.

Thank you for your time!"""

# Messages that don't count as a real reply.
AUTO_REPLY = re.compile(r"automatic reply|auto[- ]?reply|autoreply|out of (the )?office|ooo\b|away from (the )?office|"
                        r"on (vacation|leave)|undeliverable|delivery (has )?failed|delivery status|"
                        r"mail delivery|returned mail|not delivered", re.I)

_lock = threading.RLock()
_active = set()   # batches still sending: their files are in use even before any follow-up is queued


# --- storage -------------------------------------------------------------------
def load():
    with _lock:
        try:
            return json.loads(STORE.read_text())
        except (FileNotFoundError, ValueError):
            return []


def save(items):
    with _lock:
        FOLLOWUP_DIR.mkdir(exist_ok=True)
        tmp = STORE.with_suffix(".tmp")
        tmp.write_text(json.dumps(items, indent=1))
        tmp.replace(STORE)


def new_batch(files):
    """Start a batch: copy its attachments so later uploads don't change them. Returns (batch id, copies)."""
    bid = uuid.uuid4().hex[:8]
    with _lock:
        _active.add(bid)
    copies = []
    for i, f in enumerate(files):
        dest = FILES_DIR / bid / f"file{i}" / Path(f).name
        dest.parent.mkdir(parents=True)
        shutil.copy2(f, dest)
        copies.append(str(dest))
    return bid, copies


def release(bid):
    """The batch has finished sending; its files can be cleaned up once no follow-up needs them."""
    with _lock:
        _active.discard(bid)
    cleanup_files()


def add(bid, row, body, original_body, files, due=None):
    """Queue a follow-up for one sent email (row = its History row)."""
    item = {"id": uuid.uuid4().hex[:10], "batch": bid, "row_id": row["id"], "email": row["email"],
            "name": row["name"], "title": row["title"], "company": row["company"], "position": row["position"],
            "original_subject": row["subject"], "original_time": row["timestamp"],
            "original_body": original_body, "body": body, "files": files,
            "due": due if due is not None else time.time() + FOLLOWUP_SECONDS,
            "status": "pending", "reason": "", "sent_at": None}
    with _lock:
        items = load()
        items.append(item)
        save(items)
    return item


def update(item_id, **changes):
    with _lock:
        items = load()
        for it in items:
            if it["id"] == item_id:
                it.update(changes)
        save(items)


def cancel(company=None, batch=None, item_id=None):
    """Cancel pending follow-ups for a company, a batch or one person. Returns how many."""
    n = 0
    with _lock:
        items = load()
        for it in items:
            if it["status"] != "pending":
                continue
            if (company is not None and it["company"].strip().lower() == company.strip().lower()) or \
               (batch is not None and it["batch"] == batch) or (item_id is not None and it["id"] == item_id):
                it.update(status="cancelled", reason="Cancelled by you")
                n += 1
        save(items)
    cleanup_files()
    return n


def cleanup_files():
    """Delete attachment copies no pending follow-up needs any more."""
    with _lock:
        needed = {it["batch"] for it in load() if it["status"] == "pending"} | _active
        if FILES_DIR.exists():
            for d in FILES_DIR.iterdir():
                if d.is_dir() and d.name not in needed:
                    shutil.rmtree(d, ignore_errors=True)


def due_now():
    now = time.time()
    return sorted((it for it in load() if it["status"] == "pending" and it["due"] <= now), key=lambda it: it["due"])


def by_row():
    """History row id -> follow-up info, for the History tab."""
    return {it["row_id"]: {k: it[k] for k in ("status", "due", "reason", "sent_at")} for it in load()}


def summary():
    """Upcoming (not yet due) reminders grouped by company, soonest first."""
    now = time.time()
    groups = {}
    for it in load():
        if it["status"] != "pending" or it["due"] <= now:
            continue
        key = it["company"].strip().lower()
        g = groups.setdefault(key, {"company": it["company"], "position": it["position"],
                                    "count": 0, "next_due": it["due"], "last_due": it["due"]})
        g["count"] += 1
        g["next_due"] = min(g["next_due"], it["due"])
        g["last_due"] = max(g["last_due"], it["due"])
    return sorted(groups.values(), key=lambda g: g["next_due"])


def due_groups():
    """Follow-ups that are due now, grouped by company, with a sample to review."""
    groups = {}
    for it in due_now():
        key = it["company"].strip().lower()
        g = groups.setdefault(key, {"company": it["company"], "position": it["position"], "people": [],
                                    "first_sent": it["original_time"], "sample_subject": subject_for(it["original_subject"]),
                                    "sample_html": html_for(it), "sample_to": it["email"],
                                    "attachments": [Path(f).name for f in it["files"] if Path(f).exists()]})
        g["people"].append({"email": it["email"], "name": it["name"], "title": it["title"]})
    return sorted(groups.values(), key=lambda g: g["first_sent"])


def notify(title, message):
    """macOS notification (shows even when the page is closed, as long as the server runs)."""
    script = 'on run argv\n display notification (item 2 of argv) with title (item 1 of argv) sound name "Glass"\nend run'
    try:
        subprocess.run(["osascript", "-e", script, title, message], capture_output=True, timeout=20)
    except Exception:
        pass


# --- building the email ----------------------------------------------------------
def subject_for(original_subject):
    s = original_subject.strip()
    return s if re.match(r"^re:", s, re.I) else f"Re: {s}"


def html_for(item):
    """Follow-up text, then the original email quoted underneath (like a normal reply)."""
    html = body_to_html(item["body"])
    if not item.get("original_body"):
        return html
    try:
        when = datetime.fromisoformat(item["original_time"]).strftime("%a, %b %-d, %Y at %-I:%M %p")
    except ValueError:
        when = item["original_time"]
    quote = (f"<br><div style='color:#555'>On {when}, I wrote:</div>"
             f"<blockquote style='margin:4px 0 0 0;padding-left:12px;border-left:2px solid #ccc;color:#555'>"
             f"{body_to_html(item['original_body'])}</blockquote>")
    return html[:-len("</div>")] + quote + "</div>"


# --- reply detection ---------------------------------------------------------------
_INBOX_SCRIPT = """
on run argv
    set sinceDate to (current date) - (item 1 of argv as integer)
    set out to ""
    tell application "Microsoft Outlook"
        repeat with fld in {inbox, junk mail}
            repeat with m in (every message of fld whose time received > sinceDate)
                try
                    set out to out & (address of (sender of m)) & tab & (subject of m) & linefeed
                end try
            end repeat
        end repeat
    end tell
    return out
end run
"""


def replied_addresses(since_ts):
    """Lower-cased addresses that emailed you (inbox or junk) since since_ts, ignoring
    auto-replies and bounces. None if Outlook couldn't be checked."""
    seconds = max(60, int(time.time() - since_ts) + 3600)
    try:
        out = subprocess.run(["osascript", "-e", _INBOX_SCRIPT, str(seconds)],
                             capture_output=True, text=True, timeout=600)
    except subprocess.TimeoutExpired:
        return None
    if out.returncode != 0:
        return None
    replied = set()
    for line in out.stdout.splitlines():
        addr, _, subject = line.partition("\t")
        if addr and not AUTO_REPLY.search(subject):
            replied.add(addr.strip().lower())
    return replied
