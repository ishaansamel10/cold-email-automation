#!/usr/bin/env python3
"""
Local web UI for the cold email sender.

    python3 server.py        then open http://127.0.0.1:8765

Only listens on 127.0.0.1, so nothing outside your Mac can reach it.
Sends through the Outlook Mac app, using send_emails.py.
"""

import io
import base64
import json
import random
import re
import os
import shutil
import subprocess
import threading
import time
import uuid
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from send_emails import (ATTACHMENT_SLOTS, REPLY_OPTIONS, already_sent, body_to_html, current_file,
                         log_result, outlook_address, parse_contacts, personalize, read_log, send_via_outlook_app,
                         sent_today, set_reply)
import followups as fu

HERE = Path(__file__).parent
LOG_PATH = HERE / "sent_log.csv"
INDEX = HERE / "static" / "index.html"
PORT = int(os.environ.get("PORT", 8765))
MAX_FILE_BYTES = 10 * 1024 * 1024
LABELS = {"resume": "resume", "cover_letter": "cover letter"}
OPTIONAL_SLOTS = {"cover_letter"}   # attached if uploaded, never required

job_lock = threading.Lock()
job = {"running": False, "stop": False, "total": 0, "sent": 0, "failed": 0, "skipped": 0, "events": [],
       "next_at": None, "label": ""}
fu_state = {"last_reminder": 0}   # when the last "follow-ups due" notification was shown
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
_me = {}   # cached Outlook address
CONFIG_PATH = HERE / "config.json"   # personal settings; not committed to git


def load_config():
    try:
        return json.loads(CONFIG_PATH.read_text())
    except (FileNotFoundError, ValueError):
        return {}


def save_config(**changes):
    cfg = {**load_config(), **changes}
    CONFIG_PATH.write_text(json.dumps(cfg, indent=2) + "\n")
    return cfg


class InputError(Exception):
    pass


def parse_csv(text):
    try:
        return parse_contacts(io.StringIO(text.lstrip("﻿")))
    except ValueError as e:
        raise InputError(str(e))


def display_name(c):
    return c.get("name") or " ".join(filter(None, [c.get("first_name"), c.get("last_name")]))


def fill(template, row, what):
    template, row = personalize(template, row)
    try:
        return template.format_map(row)
    except KeyError as e:
        raise InputError(f"The {what} uses {{{e.args[0]}}} but the CSV has no '{e.args[0]}' column.")
    except (ValueError, IndexError):
        raise InputError(f"The {what} has a stray {{ or }}. Use {{{{ and }}}} for literal braces.")


def build(data):
    """Turn the form data into the list of emails to send."""
    subject, body = (data.get("subject") or "").strip(), data.get("body") or ""
    if not subject:
        raise InputError("Subject is empty.")
    if not body.strip():
        raise InputError("Email body is empty.")
    company, position = (data.get("company") or "").strip(), (data.get("position") or "").strip()
    contacts, columns = parse_csv(data.get("csv") or "")
    for c in contacts:
        # The Company / Position boxes win; otherwise use a CSV column if there is one.
        c["company"] = company or c.get("company", "")
        c["position"] = position or c.get("position", "")
    done = already_sent(LOG_PATH) if data.get("skip_sent", True) else set()
    todo = [c for c in contacts if c["email"].lower() not in done]
    followup = data.get("followup") or {}
    fu_template = followup.get("body", "").strip() if followup.get("enabled") else ""
    if followup.get("enabled") and not fu_template:
        raise InputError("The follow-up text is empty. Write one, or untick the follow-up option.")
    emails = []
    for c in todo:
        e = {"to": c["email"], "name": display_name(c), "title": c.get("role") or c.get("title", ""),
             "company": c["company"], "position": c["position"],
             "subject": fill(subject, c, "subject"), "body": fill(body, c, "body")}
        e["html"] = body_to_html(e["body"])   # used by the preview
        if fu_template:
            e["followup_body"] = fill(fu_template, c, "follow-up")
            e["followup_subject"] = fu.subject_for(e["subject"])
            e["followup_html"] = fu.html_for({"body": e["followup_body"], "original_body": e["body"],
                                              "original_time": datetime.now().isoformat(timespec="seconds")})
        emails.append(e)
    no_name = sum(1 for c in todo if not c.get("first_name"))
    return {"columns": columns, "total": len(contacts), "sent_today": sent_today(LOG_PATH), "no_name": no_name,
            "skipped": len(contacts) - len(todo), "emails": emails, "prior": prior_contact(company)}


def pacing(data):
    """Random wait range from the form, kept to sane values."""
    lo = min(max(float(data.get("min_delay", 20) or 0), 0), 3600)
    hi = min(max(float(data.get("max_delay", 60) or 0), lo), 3600)
    return lo, hi


def resolve_attachments(data):
    wanted = data.get("attach", {})     # e.g. {"resume": true, "cover_letter": false}
    attachments = []
    for slot in ATTACHMENT_SLOTS:
        if wanted.get(slot):
            f = current_file(slot)
            if not f and slot in OPTIONAL_SLOTS:
                continue
            if not f:
                raise InputError(f"No {LABELS[slot]} uploaded. Upload one, or untick 'Attach {LABELS[slot]}'.")
            attachments.append(f)
    return attachments


def followup_files(data, attachments):
    """Which files to attach to the follow-ups: the resume again, if asked for."""
    resume = current_file("resume")
    if (data.get("followup") or {}).get("attach_resume") and resume and resume in attachments:
        return [resume]
    return []


def prior_contact(company):
    """What you've already sent to this company, for the 'emailed before' warning."""
    if not company:
        return None
    rows = [r for r in read_log(LOG_PATH)
            if r["status"] == "sent" and r["company"].strip().lower() == company.lower()]
    if not rows:
        return None
    positions = sorted({r["position"] for r in rows if r["position"]})
    return {"count": len({r["email"].lower() for r in rows}), "last": rows[-1]["timestamp"],
            "positions": positions}


def file_info(slot):
    f = current_file(slot)
    return {"name": f.name, "size": f.stat().st_size} if f else None


def all_files():
    return {slot: file_info(slot) for slot in ATTACHMENT_SLOTS}


def save_file(slot, data):
    name = re.sub(r"[^\w.\- ()]+", "_", Path(data.get("name", "")).name).strip(" .")
    if not name:
        raise InputError("The file has no name.")
    try:
        content = base64.b64decode(data.get("data", ""), validate=True)
    except ValueError:
        raise InputError("Couldn't read the uploaded file.")
    if not content:
        raise InputError("The file is empty.")
    if len(content) > MAX_FILE_BYTES:
        raise InputError("The file is over 10 MB.")
    folder = ATTACHMENT_SLOTS[slot]
    folder.mkdir(exist_ok=True)
    delete_file(slot)          # keep only one file per slot
    (folder / name).write_bytes(content)


def delete_file(slot):
    folder = ATTACHMENT_SLOTS[slot]
    if folder.exists():
        for f in folder.iterdir():
            if f.is_file():
                f.unlink()


def guarded(fn, on_done=None):
    try:
        fn()
    except Exception as ex:      # never leave the job stuck as "running"
        job["events"].append({"type": "failed", "text": f"Send stopped by an error: {ex}"})
    finally:
        fu.cleanup_files()
        job["running"] = False
        job["next_at"] = None
        if on_done:
            on_done()


def run_job(emails, min_delay, max_delay, attachments, on_done=None, fu_files=()):
    guarded(lambda: _run_job(emails, min_delay, max_delay, attachments, fu_files), on_done)


def wait_between(min_delay, max_delay):
    # Random wait so the emails don't go out on a fixed beat.
    # Sleep in small steps so Stop takes effect quickly.
    end = time.time() + random.uniform(min_delay, max_delay)
    job["next_at"] = end
    while time.time() < end and not job["stop"]:
        time.sleep(0.1)
    job["next_at"] = None


def _run_job(emails, min_delay, max_delay, attachments, fu_files=()):
    att_names = ", ".join(Path(a).name for a in attachments)
    bid, fu_copies = fu.new_batch(fu_files) if any(e.get("followup_body") for e in emails) else (None, [])
    try:
        _send_all(emails, min_delay, max_delay, attachments, att_names, bid, fu_copies)
    finally:
        if bid:
            fu.release(bid)


def _send_all(emails, min_delay, max_delay, attachments, att_names, bid, fu_copies):
    for i, e in enumerate(emails, 1):
        if job["stop"]:
            job["events"].append({"type": "info", "text": "Stopped by you."})
            break
        try:
            send_via_outlook_app(e["to"], e["subject"], e["body"], attachments)
            row = log_result(LOG_PATH, e["to"], "sent", **details(e, att_names))
            if e.get("followup_body"):
                fu.add(bid, row, e["followup_body"], e["body"], fu_copies)
            job["sent"] += 1
            job["events"].append({"type": "sent", "text": e["to"]})
        except Exception as ex:
            log_result(LOG_PATH, e["to"], "failed", str(ex), **details(e, att_names))
            job["failed"] += 1
            job["events"].append({"type": "failed", "text": f"{e['to']}: {ex}"})
        if i < len(emails):
            wait_between(min_delay, max_delay)
    job["events"].append({"type": "info", "text": f"Done: {job['sent']} sent, {job['failed']} failed."})
    if bid and job["sent"]:
        due = datetime.fromtimestamp(time.time() + fu.FOLLOWUP_SECONDS).strftime("%a %b %-d")
        job["events"].append({"type": "info", "text": f"You'll be reminded to follow up on {due} (one week after each email)."})


# --- Follow-ups --------------------------------------------------------------------
def remind_due_followups():
    """Notify when follow-ups become due, then once a day while they're still waiting. Never sends."""
    due = fu.due_now()
    if not due:
        return
    fresh = [it for it in due if not it.get("notified")]
    if not fresh and time.time() - fu_state["last_reminder"] < 24 * 3600:
        return
    counts = {}
    for it in due:
        counts[it["company"] or "No company"] = counts.get(it["company"] or "No company", 0) + 1
    fu.notify("Follow-ups due", ", ".join(f"{c} ({n})" for c, n in counts.items()) +
              f". Open http://127.0.0.1:{PORT} to review and send.")
    for it in fresh:
        fu.update(it["id"], notified=True)
    fu_state["last_reminder"] = time.time()


def start_followups(company):
    """Send the due follow-ups for one company, when you click Send."""
    items = [it for it in fu.due_now() if it["company"].strip().lower() == company.strip().lower()]
    if not items:
        raise InputError(f"No follow-ups are due for {company}.")
    with job_lock:
        if job["running"]:
            raise InputError("A send is already running. Try again when it finishes.")
        job.update(running=True, stop=False, total=len(items), sent=0, failed=0, skipped=0, events=[], next_at=None,
                   label=f"Follow-ups for {items[0]['company'] or 'your contacts'}")
    threading.Thread(target=guarded, args=(lambda: _run_followups(items),), daemon=True).start()
    return len(items)


def _run_followups(items):
    companies = ", ".join(sorted({it["company"] for it in items if it["company"]})) or "your contacts"
    job["events"].append({"type": "info", "text": f"Follow-ups due for {len(items)} "
                          f"{'person' if len(items) == 1 else 'people'} at {companies}. Checking your inbox for replies first…"})
    since = min(datetime.fromisoformat(it["original_time"]).timestamp() for it in items)
    replied = fu.replied_addresses(since)
    if replied is None:
        job["events"].append({"type": "failed", "text": "Couldn't check your Outlook inbox, so no follow-ups were sent. "
                              "Make sure Outlook is open, then click Send follow-ups again."})
        return
    rows = {r["id"]: r for r in read_log(LOG_PATH)}
    first = True
    for it in items:
        if job["stop"]:
            job["events"].append({"type": "info", "text": "Stopped by you. The rest are still due; "
                                  "send or dismiss them from the reminder banner."})
            break
        row = rows.get(it["row_id"], {})
        status = row.get("reply", "")
        if status not in ("", "No reply"):
            fu.update(it["id"], status="skipped", reason=f"Marked {status}")
            job["skipped"] += 1
            job["events"].append({"type": "info", "text": f"Skipped {it['email']} (marked {status})."})
            continue
        if it["email"].lower() in replied:
            fu.update(it["id"], status="skipped", reason="Replied")
            if row and not status:
                set_reply(LOG_PATH, it["row_id"], "Replied")
            job["skipped"] += 1
            job["events"].append({"type": "info", "text": f"Skipped {it['email']}: they replied 🎉"})
            continue
        if not first:
            wait_between(20, 60)
            if job["stop"]:
                continue        # handled at the top of the loop
        first = False
        files = [f for f in it["files"] if Path(f).exists()]
        subject = fu.subject_for(it["original_subject"])
        info = dict(company=it["company"], position=it["position"], name=it["name"], title=it["title"],
                    subject=subject, attachments=", ".join(Path(f).name for f in files), kind="follow-up")
        try:
            send_via_outlook_app(it["email"], subject, it["body"], files, html=fu.html_for(it))
            log_result(LOG_PATH, it["email"], "sent", **info)
            fu.update(it["id"], status="sent", sent_at=time.time())
            job["sent"] += 1
            job["events"].append({"type": "sent", "text": f"↩ follow-up to {it['email']}"})
        except Exception as ex:
            log_result(LOG_PATH, it["email"], "failed", str(ex), **info)
            fu.update(it["id"], status="failed", reason=str(ex))
            job["failed"] += 1
            job["events"].append({"type": "failed", "text": f"{it['email']}: {ex}"})
    job["events"].append({"type": "info", "text": f"Follow-ups done: {job['sent']} sent, "
                          f"{job['skipped']} skipped (replied), {job['failed']} failed."})


def setup_followups(data):
    """Queue follow-ups for an earlier batch (e.g. one sent before this feature existed)."""
    company = (data.get("company") or "").strip()
    template = data.get("body", "").strip()
    if not company:
        raise InputError("Which company?")
    if not template:
        raise InputError("The follow-up text is empty.")
    have = fu.by_row()
    todo = [r for r in read_log(LOG_PATH) if r["status"] == "sent" and not r["kind"]
            and r["company"].strip().lower() == company.lower()
            and r["id"] not in have and r["reply"] in ("", "No reply")]
    if not todo:
        raise InputError(f"Everyone at {company} already has a follow-up or has replied.")
    resume = current_file("resume")
    if data.get("attach_resume") and not resume:
        raise InputError("Upload your resume first, or untick 'Attach resume again'.")
    bid, copies = fu.new_batch([resume] if data.get("attach_resume") else [])
    first_due = None
    for r in todo:
        parts = r["name"].split()
        ctx = {"first_name": parts[0] if parts else "", "last_name": " ".join(parts[1:]), "name": r["name"],
               "company": r["company"], "position": r["position"], "role": r["title"], "title": r["title"],
               "email": r["email"]}
        body = fill(template, ctx, "follow-up")
        try:
            sent_at = datetime.fromisoformat(r["timestamp"]).timestamp()
        except ValueError:
            sent_at = time.time()
        due = max(sent_at + fu.FOLLOWUP_SECONDS, time.time() + 60)
        fu.add(bid, r, body, "", copies, due=due)
        first_due = due if first_due is None else min(first_due, due)
    update_keep_awake()
    return {"count": len(todo), "first_due": first_due}


# --- Scheduled batches -------------------------------------------------------
# Each batch is saved in scheduled/<id>/ : job.json (everything from the form) plus
# copies of the attachments, so later changes on the page don't affect it.
SCHEDULE_DIR = HERE / "scheduled"
_sched_lock = threading.Lock()
_caffeinate = {"proc": None}


def fmt_time(ts):
    return datetime.fromtimestamp(ts).strftime("%a %b %-d, %-I:%M %p")


def list_schedules():
    jobs = []
    for f in SCHEDULE_DIR.glob("*/job.json"):
        try:
            jobs.append(json.loads(f.read_text()))
        except ValueError:
            pass
    return sorted(jobs, key=lambda s: s["run_at"])


def save_schedule(s):
    (SCHEDULE_DIR / s["id"] / "job.json").write_text(json.dumps(s, indent=2))


def public_schedule(s):
    return {k: s.get(k) for k in ("id", "run_at", "company", "position", "count", "attachments", "status", "error", "now")}


def create_schedule(data, now=False):
    """now=True is the Send button: start right away, or after the batch that's sending."""
    plan = build(data)
    if not (data.get("company") or "").strip():
        raise InputError("Enter the company name, so this batch shows up in your history.")
    if not plan["emails"]:
        raise InputError("Nobody to send to (everyone in the CSV was already sent).")
    if now:
        run_at = time.time()
    else:
        try:
            run_at = float(data.get("run_at"))
        except (TypeError, ValueError):
            raise InputError("Pick a date and time.")
        if run_at < time.time() + 30:
            raise InputError("Pick a time in the future.")
    attachments = resolve_attachments(data)
    sid = uuid.uuid4().hex[:8]
    folder = SCHEDULE_DIR / sid
    copies, fu_copy = [], []
    fu_wanted = followup_files(data, attachments)
    for i, a in enumerate(attachments):
        dest = folder / f"file{i}" / Path(a).name   # one folder each, so names can't clash
        dest.parent.mkdir(parents=True)
        shutil.copy2(a, dest)
        copies.append(str(dest.relative_to(folder)))
        if a in fu_wanted:
            fu_copy.append(copies[-1])
    s = {"followup_files": fu_copy, "now": now, "id": sid, "run_at": run_at, "created": time.time(), "status": "waiting", "error": "",
         "company": (data.get("company") or "").strip(), "position": (data.get("position") or "").strip(),
         "count": len(plan["emails"]), "attachments": [Path(c).name for c in copies], "files": copies,
         "payload": {k: data.get(k) for k in ("csv", "subject", "body", "company", "position",
                                              "min_delay", "max_delay", "skip_sent", "followup")}}
    folder.mkdir(parents=True, exist_ok=True)
    save_schedule(s)
    update_keep_awake()
    return s


def cancel_schedule(sid):
    folder = SCHEDULE_DIR / sid
    if not re.fullmatch(r"[0-9a-f]{8}", sid) or not folder.exists():
        raise InputError("That scheduled batch no longer exists.")
    s = json.loads((folder / "job.json").read_text())
    if s["status"] == "running":
        raise InputError("This batch is already sending. Use Stop instead.")
    shutil.rmtree(folder)
    update_keep_awake()


def start_due_schedules():
    """Start the earliest batch whose time has come, if nothing else is sending."""
    now = time.time()
    for s in list_schedules():
        if s["status"] != "waiting" or s["run_at"] > now:
            continue
        folder = SCHEDULE_DIR / s["id"]
        try:
            plan = build(s["payload"])          # re-checked now, so anyone emailed since is skipped
            files = [folder / f for f in s["files"]]
            for f in files:
                if not f.exists():
                    raise InputError(f"Attachment copy missing: {f.name}")
        except Exception as e:                  # a broken batch must never block the queue
            s.update(status="failed", error=str(e)); save_schedule(s)
            continue
        with job_lock:
            if job["running"]:
                return                          # try again once the current send finishes
            job.update(running=True, stop=False, total=len(plan["emails"]),
                       sent=0, failed=0, skipped=0, events=[], next_at=None, label=s["company"])
        late = now - s["run_at"]
        if s.get("now"):
            if late > 5:
                job["events"].append({"type": "info", "text": f"Queued batch for {s['company']} started."})
        else:
            label = f"Scheduled batch for {s['company']} ({fmt_time(s['run_at'])}) started"
            job["events"].append({"type": "info", "text": label + (f", {round(late / 60)} min late." if late > 120 else ".")})
        s["status"] = "running"; save_schedule(s)
        if not plan["emails"]:
            job["events"].append({"type": "info", "text": "Everyone in it was already emailed."})
        lo, hi = pacing(s["payload"])

        def done(folder=folder):
            shutil.rmtree(folder, ignore_errors=True)
            update_keep_awake()
            start_due_schedules()       # next batch in the queue, straight away
        fu_files = [folder / f for f in s.get("followup_files", [])]
        threading.Thread(target=run_job, args=(plan["emails"], lo, hi, files, done, fu_files), daemon=True).start()
        return


def update_keep_awake():
    """Stop the Mac from idle-sleeping while a batch is scheduled or sending."""
    with _sched_lock:
        needed = job["running"] or any(s["status"] in ("waiting", "running") for s in list_schedules())
        proc = _caffeinate["proc"]
        if needed and (proc is None or proc.poll() is not None):
            try:
                _caffeinate["proc"] = subprocess.Popen(["caffeinate", "-is", "-w", str(os.getpid())])
            except OSError:
                pass
        elif not needed and proc and proc.poll() is None:
            proc.terminate()
            _caffeinate["proc"] = None


def scheduler_loop():
    # A batch marked "running" when the server stopped never finished: run it again
    # (people it already reached are skipped).
    for s in list_schedules():
        if s["status"] == "running":
            s["status"] = "waiting"; save_schedule(s)
    while True:
        try:
            start_due_schedules()
            remind_due_followups()
            update_keep_awake()
        except Exception as e:
            print("scheduler:", e)
        time.sleep(10)


def details(e, att_names):
    return dict(company=e["company"], position=e["position"], name=e["name"], title=e["title"],
                subject=e["subject"], attachments=att_names)


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def reply(self, status, payload):
        body = json.dumps(payload).encode()
        self.send_response(status)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_json(self):
        length = int(self.headers.get("Content-Length", 0))
        if length > MAX_FILE_BYTES * 2:
            raise InputError("Request too large.")
        return json.loads(self.rfile.read(length) or b"{}")

    def do_GET(self):
        if self.path == "/":
            body = INDEX.read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Cache-Control", "no-store")   # always load the latest page
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif self.path == "/api/history":
            fmap = fu.by_row()
            rows = read_log(LOG_PATH)[::-1]
            for r in rows:
                r["followup"] = fmap.get(r["id"])
            self.reply(200, {"rows": rows, "reply_options": REPLY_OPTIONS})
        elif self.path == "/api/followups":
            self.reply(200, {"groups": fu.summary(), "due": fu.due_groups()})
        elif self.path == "/api/history/export":
            body = LOG_PATH.read_bytes() if LOG_PATH.exists() else b""
            self.send_response(200)
            self.send_header("Content-Type", "text/csv; charset=utf-8")
            self.send_header("Content-Disposition", 'attachment; filename="cold_email_history.csv"')
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif self.path == "/api/files":
            self.reply(200, all_files())
        elif self.path == "/api/status":
            status = {k: job[k] for k in ("running", "total", "sent", "failed", "skipped", "events", "label")}
            status["next_in"] = max(0, round(job["next_at"] - time.time())) if job["next_at"] else None
            self.reply(200, status)
        elif self.path == "/api/schedule":
            self.reply(200, {"scheduled": [public_schedule(s) for s in list_schedules()]})
        elif self.path == "/api/settings":
            cfg = load_config()
            self.reply(200, {"test_address": cfg.get("test_address", ""),
                             "followup_body": cfg.get("followup_body") or fu.DEFAULT_TEMPLATE,
                             "followup_default": fu.DEFAULT_TEMPLATE,
                             "followup_enabled": cfg.get("followup_enabled", True),
                             "followup_attach_resume": cfg.get("followup_attach_resume", True)})
        elif self.path == "/api/me":
            if not _me.get("address"):
                _me["address"] = outlook_address()
            self.reply(200, {"address": _me.get("address")})
        else:
            self.reply(404, {"error": "not found"})

    def do_POST(self):
        # Reject requests from other websites open in your browser.
        origin = self.headers.get("Origin")
        if origin and origin not in (f"http://127.0.0.1:{PORT}", f"http://localhost:{PORT}"):
            return self.reply(403, {"error": "forbidden origin"})
        try:
            data = self.read_json()
            if self.path == "/api/preview":
                return self.reply(200, build(data))
            if self.path == "/api/send":
                # Saved with its own copy of the attachments (like a scheduled batch), so you can
                # start over or change files right away. Starts now, or after the current batch.
                s = create_schedule(data, now=True)
                start_due_schedules()
                status = json.loads((SCHEDULE_DIR / s["id"] / "job.json").read_text())["status"]
                ahead = sum(1 for x in list_schedules() if x["status"] == "waiting" and x["id"] != s["id"]
                            and x["run_at"] <= s["run_at"])
                return self.reply(200, {"started": s["count"]} if status == "running"
                                  else {"queued": s["count"], "ahead": ahead})
            if self.path == "/api/schedule":
                return self.reply(200, public_schedule(create_schedule(data)))
            m = re.fullmatch(r"/api/schedule/([^/]+)/cancel", self.path)
            if m:
                cancel_schedule(m.group(1))
                return self.reply(200, {"ok": True})
            if self.path == "/api/test-send":
                # Send one email, exactly as built, to your own address. Not logged in History.
                to = data.get("test_to", "").strip()
                if not EMAIL_RE.match(to):
                    raise InputError("Enter a valid address to send the test to.")
                plan = build(data)
                if not plan["emails"]:
                    raise InputError("Nothing to preview, so nothing to test.")
                e = plan["emails"][min(max(int(data.get("index", 0)), 0), len(plan["emails"]) - 1)]
                attachments = resolve_attachments(data)
                try:
                    if data.get("kind") == "followup":
                        if not e.get("followup_body"):
                            raise InputError("Turn on the follow-up and write its text first.")
                        attachments = followup_files(data, attachments)
                        send_via_outlook_app(to, e["followup_subject"], e["followup_body"], attachments,
                                             html=e["followup_html"])
                    else:
                        send_via_outlook_app(to, e["subject"], e["body"], attachments)
                except InputError:
                    raise
                except Exception as ex:
                    raise InputError(f"Outlook couldn't send the test: {ex}")
                return self.reply(200, {"sent_to": to, "as": e["to"],
                                        "attachments": [Path(a).name for a in attachments]})
            # /api/files/<slot> uploads, /api/files/<slot>/delete removes
            parts = self.path.strip("/").split("/")
            if len(parts) in (3, 4) and parts[:2] == ["api", "files"] and parts[2] in ATTACHMENT_SLOTS:
                slot = parts[2]
                if len(parts) == 3:
                    save_file(slot, data)
                elif parts[3] == "delete":
                    delete_file(slot)
                else:
                    return self.reply(404, {"error": "not found"})
                return self.reply(200, all_files())
            if self.path == "/api/settings":
                changes = {}
                if "test_address" in data:
                    addr = data.get("test_address", "").strip()
                    if addr and not EMAIL_RE.match(addr):
                        raise InputError("That doesn't look like an email address.")
                    changes["test_address"] = addr
                for key in ("followup_body", "followup_enabled", "followup_attach_resume"):
                    if key in data:
                        changes[key] = data[key]
                cfg = save_config(**changes)
                return self.reply(200, {"test_address": cfg.get("test_address", "")})
            if self.path == "/api/followups/cancel":
                n = fu.cancel(company=data.get("company"))
                update_keep_awake()
                return self.reply(200, {"cancelled": n})
            if self.path == "/api/followups/send":
                return self.reply(200, {"started": start_followups(data.get("company", ""))})
            if self.path == "/api/followups/setup":
                return self.reply(200, setup_followups(data))
            if self.path == "/api/history/reply":
                try:
                    row = set_reply(LOG_PATH, data.get("id", ""), data.get("reply", ""))
                except ValueError as e:
                    raise InputError(str(e))
                return self.reply(200, row)
            if self.path == "/api/reset":
                # Start over: remove every uploaded file (resume and cover letter).
                # Safe during a send: every batch sends from its own copies.
                for slot in ATTACHMENT_SLOTS:
                    delete_file(slot)
                return self.reply(200, all_files())
            if self.path == "/api/stop":
                job["stop"] = True
                return self.reply(200, {"ok": True})
            self.reply(404, {"error": "not found"})
        except InputError as e:
            self.reply(400, {"error": str(e)})
        except Exception as e:
            self.reply(500, {"error": f"{type(e).__name__}: {e}"})


if __name__ == "__main__":
    print(f"Open http://127.0.0.1:{PORT}  (Ctrl+C to quit)")
    threading.Thread(target=scheduler_loop, daemon=True).start()
    ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
