#!/usr/bin/env python3
"""
Cold email sender: reads contacts from a CSV, fills in a template you wrote,
and sends each email through Outlook with a delay between sends.

No AI APIs. Only the Python standard library.

Usage:
    python3 send_emails.py --dry-run          # preview, sends nothing
    python3 send_emails.py                    # send via the Outlook Mac app
    python3 send_emails.py --method smtp      # send via Outlook SMTP instead
"""

import argparse
import csv
import html
import mimetypes
import os
import random
import re
import smtplib
import subprocess
import sys
import threading
import time
import uuid
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

HERE = Path(__file__).parent

# AppleScript that drives the Outlook desktop app. Values come in as argv,
# so quotes or special characters in the email can't break the script.
APPLESCRIPT = """
on run argv
    set toAddr to item 1 of argv
    set subj to item 2 of argv
    set htmlBody to item 3 of argv
    -- Any further arguments are files to attach.
    set attachFiles to {}
    repeat with i from 4 to (count of argv)
        set end of attachFiles to (POSIX file (item i of argv))
    end repeat
    tell application "Microsoft Outlook"
        set msg to make new outgoing message with properties {subject:subj, content:htmlBody}
        make new to recipient at msg with properties {email address:{address:toAddr}}
        repeat with f in attachFiles
            make new attachment at msg with properties {file:(contents of f)}
        end repeat
        send msg
    end tell
end run
"""


def load_template(path):
    """Template file: first line 'Subject: ...', a blank line, then the body."""
    text = Path(path).read_text(encoding="utf-8")
    first, _, rest = text.partition("\n")
    if not first.lower().startswith("subject:"):
        sys.exit(f"{path}: the first line must start with 'Subject:'")
    return first.split(":", 1)[1].strip(), rest.lstrip("\n")


# Header names accepted as the email column (after normalising).
EMAIL_COLUMNS = ("email", "email_id", "email_address", "e_mail", "e_mail_id",
                 "mail", "mail_id", "work_email", "emails")


def normalise_header(name):
    """'First Name' -> 'first_name', 'Email ID' -> 'email_id', ' E-mail ' -> 'e_mail'."""
    return re.sub(r"[^a-z0-9]+", "_", (name or "").strip().lower()).strip("_")


def parse_contacts(f):
    """Read a CSV file object. Returns (rows, columns); every row gets an 'email' key.
    Raises ValueError with a readable message if the CSV can't be used."""
    reader = csv.DictReader(f)
    columns = [normalise_header(h) for h in (reader.fieldnames or [])]
    if not columns:
        raise ValueError("The CSV is empty.")
    email_col = next((c for c in EMAIL_COLUMNS if c in columns), None)
    if not email_col:
        raise ValueError("Couldn't find an email column. Name it 'Email' or 'Email ID'. "
                         f"Found: {', '.join(columns)}")
    rows = []
    for raw in reader:
        row = {normalise_header(k): (v or "").strip() for k, v in raw.items() if k is not None}
        row["email"] = row.get(email_col, "")
        if row["email"]:
            rows.append(row)
    if not rows:
        raise ValueError("The CSV has no rows with an email address.")
    return rows, columns


def load_contacts(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        try:
            return parse_contacts(f)[0]
        except ValueError as e:
            sys.exit(f"{path}: {e}")


GREETING_WITH_NAME = re.compile(r"\b(Hi|Hello|Hey|Dear|Good (?:morning|afternoon|evening))(\s+)\{first_name\}", re.I)


def _no_name_greeting(m):
    word = m.group(1)
    if word.lower() == "dear":
        return f"{word} Hiring Team"          # Dear Hiring Team,
    if word.lower().startswith("good"):
        return word                           # Good morning,
    return f"{word} there"                    # Hi there, / Hello there,


def personalize(template, row):
    """Prepare a template and contact for filling in:
    - 'JANE' / 'jane' -> 'Jane' (mixed case like 'McDonald' is left alone)
    - no first name: 'Hi/Hello {first_name},' becomes 'Hi/Hello there,', 'Dear ...' becomes
      'Dear Hiring Team,' and 'Good morning {first_name},' becomes 'Good morning,'."""
    row = dict(row)
    for key in ("first_name", "last_name"):
        v = row.get(key, "")
        if v and (v.islower() or v.isupper()):
            row[key] = " ".join(w.capitalize() for w in v.split())
    if not row.get("first_name"):
        template = GREETING_WITH_NAME.sub(_no_name_greeting, template)
    return template, row


def fill(template, row):
    template, row = personalize(template, row)
    try:
        return template.format_map(row)
    except KeyError as e:
        sys.exit(f"Template uses {{{e.args[0]}}} but the CSV has no '{e.args[0]}' column.")


# --- Send history (sent_log.csv) -------------------------------------------
# One row per email attempt. "title" is the contact's job title (the Role column
# in your CSV); "position" is the job you're applying for; "reply" is set by you
# on the History page.
LOG_FIELDS = ["id", "timestamp", "company", "position", "name", "title", "email",
              "subject", "attachments", "status", "error", "reply", "kind"]   # kind: "" or "follow-up"
REPLY_OPTIONS = ["", "No reply", "Replied", "Interview", "Rejected"]
_log_lock = threading.RLock()


def _write_log(log_path, rows):
    tmp = Path(str(log_path) + ".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=LOG_FIELDS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)
    tmp.replace(log_path)       # atomic: never leaves a half-written log


def read_log(log_path):
    """All rows, oldest first. Upgrades an older log format in place."""
    with _log_lock:
        if not Path(log_path).exists():
            return []
        with open(log_path, newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            header = reader.fieldnames or []
            rows = [{k: (r.get(k) or "") for k in LOG_FIELDS} for r in reader]
        changed = header != LOG_FIELDS
        for r in rows:
            if not r["id"]:
                r["id"], changed = uuid.uuid4().hex[:10], True
        if changed:
            _write_log(log_path, rows)
        return rows


def sent_today(log_path):
    """How many emails were sent today (local time). Test sends aren't logged, so don't count."""
    today = datetime.now().date().isoformat()
    return sum(1 for r in read_log(log_path) if r["status"] == "sent" and r["timestamp"].startswith(today))


def outlook_address():
    """The default account's email address in Outlook, or None."""
    try:
        out = subprocess.run(["osascript", "-e",
                              'tell application "Microsoft Outlook" to get email address of default account'],
                             capture_output=True, text=True, timeout=20)
        return out.stdout.strip() or None
    except Exception:
        return None


def already_sent(log_path):
    return {r["email"].lower() for r in read_log(log_path) if r["status"] == "sent"}


def log_result(log_path, email, status, error="", **details):
    """details: company, position, name, title, subject, attachments."""
    row = {k: "" for k in LOG_FIELDS}
    row.update({k: v for k, v in details.items() if k in row})
    row.update(id=uuid.uuid4().hex[:10], timestamp=datetime.now().isoformat(timespec="seconds"),
               email=email, status=status, error=error)
    with _log_lock:
        read_log(log_path)          # make sure the file is in the current format
        new = not Path(log_path).exists()
        with open(log_path, "a", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=LOG_FIELDS, extrasaction="ignore")
            if new:
                w.writeheader()
            w.writerow(row)
    return row


def set_reply(log_path, row_id, reply):
    if reply not in REPLY_OPTIONS:
        raise ValueError(f"Unknown reply status: {reply}")
    with _log_lock:
        rows = read_log(log_path)
        for r in rows:
            if r["id"] == row_id:
                r["reply"] = reply
                _write_log(log_path, rows)
                return r
    raise ValueError("That history entry no longer exists.")


# Files uploaded on the web page, one folder per kind, one file per folder.
ATTACHMENT_SLOTS = {"resume": HERE / "resume", "cover_letter": HERE / "cover_letter"}


def current_file(slot):
    """The file uploaded for this slot ('resume' or 'cover_letter'), or None."""
    folder = ATTACHMENT_SLOTS[slot]
    files = sorted(f for f in folder.glob("*") if f.is_file() and not f.name.startswith("."))
    return files[0] if files else None


def check_attachments(paths):
    for path in paths:
        if not Path(path).is_file():
            raise RuntimeError(f"Attachment not found: {path}")


BULLET = re.compile(r"^\s*[-•*·▪◦]\s+(.*)$")


def _inline(text):
    """Escape HTML, then turn **text** into bold."""
    return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", html.escape(text))


def body_to_html(body):
    """Plain text with light formatting -> email HTML.
    **text** becomes bold; lines starting with '- ', '* ' or '• ' become a bullet list."""
    out, in_list = [], False
    for line in body.split("\n"):
        m = BULLET.match(line)
        if m:
            if not in_list:
                out.append("<ul style='margin:0;padding-left:24px'>")
                in_list = True
            out.append(f"<li>{_inline(m.group(1))}</li>")
        else:
            if in_list:
                out.append("</ul>")
                in_list = False
            out.append(_inline(line) + "<br>")
    if in_list:
        out.append("</ul>")
    return ("<div style='font-family:Calibri,Arial,sans-serif;font-size:11pt'>"
            + "".join(out) + "</div>")


def body_to_plain(body):
    """Plain-text version: drop the ** markers, use real bullet characters."""
    lines = [BULLET.sub(r"• \1", l) for l in body.split("\n")]
    return re.sub(r"\*\*(.+?)\*\*", r"\1", "\n".join(lines))


def send_via_outlook_app(to, subject, body, attachments=(), html=None):
    """html: a ready-made HTML body (e.g. a follow-up with the original quoted); otherwise built from body."""
    check_attachments(attachments)
    html_body = html or body_to_html(body)
    result = subprocess.run(
        ["osascript", "-e", APPLESCRIPT, to, subject, html_body,
         *(str(Path(a).resolve()) for a in attachments)],
        capture_output=True, text=True,
    )
    if result.returncode != 0:
        raise RuntimeError(result.stderr.strip() or "osascript failed")


class SmtpSender:
    def __init__(self):
        self.user = os.environ.get("OUTLOOK_EMAIL")
        self.password = os.environ.get("OUTLOOK_PASSWORD")
        if not (self.user and self.password):
            sys.exit("Set OUTLOOK_EMAIL and OUTLOOK_PASSWORD environment variables for --method smtp.")
        self.server = smtplib.SMTP("smtp.office365.com", 587, timeout=30)
        self.server.starttls()
        self.server.login(self.user, self.password)

    def send(self, to, subject, body, attachments=()):
        check_attachments(attachments)
        msg = EmailMessage()
        msg["From"], msg["To"], msg["Subject"] = self.user, to, subject
        msg.set_content(body_to_plain(body))
        msg.add_alternative(body_to_html(body), subtype="html")
        for a in attachments:
            path = Path(a)
            ctype = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
            maintype, subtype = ctype.split("/", 1)
            msg.add_attachment(path.read_bytes(), maintype=maintype, subtype=subtype, filename=path.name)
        self.server.send_message(msg)

    def close(self):
        self.server.quit()


def main():
    p = argparse.ArgumentParser(description="Send cold emails through Outlook.")
    p.add_argument("--csv", default=HERE / "contacts.csv", help="contacts CSV (needs an 'email' column)")
    p.add_argument("--template", default=HERE / "template.txt", help="email template file")
    p.add_argument("--min-delay", type=float, default=20, help="shortest wait between emails, seconds (default 20)")
    p.add_argument("--max-delay", type=float, default=60, help="longest wait between emails, seconds (default 60)")
    p.add_argument("--method", choices=["app", "smtp"], default="app",
                   help="'app' = Outlook Mac app (default), 'smtp' = smtp.office365.com")
    p.add_argument("--log", default=HERE / "sent_log.csv", help="where results are recorded")
    p.add_argument("--attach", action="append",
                   help="file to attach; repeat for several "
                        "(default: the resume and cover letter uploaded on the web page)")
    p.add_argument("--no-attach", action="store_true", help="send without attachments")
    p.add_argument("--company", default="", help="company you're emailing (for the history)")
    p.add_argument("--position", default="", help="job you're applying for (for the history)")
    p.add_argument("--dry-run", action="store_true", help="show the emails, send nothing")
    p.add_argument("--yes", action="store_true", help="skip the confirmation prompt")
    args = p.parse_args()

    if args.no_attach:
        attachments = []
    elif args.attach:
        attachments = args.attach
    else:
        attachments = [f for f in map(current_file, ATTACHMENT_SLOTS) if f]
    for a in attachments:
        if not Path(a).is_file():
            sys.exit(f"Attachment not found: {a}")

    subject_t, body_t = load_template(args.template)
    contacts = load_contacts(args.csv)

    done = already_sent(args.log)
    todo = [c for c in contacts if c["email"].lower() not in done]
    skipped = len(contacts) - len(todo)
    print(f"{len(contacts)} contacts, {skipped} already sent (in {Path(args.log).name}), {len(todo)} to send.")
    if not todo:
        return
    max_delay = max(args.min_delay, args.max_delay)

    # Render everything up front so a template error stops us before any send.
    for c in todo:
        if args.company:
            c["company"] = args.company
        if args.position:
            c["position"] = args.position
        c.setdefault("company", ""), c.setdefault("position", "")
    emails = [(c["email"], c, fill(subject_t, c), fill(body_t, c)) for c in todo]

    to, _, subj, body = emails[0]
    print("\n--- Preview of first email ---")
    print(f"To: {to}\nSubject: {subj}\nAttachments: {', '.join(Path(a).name for a in attachments) or '(none)'}")
    print(f"\n{body}\n------------------------------\n")

    if args.dry_run:
        for to, c, subj, _ in emails:
            print(f"[dry run] {to:<35} {c['company']:<25} {subj}")
        return

    if not args.yes:
        answer = input(f"Send {len(emails)} emails via Outlook ({args.method})? [y/N] ")
        if answer.strip().lower() != "y":
            print("Cancelled.")
            return

    smtp = SmtpSender() if args.method == "smtp" else None
    sent = failed = 0
    try:
        att_names = ", ".join(Path(a).name for a in attachments)
        for i, (to, c, subj, body) in enumerate(emails, 1):
            details = dict(company=c["company"], position=c["position"],
                           name=" ".join(filter(None, [c.get("first_name"), c.get("last_name")])) or c.get("name", ""),
                           title=c.get("role") or c.get("title", ""), subject=subj, attachments=att_names)
            try:
                if smtp:
                    smtp.send(to, subj, body, attachments)
                else:
                    send_via_outlook_app(to, subj, body, attachments)
                log_result(args.log, to, "sent", **details)
                sent += 1
                print(f"[{i}/{len(emails)}] sent   {to}")
            except Exception as e:
                log_result(args.log, to, "failed", str(e), **details)
                failed += 1
                print(f"[{i}/{len(emails)}] FAILED {to}: {e}")
            if i < len(emails):
                time.sleep(random.uniform(args.min_delay, max_delay))
    except KeyboardInterrupt:
        print("\nStopped. Rerun the script to continue; already-sent contacts are skipped.")
    finally:
        if smtp:
            smtp.close()

    print(f"\nDone: {sent} sent, {failed} failed. Log: {args.log}")


if __name__ == "__main__":
    main()
