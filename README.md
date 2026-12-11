# Cold Email Automation

A small local web app for sending personalised cold emails through the Outlook app on a Mac.
You supply the contacts (CSV), the email text, and your resume / cover letter; it fills in each
contact's details and sends one email at a time with a random pause between sends.
No AI APIs, and no Python packages beyond the standard library.

## Requirements

- macOS with **Microsoft Outlook** (Legacy Outlook mode, signed in to the account you send from).
  "New Outlook" doesn't support the AppleScript the app uses.
- Python 3.9+

## Run it

```bash
python3 server.py
```

Then open <http://127.0.0.1:8765>. The first time you send, macOS asks to let Terminal control
Outlook; allow it. Keep the terminal open while you use the page. Set `PORT=9000` to use another port.

## Using the page

1. **Contacts:** upload a CSV with an email column (`Email`, `Email ID`, …) and any others, e.g.
   `First Name, Last Name, Role, Email ID`. Each column becomes a placeholder: `{first_name}`, `{role}`, …
2. **Resume** (kept between sessions) and optional **cover letter** (cleared each time the page opens).
3. **Email:** company, position, subject and body. `{company}` and `{position}` work as placeholders too.
   - `**text**` is bold, and lines starting with `- ` become bullets. Pasting from ChatGPT, Google Docs or
     Word keeps bold and lists.
   - A generic opening like "Hello," is turned into `Hi {first_name},`. Contacts without a first name get "Hi there,".
4. **Send test to me** sends the previewed email (with attachments) to your test address without logging it.
   Type your own email in the test box once; it's remembered in `config.json`.
5. **Send emails** sends with a random 20–60 s wait between emails (adjustable). People already emailed are skipped.
   Each batch keeps its own copy of everything, so while it sends you can **Start over** and set up the next
   company; clicking **Add to queue** starts that one as soon as the current batch finishes.
6. **Schedule…** saves the batch (with copies of the attachments) to send at a chosen date and time.
   Your Mac must be on with the server and Outlook running then; it won't idle-sleep while a batch is scheduled.

7. **Follow up after 1 week** (on by default): exactly 7 days after each email, anyone who hasn't replied
   gets your follow-up text as "Re: <subject>" with the first email quoted (and your resume again, optionally).
   Before sending, your Outlook inbox and junk folder are checked; anyone who wrote back (auto-replies don't count)
   or is marked Replied / Interview / Rejected in History is skipped. Upcoming follow-ups are listed on the Send tab.

The **History** tab groups every send by company, with search, a reply-status dropdown, each person's follow-up
status and CSV export. "Set up follow-ups" on a company adds follow-ups for a batch sent earlier.

## Files

| Path | What |
|---|---|
| `server.py` | Local web server and API |
| `static/index.html` | The page |
| `send_emails.py` | Sending, formatting and history logic; also a command-line sender (`python3 send_emails.py --help`) |
| `contacts.csv`, `template.txt` | Samples for the command-line sender |

Not committed (see `.gitignore`): `sent_log.csv` (your send history), `resume/`, `cover_letter/`,
`config.json` (your settings, e.g. test address), `scheduled/` (saved batches), `followups/` (queued follow-ups). Everything stays on your own Mac; emails go out
from whichever account is the default in your Outlook.
