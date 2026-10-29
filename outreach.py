"""Personal one-by-one email outreach through Outlook on the web.

Each email is written in a real browser like a person would do it: recipient typed and
confirmed by Outlook, subject, body, then sent. After every email the campaign's Excel
tracker is updated, so it always shows who got what and when.

  python outreach.py test  campaign.csv --me you@school.edu   one [TEST] email to yourself
  python outreach.py send  campaign.csv                       everyone not yet sent
  python outreach.py log   campaign.csv                       rebuild the tracker only

Install once: ./setup.sh (see README.md). Then run with .venv/bin/python.

campaign.csv needs the columns: to, name, subject, body (extra columns are kept in the tracker).
State lives next to the CSV: <campaign>.xlsx (tracker). The Outlook login is kept in
.outlook-profile/ next to this script, so you sign in once.
"""
import argparse
import csv
import random
import sys
import time
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.sync_api import sync_playwright

PROFILE = Path(__file__).parent / ".outlook-profile"
OUTLOOK = "https://outlook.office.com/mail/"

# Outlook labels in German and English.
NEW_MAIL = 'button[aria-label="Neue E-Mail"], button[aria-label="New mail"]'
TO = 'div[aria-label="An"], div[aria-label="To"]'
SUBJECT = 'input[aria-label="Thema"], input[aria-label="Subject"], input[aria-label="Add a subject"]'
BODY = 'div[aria-label="Nachrichtentext"], div[aria-label="Message body"]'
SEND = 'button[aria-label="Senden"], button[aria-label="Send"]'
DISCARD = 'button[aria-label="Verwerfen"], button[aria-label="Discard"]'

TRACKER_COLS = ["Name", "Email", "Subject", "Status", "Sent at", "Note", "Replied?", "Applied?", "Notes"]
SENT, SKIPPED, PENDING = "Sent", "Skipped", "Not sent"


class Skip(Exception):
    """Outlook would not accept this recipient. The draft is discarded and the run goes on."""


# Tracker

def tracker_path(csv_path):
    return csv_path.with_suffix(".xlsx")


def load_rows(csv_path):
    rows = list(csv.DictReader(open(csv_path, encoding="utf-8")))
    missing = {"to", "name", "subject", "body"} - set(rows[0] if rows else {})
    if missing:
        sys.exit(f"{csv_path.name} is missing columns: {', '.join(sorted(missing))}")
    return rows


def read_tracker(path):
    """Returns {email: row dict} from an existing tracker, so manual columns survive rebuilds."""
    if not path.exists():
        return {}
    ws = load_workbook(path).active
    head = [c.value for c in ws[1]]
    return {r[1]: dict(zip(head, r)) for r in ws.iter_rows(min_row=2, values_only=True) if r[1]}


def write_tracker(path, rows, state):
    wb = Workbook()
    ws = wb.active
    ws.title = "Outreach"
    ws.append(TRACKER_COLS)
    for r in rows:
        s = state.get(r["to"], {})
        ws.append([r["name"], r["to"], r["subject"], s.get("Status") or PENDING, s.get("Sent at") or "",
                   s.get("Note") or "", s.get("Replied?") or "", s.get("Applied?") or "", s.get("Notes") or ""])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDDDDD")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate([30, 24, 28, 10, 17, 40, 10, 10, 30], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    tmp.replace(path)  # never leaves a half-written file if Excel has it open or the run dies


def mark(path, rows, state, email, status, note=""):
    state.setdefault(email, {}).update({"Status": status, "Note": note,
                                        "Sent at": datetime.now().strftime("%Y-%m-%d %H:%M:%S") if status == SENT else ""})
    try:
        write_tracker(path, rows, state)
    except PermissionError:
        print(f"  (tracker locked, close {path.name} in Excel; will retry on the next email)", flush=True)


# Outlook

def open_outlook(p):
    ctx = p.chromium.launch_persistent_context(str(PROFILE), headless=False, viewport={"width": 1400, "height": 900})
    page = ctx.pages[0] if ctx.pages else ctx.new_page()
    page.goto(OUTLOOK)
    print("Waiting for Outlook (sign in in the window if asked)...", flush=True)
    new_btn = page.locator(NEW_MAIL).first
    for _ in range(200):  # about 10 minutes to sign in
        try:
            new_btn.wait_for(timeout=3000)
            time.sleep(3)
            return ctx, page
        except Exception:
            if not any(h in page.url for h in ("microsoft", "office", "outlook", "live.com")):
                page.goto(OUTLOOK)  # wandered off the sign-in page
    sys.exit("Outlook did not load; sign-in not finished.")


def discard(page):
    page.locator(DISCARD).first.click()
    page.locator('[role=dialog] button:has-text("OK")').first.click()
    page.locator(BODY).first.wait_for(state="detached", timeout=10000)


def compose(page, to, subject, body):
    page.locator(NEW_MAIL).first.click()
    to_box = page.locator(TO).first
    to_box.wait_for(timeout=20000)
    to_box.click()
    page.keyboard.type(to, delay=15)
    time.sleep(0.5)
    page.keyboard.type(";")  # Outlook only turns the address into a recipient on a separate keystroke
    pill = to_box.locator("._Entity")
    pill.first.wait_for(timeout=15000)
    labels = pill.evaluate_all("els => els.map(e => e.getAttribute('aria-label') || '')")
    if len(labels) != 1 or any(w in labels[0] for w in ("Ungültig", "Invalid")):
        discard(page)
        raise Skip(f"address not valid ({labels})")

    page.locator(SUBJECT).first.fill(subject)
    page.locator(BODY).first.click()
    for i, line in enumerate(body.split("\n")):
        if i:
            page.keyboard.press("Enter")
        if line:
            page.keyboard.insert_text(line)

    typed = page.locator(BODY).first.inner_text()
    last = next((l for l in reversed(body.split("\n")) if l.strip()), "")
    if not typed.strip().startswith(body.split("\n")[0]) or last not in typed:
        raise RuntimeError("body did not type correctly")

    send_btn = page.locator(SEND).first
    for _ in range(20):
        if send_btn.get_attribute("aria-disabled") != "true":
            break
        time.sleep(0.5)
    else:
        discard(page)
        raise Skip("Outlook could not confirm the address")
    page.keyboard.press("Meta+Enter")
    page.locator(BODY).first.wait_for(state="detached", timeout=20000)


# Commands

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", choices=["test", "send", "log"])
    ap.add_argument("csv", type=Path)
    ap.add_argument("--me", help="your own address, for test")
    ap.add_argument("--gap", type=float, nargs=2, default=(20, 40), metavar=("MIN", "MAX"),
                    help="seconds to wait between emails (default 20 40)")
    ap.add_argument("--limit", type=int, help="send at most this many in this run")
    args = ap.parse_args()

    rows = load_rows(args.csv)
    path = tracker_path(args.csv)
    state = read_tracker(path)

    if args.command == "log":
        write_tracker(path, rows, state)
        print(f"{path.name}: {sum(1 for r in rows if state.get(r['to'], {}).get('Status') == SENT)}/{len(rows)} sent")
        return
    if args.command == "test" and not args.me:
        sys.exit("test needs --me you@example.com")

    with sync_playwright() as p:
        ctx, page = open_outlook(p)
        if args.command == "test":
            r = rows[0]
            compose(page, args.me, "[TEST] " + r["subject"], r["body"])
            print(f"Test sent to {args.me} (text for {r['name']})")
        else:
            write_tracker(path, rows, state)
            todo = [r for r in rows if state.get(r["to"], {}).get("Status") not in (SENT, SKIPPED)][: args.limit]
            print(f"{len(todo)} to send, tracker: {path.name}", flush=True)
            for n, r in enumerate(todo, 1):
                try:
                    compose(page, r["to"], r["subject"], r["body"])
                except Skip as e:
                    mark(path, rows, state, r["to"], SKIPPED, str(e))
                    print(f"SKIPPED {r['name']} <{r['to']}>: {e}", flush=True)
                    continue
                except Exception as e:
                    page.screenshot(path=str(path.with_suffix(".error.png")))
                    print(f"STOPPED at {r['name']} <{r['to']}>: {e}", flush=True)
                    break
                mark(path, rows, state, r["to"], SENT)
                print(f"{datetime.now():%H:%M:%S} {n}/{len(todo)} sent to {r['name']}", flush=True)
                if n < len(todo):
                    time.sleep(random.uniform(*args.gap))
        time.sleep(3)
        ctx.close()


if __name__ == "__main__":
    main()
