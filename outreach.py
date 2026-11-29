"""Personal one-by-one email outreach through Outlook on the web, synced to the club CRM.

Each email is written in a real browser like a person would do it: recipient typed and
confirmed by Outlook, subject, body, then sent. After every email the campaign's Excel
tracker is updated, and the contact plus the email are saved in the CRM under your name.

  ./outreach check    contacts.csv -t pitch.txt               preview, nothing is sent
  ./outreach test     contacts.csv -t pitch.txt --me you@x     one [TEST] email to yourself
  ./outreach send     contacts.csv -t pitch.txt               everyone not yet sent
  ./outreach sync     contacts.csv -t pitch.txt               log sent emails the CRM missed
  ./outreach log      contacts.csv                            rebuild the tracker only
  ./outreach from-crm campaigns/new.csv --status New          make a contact list from the CRM
  ./outreach crm login | status | templates | logout

The CSV needs the columns to, name. Optional: company, job_title, linkedin, cc (several
separated by ";") and any column you want to use in the text. Without -t, it also needs
subject and body columns (one full email per row).

A template file (-t) starts with "Subject: ..." on the first line, then a blank line, then the
body. {{first_name}}, {{last_name}}, {{company}}, {{my_name}} and {{any_column}} are filled per
person; a person with an empty value stops the run before anything is sent.
With --check-names, the name Outlook's directory shows for each address must match the CSV
name, or that person is skipped. {first_name} (single braces) is filled from that directory name.

State lives next to the CSV: <campaign>.xlsx (tracker). The Outlook login is kept in
.outlook-profile/ and the CRM sign-in in .crm-session.json, so you sign in once.
"""
import argparse
import csv
import difflib
import getpass
import os
import random
import re
import subprocess
import sys
import time
import unicodedata
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import crm as crmlib
from crm import CRM, CRMError, fill, norm, split_name

PROFILE = Path(__file__).parent / ".outlook-profile"
OUTLOOK = "https://outlook.office.com/mail/"

# Outlook labels in German and English.
NEW_MAIL = 'button[aria-label="Neue E-Mail"], button[aria-label="New mail"]'
TO = 'div[aria-label="An"], div[aria-label="To"]'
CC = 'div[aria-label="Cc"]'
CC_TOGGLE = re.compile(r"^(Cc|Show Cc|Add Cc|Cc anzeigen|Cc hinzufügen)$")
SUBJECT = 'input[aria-label="Thema"], input[aria-label="Subject"], input[aria-label="Add a subject"]'
BODY = 'div[aria-label="Nachrichtentext"], div[aria-label="Message body"]'
SEND = 'button[aria-label="Senden"], button[aria-label="Send"]'
DISCARD = 'button[aria-label="Verwerfen"], button[aria-label="Discard"]'

TRACKER_COLS = ["Name", "Email", "Subject", "Status", "Sent at", "Note", "CRM", "Replied?", "Applied?", "Notes"]
WIDTHS = [30, 30, 32, 10, 17, 40, 22, 10, 10, 30]
SENT, SKIPPED, PENDING = "Sent", "Skipped", "Not sent"
EMAIL = re.compile(r"^[^@\s;,]+@[^@\s;,]+\.[^@\s;,]+$")


def _tokens(name):
    name = unicodedata.normalize("NFKD", name or "").encode("ascii", "ignore").decode().lower()
    return [t for t in re.split(r"[^a-z]+", name) if len(t) > 1]


def names_match(expected, directory):
    """True if any part of the expected name closely matches a part of the directory name."""
    return any(difflib.SequenceMatcher(None, a, b).ratio() >= 0.8
               for a in _tokens(expected) for b in _tokens(directory))


def greeting_name(expected, directory):
    """First name for the greeting: the directory's, unless it has broken characters."""
    first = (directory or "").split()[0] if directory else ""
    if first and "�" not in first and "¿" not in first:
        return first
    listed = (expected or "").split()[0] if expected else ""
    return listed if listed and names_match(listed, directory) else ""


def split_cc(value):
    return [a.strip() for a in re.split(r"[;,]", value or "") if a.strip()]


class Skip(Exception):
    """Outlook would not accept this recipient. The draft is discarded and the run goes on."""


# Campaign: who gets what

def read_template(path):
    lines = path.read_text(encoding="utf-8").replace("\r\n", "\n").split("\n")
    if not lines or not lines[0].lower().startswith("subject:"):
        sys.exit(f"{path.name}: the first line must be 'Subject: ...'")
    body = "\n".join(lines[1:]).strip("\n")
    return lines[0].split(":", 1)[1].strip(), body.rstrip()


def load_rows(csv_path, template):
    if not csv_path.exists():
        sys.exit(f"{csv_path} not found")
    with open(csv_path, encoding="utf-8-sig", newline="") as f:  # -sig: CSVs saved by Excel start with a BOM
        rows = [{(k or "").strip().lower(): (v or "").strip() for k, v in r.items()} for r in csv.DictReader(f)]
    need = {"to", "name"} | (set() if template else {"subject", "body"})
    missing = need - set(rows[0] if rows else {})
    if missing:
        hint = "" if template else " (or pass a template file with -t)"
        sys.exit(f"{csv_path.name} is missing columns: {', '.join(sorted(missing))}{hint}")
    return [r for r in rows if r["to"] or r["name"]]


def render(row, template, extra):
    """Subject and body for one person, with {{placeholders}} filled. Returns (subject, body, missing)."""
    subject, body = template or (row["subject"], row["body"])
    first, last = split_name(row["name"])
    values = {**extra, "first_name": first, "last_name": last, "name": row["name"],
              **{k: v for k, v in row.items() if v}}
    subject, m1 = fill(subject, values)
    body, m2 = fill(body, values)
    return subject, body, sorted(set(m1 + m2))


def prepare(rows, template, state, crm, recontact, my_name=None):
    """Renders every email and asks the CRM about every address, before anything is sent."""
    extra = {}
    if my_name:
        extra["my_name"] = my_name
    elif crm:
        extra["my_name"] = crmlib.profile_name(crm.profile())
    items, problems, seen = [], [], set()
    for line, r in enumerate(rows, 2):  # line 1 is the header
        label = f"line {line} ({r['name'] or r['to']})"
        done = state.get(r["to"], {}).get("Status") in (SENT, SKIPPED)
        if not EMAIL.match(r["to"]):
            problems.append(f"{label}: '{r['to']}' is not an email address")
            continue
        if norm(r["to"]) in seen:
            problems.append(f"{label}: {r['to']} is in the list twice")
            continue
        seen.add(norm(r["to"]))
        bad_cc = [c for c in split_cc(r.get("cc")) if not EMAIL.match(c)]
        if bad_cc:
            problems.append(f"{label}: Cc '{'; '.join(bad_cc)}' is not an email address")
        subject, body, missing = render(r, template, extra)
        if missing and not done:
            problems.append(f"{label}: nothing to fill in for " + ", ".join("{{%s}}" % m for m in missing))
        plan = crm.plan(r["to"], r["name"], r.get("company", ""), recontact) if crm else None
        if plan and plan["problem"] and not done:
            problems.append(f"{label}: {plan['problem']}")
        items.append({"row": r, "to": r["to"], "name": r["name"], "subject": subject, "body": body, "plan": plan})
    return items, problems


# Tracker

def tracker_path(csv_path):
    return csv_path.with_suffix(".xlsx")


def read_tracker(path):
    """Returns {email: row dict} from an existing tracker, so manual columns survive rebuilds."""
    if not path.exists():
        return {}
    ws = load_workbook(path).active
    head = [c.value for c in ws[1]]
    return {r[1]: dict(zip(head, r)) for r in ws.iter_rows(min_row=2, values_only=True) if r[1]}


def write_tracker(path, items, state):
    wb = Workbook()
    ws = wb.active
    ws.title = "Outreach"
    ws.append(TRACKER_COLS)
    for it in items:
        s = state.get(it["to"], {})
        ws.append([it["name"], it["to"], it["subject"], s.get("Status") or PENDING] +
                  [s.get(c) or "" for c in TRACKER_COLS[4:]])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDDDDD")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    tmp.replace(path)  # never leaves a half-written file if Excel has it open or the run dies


def save(path, items, state):
    try:
        write_tracker(path, items, state)
    except PermissionError:
        print(f"  (tracker locked, close {path.name} in Excel; will retry on the next email)", flush=True)


def mark(path, items, state, email, status, note=""):
    state.setdefault(email, {}).update({"Status": status, "Note": note,
                                        "Sent at": datetime.now().strftime("%Y-%m-%d %H:%M:%S") if status == SENT else ""})
    save(path, items, state)


# Outlook

def open_outlook(p):
    ctx = p.chromium.launch_persistent_context(str(PROFILE), headless=False, viewport={"width": 1400, "height": 900})
    page = ctx.pages[0] if ctx.pages else ctx.new_page()
    try:
        page.goto(OUTLOOK, wait_until="domcontentloaded", timeout=60000)
    except Exception:
        pass  # Outlook keeps loading in the background; the loop below waits for it
    print("Waiting for Outlook (sign in in the window if asked)...", flush=True)
    new_btn = page.locator(NEW_MAIL).first
    for _ in range(200):  # about 10 minutes to sign in
        try:
            new_btn.wait_for(timeout=3000)
            time.sleep(3)
            return ctx, page
        except Exception:
            if _ % 20 == 0:
                print(f"  still waiting, page: {page.url[:80]}", flush=True)
            if not any(h in page.url for h in ("microsoft", "office", "outlook", "live.com")):
                page.goto(OUTLOOK, wait_until="domcontentloaded")  # wandered off the sign-in page
    sys.exit("Outlook did not load; sign-in not finished.")


def discard(page):
    page.locator(DISCARD).first.click()
    page.locator('[role=dialog] button:has-text("OK")').first.click()
    page.locator(BODY).first.wait_for(state="detached", timeout=10000)


def add_cc(page, cc):
    """Types every Cc address and checks Outlook turned each one into a valid recipient."""
    cc_box = page.locator(CC).first
    try:
        cc_box.wait_for(timeout=2000)
    except Exception:
        page.get_by_role("button", name=CC_TOGGLE).first.click()  # Cc line is collapsed
        cc_box.wait_for(timeout=10000)
    cc_box.click()
    for addr in cc:
        page.keyboard.type(addr, delay=15)
        time.sleep(0.5)
        page.keyboard.type(";")
        time.sleep(0.5)
    pills = cc_box.locator("._Entity")
    for _ in range(20):
        if pills.count() >= len(cc):
            break
        time.sleep(0.5)
    labels = pills.evaluate_all("els => els.map(e => e.getAttribute('aria-label') || '')")
    if len(labels) != len(cc) or any(w in l for l in labels for w in ("Ungültig", "Invalid")):
        raise RuntimeError(f"Cc not accepted: wanted {cc}, Outlook shows {labels}")


def compose(page, to, subject, body, expect_name=None, cc=()):
    """Writes and sends one email. Returns (name Outlook shows, body as sent)."""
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
    directory = pill.first.inner_text().replace("​", "").strip()
    if expect_name is not None or "{first_name}" in body:
        for _ in range(20):  # the pill shows the bare address until the directory lookup returns
            directory = pill.first.inner_text().replace("​", "").strip()
            if directory and "@" not in directory:
                break
            time.sleep(0.5)
    if expect_name is not None:
        if not directory or "@" in directory:
            discard(page)
            raise Skip("Outlook shows no name for this address, could not verify it")
        if not names_match(expect_name, directory):
            discard(page)
            raise Skip(f"directory name '{directory}' does not match '{expect_name}'")
    if "{first_name}" in body:
        first = greeting_name(expect_name or "", directory) if "@" not in directory else ""
        body = body.replace("Hi {first_name},", f"Hi {first}," if first else "Hi,").replace("{first_name}", first)
    if cc:
        add_cc(page, list(cc))

    page.locator(SUBJECT).first.fill(subject)
    page.locator(BODY).first.click()
    for i, line in enumerate(body.split("\n")):
        if i:
            page.keyboard.press("Enter")
        if line:
            page.keyboard.insert_text(line)

    typed = page.locator(BODY).first.inner_text()
    last = next((l for l in reversed(body.split("\n")) if l.strip()), "")
    if not typed.strip().startswith(body.split("\n")[0].strip()) or last.strip() not in typed:
        raise RuntimeError("body did not type correctly")

    send_btn = page.locator(SEND).first
    for _ in range(20):
        if send_btn.get_attribute("aria-disabled") != "true":
            break
        time.sleep(0.5)
    else:
        discard(page)
        raise Skip("Outlook could not confirm the address")
    page.keyboard.press("ControlOrMeta+Enter")
    page.locator(BODY).first.wait_for(state="detached", timeout=20000)
    return directory, body


# CRM

def open_crm(args, required=False):
    """Signed-in CRM with its data loaded, or None when sync is off."""
    if getattr(args, "no_crm", False):
        return None
    if not crmlib.is_configured():
        if required:
            sys.exit("The CRM is not set up yet. Run: ./outreach crm login")
        print("CRM sync is off (not set up). Run ./outreach crm login to turn it on.\n")
        return None
    if not crmlib.is_signed_in():
        sys.exit("Sign in to the CRM first: ./outreach crm login   (or add --no-crm to skip the CRM)")
    try:
        c = CRM()
        c.load(recent_days=getattr(args, "recent_days", 14))
    except CRMError as e:
        sys.exit(f"CRM: {e}\nFix that, or add --no-crm to send without the CRM.")
    print(f"CRM: signed in as {c.session['email']}, {len(c.people)} contacts loaded.", flush=True)
    return c


def crm_command(args):
    if args.action == "login":
        url, key = crmlib.read_config()
        if not (url and key):
            print("First time: paste the two CRM settings from your club's setup message.")
            url = input("CRM_URL: ").strip().removeprefix("CRM_URL=").strip()
            key = input("CRM_KEY: ").strip().removeprefix("CRM_KEY=").strip()
            if not url.startswith("https://") or not key:
                sys.exit("That does not look right: CRM_URL starts with https://")
            crmlib.write_config(url, key)
        c = CRM(url, key)
        email = input("Your CRM email: ").strip()
        password = getpass.getpass("CRM password (press Enter to get a 6-digit code by email instead): ")
        try:
            if password:
                c.sign_in_password(email, password)
            else:
                c.send_code(email)
                c.sign_in_code(email, input("Code from the email: "))
            email, name, member = c.whoami()
        except CRMError as e:
            sys.exit(f"Sign-in failed: {e}")
        print(f"Signed in as {name} <{email}>. Emails you send are now logged in the CRM under your name.")
        if not member:
            print("Warning: this account is not a CRM member yet, so the CRM will refuse changes. Ask an admin.")
    elif args.action == "logout":
        if crmlib.is_configured():
            CRM().sign_out()
        print("Signed out of the CRM on this computer.")
    elif args.action == "status":
        if not crmlib.is_signed_in():
            sys.exit("Not signed in. Run: ./outreach crm login")
        try:
            email, name, member = CRM().whoami()
        except CRMError as e:
            sys.exit(f"CRM: {e}")
        print(f"Signed in as {name} <{email}>{'' if member else ' (not a member yet)'}.")
    elif args.action == "templates":
        c = open_crm(args, required=True)
        for t in c.templates():
            if t["channel"] == "Email":
                print(f"- {t['name']}: {t['subject'] or '(no subject)'}")


def from_crm(args):
    c = open_crm(args, required=True)
    if args.out.exists() and not args.force:
        sys.exit(f"{args.out} exists. Pick a new file name (or --force to overwrite it).")
    tpl = None
    if args.crm_template:
        found = [t for t in c.templates() if norm(t["name"]) == norm(args.crm_template)]
        if not found:
            sys.exit(f"No CRM template called '{args.crm_template}'. See: ./outreach crm templates")
        tpl = found[0]
    me = c.profile()
    my_name, signature = crmlib.profile_name(me), (me.get("signature") or "").strip()
    picked = []
    for p in c.people:
        comp = c.company_by_id.get(p["company_id"], {})
        if not p["email"].strip() or p["status"] in crmlib.DO_NOT_CONTACT:
            continue
        if args.status and p["status"] != args.status:
            continue
        if args.company and norm(comp.get("name")) != norm(args.company):
            continue
        if args.industry and norm(comp.get("industry")) != norm(args.industry):
            continue
        if args.country and norm(comp.get("country")) != norm(args.country):
            continue
        if args.category and p.get("hackathon_category") != args.category:
            continue
        if args.mine and p["created_by"] != c.user_id:
            continue
        if not args.recontact and p["id"] in c.recent:
            continue
        picked.append((p, comp))
    cols = ["to", "name", "company", "job_title", "crm_status"] + (["subject", "body"] if tpl else [])
    args.out.parent.mkdir(parents=True, exist_ok=True)
    with open(args.out, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, cols)
        w.writeheader()
        for p, comp in picked:
            row = {"to": p["email"].strip(), "name": f"{p['first_name']} {p['last_name']}".strip(),
                   "company": comp.get("name", ""), "job_title": p["job_title"], "crm_status": p["status"]}
            if tpl:
                values = {"first_name": p["first_name"], "last_name": p["last_name"], "company": comp.get("name", ""),
                          "job_title": p["job_title"], "my_name": my_name}
                body = crmlib.PLACEHOLDER.sub(lambda m: values.get(m.group(1).lower(), ""), tpl["body"])
                if signature and signature not in body:
                    body = f"{body}\n\n{signature}"
                row["subject"] = crmlib.PLACEHOLDER.sub(lambda m: values.get(m.group(1).lower(), ""), tpl["subject"])
                row["body"] = body
            w.writerow(row)
    skipped = "" if args.recontact else f" (left out anyone contacted in the last {args.recent_days} days)"
    print(f"Wrote {len(picked)} contacts to {args.out}{skipped}.")
    nxt = f"./outreach check {args.out}" + ("" if tpl else " -t your-text.txt")
    print(f"Next: open it, then run  {nxt}")


# Commands

def summarize(items, problems, state, crm, show_first=True):
    todo = [it for it in items if state.get(it["to"], {}).get("Status") not in (SENT, SKIPPED)]
    print(f"{len(items)} people, {len(items) - len(todo)} already done, {len(todo)} to send.")
    if crm:
        known = [it for it in todo if it["plan"]["person"]]
        new = [it for it in todo if not it["plan"]["person"] and not it["plan"]["problem"]]
        new_companies = sorted({it["plan"]["company_name"] for it in new if it["plan"]["new_company"]})
        blocked = [it for it in todo if it["plan"]["block"]]
        print(f"CRM: {len(known)} already in the CRM, {len(new)} will be added as new contacts"
              + (f", {len(new_companies)} new companies: {', '.join(new_companies)}" if new_companies else "") + ".")
        for name in new_companies:
            similar = crm.similar_companies(name)
            if similar:
                print(f"  check the spelling: new company '{name}', but the CRM has {', '.join(similar)}")
        if blocked:
            print(f"{len(blocked)} will be skipped (for a follow-up, add --recontact to email them anyway):")
            for it in blocked:
                print(f"  - {it['name']} <{it['to']}>: {it['plan']['block']}")
    if problems:
        print(f"\n{len(problems)} problem(s) to fix first:")
        for p in problems:
            print(f"  - {p}")
    sendable = [it for it in todo if not (it["plan"] and it["plan"]["block"])]
    if show_first and sendable:
        it = sendable[0]
        cc = split_cc(it["row"].get("cc"))
        print(f"\nFirst email:\n  To: {it['name']} <{it['to']}>" + (f"\n  Cc: {'; '.join(cc)}" if cc else ""))
        print(f"  Subject: {it['subject']}\n")
        print("    " + it["body"].replace("\n", "\n    "))
    return sendable


def keep_awake():
    """Stops a Mac from sleeping while the run lasts."""
    if sys.platform == "darwin":
        try:
            subprocess.Popen(["caffeinate", "-i", "-w", str(os.getpid())])
        except OSError:
            pass


def run_campaign(args):
    template = read_template(args.template) if args.template else None
    rows = load_rows(args.csv, template)
    path = tracker_path(args.csv)
    state = read_tracker(path)

    if args.command == "log":
        items, _ = prepare(rows, template, state, None, True)
        write_tracker(path, items, state)
        print(f"{path.name}: {sum(1 for it in items if state.get(it['to'], {}).get('Status') == SENT)}/{len(items)} sent")
        return

    crm = open_crm(args, required=args.command == "sync")
    items, problems = prepare(rows, template, state, crm, args.recontact or args.command == "sync", args.my_name)

    if args.command == "sync":
        return sync(path, items, state, crm)

    sendable = summarize(items, problems, state, crm, show_first=args.command != "test")
    if problems:
        sys.exit("\nNothing was sent. Fix the lines above and run again.")
    if args.command == "check":
        print("\nLooks good. Next: ./outreach test ... --me your@address, then ./outreach send ...")
        return
    if args.command == "test" and not args.me:
        sys.exit("test needs --me your@address")
    if args.command == "send":
        sendable = sendable[: args.limit]
        if not sendable:
            print("Nobody left to send to.")
            return
        if not args.yes:
            answer = input(f"\nSend {len(sendable)} emails from your Outlook now? Type yes: ").strip().lower()
            if answer not in ("y", "yes"):
                sys.exit("Stopped, nothing sent.")
        keep_awake()

    from playwright.sync_api import sync_playwright  # imported late so check/log/crm work without a browser
    with sync_playwright() as p:
        ctx, page = open_outlook(p)
        if args.command == "test":
            it = (sendable or items)[0]
            cc = split_cc(it["row"].get("cc"))
            # The test goes only to you: your own address stands in for every Cc, so the Cc line is exercised.
            directory, _ = compose(page, args.me, "[TEST] " + it["subject"], it["body"], cc=[args.me] if cc else ())
            print(f"Test sent to {args.me} (text for {it['name']}). Tests are not logged in the CRM.")
            if cc:
                print(f"Real emails will Cc: {'; '.join(cc)}")
        else:
            for it in items:  # people the CRM says not to email are marked now, so the tracker shows why
                if it["plan"] and it["plan"]["block"] and state.get(it["to"], {}).get("Status") not in (SENT, SKIPPED):
                    mark(path, items, state, it["to"], SKIPPED, it["plan"]["block"])
            save(path, items, state)
            print(f"{len(sendable)} to send, tracker: {path.name}", flush=True)
            for n, it in enumerate(sendable, 1):
                try:
                    directory, body = compose(page, it["to"], it["subject"], it["body"],
                                              expect_name=it["name"] if args.check_names else None,
                                              cc=split_cc(it["row"].get("cc")))
                except Skip as e:
                    mark(path, items, state, it["to"], SKIPPED, str(e))
                    print(f"SKIPPED {it['name']} <{it['to']}>: {e}", flush=True)
                    continue
                except Exception as e:
                    page.screenshot(path=str(path.with_suffix(".error.png")))
                    print(f"STOPPED at {it['name']} <{it['to']}>: {e}", flush=True)
                    break
                state.setdefault(it["to"], {})["CRM"] = log_to_crm(crm, it, body) if crm else ""
                mark(path, items, state, it["to"], SENT, f"Outlook: {directory}")
                print(f"{datetime.now():%H:%M:%S} {n}/{len(sendable)} sent to {it['name']}"
                      + (f"  [CRM: {state[it['to']]['CRM']}]" if crm else ""), flush=True)
                if n < len(sendable):
                    time.sleep(random.uniform(*args.gap))
            failed = sum(1 for it in items if str(state.get(it["to"], {}).get("CRM") or "").startswith("Failed"))
            if failed:
                print(f"\n{failed} sent emails could not be logged in the CRM. Run the same command with 'sync' to retry.")
        time.sleep(3)
        ctx.close()


def log_to_crm(crm, it, body, when=None):
    r = it["row"]
    try:
        return crm.record_email(it["plan"], it["to"], it["name"], it["subject"], body,
                                job_title=r.get("job_title", ""), linkedin=r.get("linkedin", ""), when=when)
    except CRMError as e:
        return f"Failed: {e}"


def sync(path, items, state, crm):
    """Logs every sent email the CRM does not have yet (a failed log, or a run without the CRM)."""
    todo = [it for it in items if state.get(it["to"], {}).get("Status") == SENT
            and not str(state[it["to"]].get("CRM") or "").startswith("Logged")]
    if not todo:
        print("Everything sent is already in the CRM.")
        return
    for it in todo:
        sent_at = state[it["to"]].get("Sent at")
        when = datetime.strptime(str(sent_at), "%Y-%m-%d %H:%M:%S").astimezone() if sent_at else None
        note = log_to_crm(crm, it, it["body"].replace("{first_name}", split_name(it["name"])[0]), when)
        state[it["to"]]["CRM"] = note
        print(f"{it['name']} <{it['to']}>: {note}")
    save(path, items, state)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="command", required=True)

    for name, helptext in [("check", "preview the campaign and the CRM matches, send nothing"),
                           ("test", "send the first email to yourself only"),
                           ("send", "send to everyone not yet sent"),
                           ("sync", "log sent emails that are missing in the CRM"),
                           ("log", "rebuild the Excel tracker")]:
        s = sub.add_parser(name, help=helptext)
        s.add_argument("csv", type=Path, help="contact list (CSV)")
        s.add_argument("-t", "--template", type=Path, help="text file: 'Subject: ...', blank line, body")
        s.add_argument("--me", help="your own address, for test")
        s.add_argument("--my-name", help="fills {{my_name}} (default: your name in the CRM)")
        s.add_argument("--gap", type=float, nargs=2, default=(20, 40), metavar=("MIN", "MAX"),
                       help="seconds to wait between emails (default 20 40)")
        s.add_argument("--limit", type=int, help="send at most this many in this run")
        s.add_argument("--check-names", action="store_true",
                       help="skip anyone whose Outlook directory name does not match the CSV name")
        s.add_argument("--no-crm", action="store_true", help="do not look up or log anything in the CRM")
        s.add_argument("--recontact", action="store_true",
                       help="also email people the club contacted recently (default: skip them)")
        s.add_argument("--recent-days", type=int, default=14, help="what counts as recently (default 14 days)")
        s.add_argument("-y", "--yes", action="store_true", help="do not ask before sending")

    s = sub.add_parser("from-crm", help="write a contact list from the CRM")
    s.add_argument("out", type=Path, help="CSV file to create, e.g. campaigns/sponsors.csv")
    s.add_argument("--status", default="New", help="CRM status to pick (default New; '' for any)")
    s.add_argument("--company")
    s.add_argument("--industry")
    s.add_argument("--country")
    s.add_argument("--category", help="hackathon category, e.g. 'Event sponsors'")
    s.add_argument("--mine", action="store_true", help="only contacts you added")
    s.add_argument("--crm-template", help="fill this CRM email template into subject and body")
    s.add_argument("--recontact", action="store_true", help="include people contacted recently")
    s.add_argument("--recent-days", type=int, default=14)
    s.add_argument("--force", action="store_true", help="overwrite the file if it exists")

    s = sub.add_parser("crm", help="CRM sign-in and templates")
    s.add_argument("action", choices=["login", "logout", "status", "templates"])

    args = ap.parse_args()
    try:
        if args.command == "crm":
            crm_command(args)
        elif args.command == "from-crm":
            from_crm(args)
        else:
            run_campaign(args)
    except KeyboardInterrupt:
        sys.exit("\nStopped. The tracker shows everything sent so far; run send again to continue.")


if __name__ == "__main__":
    main()
