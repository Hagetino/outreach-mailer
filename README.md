# outreach-mailer

Sends personal one-to-one emails from your own Outlook (school or work Microsoft 365 account). A Chromium window opens Outlook on the web and writes each email the way you would by hand, so it arrives as a normal email from you, not a newsletter.

After every email it:

- updates an Excel tracker next to your contact list (status, time, a column for replies)
- saves the contact in the club CRM if they aren't there yet, and logs the email under your name, so the team sees who was contacted and the weekly stats count it

Before it sends anything, it checks the CRM and skips people a teammate emailed in the last 14 days, plus anyone marked Declined or Blacklist. Nobody gets the same pitch from two of us.

Built for the Nova AI Club CRM. It works without a CRM too (`--no-crm`).

## Install (once)

You need Python 3.10 or newer ([python.org](https://www.python.org/downloads/)).

Mac:

```sh
git clone https://github.com/Hagetino/outreach-mailer.git
cd outreach-mailer
./setup.sh
./outreach crm login
```

Windows: download the repo (green Code button, Download ZIP), unzip, open the folder in a terminal, then run `setup.bat` and `outreach crm login`. On Windows, write `outreach` wherever this page says `./outreach`.

Setup installs everything into a private `.venv` folder, including the Chromium browser it drives (about 150 MB). On first run, `crm login` asks for the two CRM settings (they're in the club's setup message), then your CRM email and password. If you sign in with email codes, press Enter at the password prompt and it sends you a code. You stay signed in after that.

## Send a campaign

**1. Make a contact list.** A CSV with at least `to` and `name`. Add `company` for people who aren't in the CRM yet, so they land at the right company. `job_title`, `linkedin` and `cc` are optional, and you can add any column you want to use in the text. See `examples/contacts.csv`. Excel works: Save as, CSV UTF-8.

Or pull the list straight from the CRM:

```sh
./outreach from-crm campaigns/sponsors.csv --status New --category "Event sponsors"
```

Filters: `--status`, `--company`, `--industry`, `--country`, `--category`, `--mine` (only people you added). People contacted in the last 14 days are left out.

**2. Write the email once** as a text file. First line is the subject, then a blank line, then the body:

```
Subject: {{company}} x Nova AI Club

Hi {{first_name}},
...
Best,
{{my_name}}
```

`{{first_name}}`, `{{last_name}}`, `{{company}}`, `{{my_name}}` (your name in the CRM) and `{{any_column}}` get filled for each person. See `examples/sponsor-intro.txt`. To use a template already saved in the CRM instead, run `./outreach crm templates` to list them, then `from-crm ... --crm-template "Name"`.

**3. Check it.** Nothing is sent:

```sh
./outreach check campaigns/sponsors.csv -t pitch.txt
```

It prints the first email exactly as it will go out, how many people are new to the CRM, which new companies it would create (and warns when a name looks like a typo of an existing one), and who gets skipped and why. Any empty placeholder, bad address or duplicate stops it.

**4. Send yourself a test:**

```sh
./outreach test campaigns/sponsors.csv -t pitch.txt --me you@novasbe.pt
```

The first time, sign in to Outlook in the Chromium window. Type your email on the Microsoft page, not in the address bar. Tests are not logged in the CRM.

**5. Send:**

```sh
./outreach send campaigns/sponsors.csv -t pitch.txt
```

It asks once before starting, then waits 20 to 40 seconds between emails. Use `--limit 20` to send a batch, or `--gap 60 120` to go slower. Leave the window open until it's done. A Mac stays awake while it runs, as long as the lid is open.

**6. Track.** `campaigns/sponsors.xlsx` updates after every email. Fill in "Replied?" and the notes yourself; reruns keep what you typed. Replies and meetings go into the CRM as usual.

## When something goes wrong

- **Outlook won't accept an address.** That person is marked Skipped and the run carries on.
- **Any other problem** stops the run and saves a screenshot (`sponsors.error.png`). Nothing is half-sent.
- **You rerun `send`.** It only emails people not yet marked Sent or Skipped, so nobody gets it twice. To retry someone who was skipped, clear their Status cell.
- **The CRM was down, or you sent with `--no-crm`.** Run `./outreach sync campaigns/sponsors.csv -t pitch.txt` to log the missed emails afterwards.
- **It's a follow-up and you want to email people contacted recently.** Add `--recontact`.
- **The CRM session expired.** Run `./outreach crm login` again.

Contact lists, trackers, logs, the Outlook login and the CRM sign-in are all in `.gitignore`, so they never get committed.

## Use it with Claude

Open the folder in Claude Code and say what you want, e.g. "make a campaign for all New event sponsors, write a short intro about the hackathon, and run check". `CLAUDE.md` tells Claude how to use the tool. It runs `check` and `test` and leaves the real `send` to you.

## Limits

Microsoft 365 allows about 10,000 recipients a day and 30 messages a minute, but a student account sending hundreds of near-identical emails can still get flagged. Keep it to a few hundred a day and personalise the text.

Works with Outlook on the web in English or German. Other languages need their button labels added at the top of `outreach.py`.

## For other clubs

Want to use this for your own CRM? `crm.py` talks to a Supabase backend with `companies`, `people` and `activities` tables (the schema of the Nova AI Club CRM). Point `crm.env` at your own Supabase project, or adapt `crm.py` to your CRM's API. The Outlook part doesn't depend on it. Tests: `.venv/bin/python -m unittest discover -s tests`.
