# outreach-mailer: notes for Claude and other agents

A member of the club runs this to send personal outreach emails from their own Outlook and log
them in the club CRM. README.md explains the commands; read it first.

## How to help

1. Find or build the contact list as a CSV in `campaigns/` (git-ignored). Use
   `./outreach from-crm campaigns/<name>.csv ...` when the people are already in the CRM.
   New people need a `company` column.
2. Write the email as a template file in `campaigns/<name>.txt`: `Subject: ...`, blank line, body,
   with `{{first_name}}`, `{{company}}`, `{{my_name}}` and other column names as placeholders.
   Keep it short, specific to the recipient's company, no hype, no em dashes. Do not invent
   partners, sponsors, numbers, dates or speakers; ask the member if the text needs a fact.
3. Run `./outreach check campaigns/<name>.csv -t campaigns/<name>.txt` and fix every problem it lists.
   Show the member the first email and the skip list.
4. Offer `./outreach test ... --me <their address>`.
5. **Do not run `send` yourself.** Tell the member the exact command and let them run it
   (it asks for confirmation; never pass `--yes` for them). Sending email is not undoable.

## Rules

- Never commit contact lists, trackers, `crm.env`, `.crm-session.json` or `.outlook-profile/`.
- Respect the skip list. Use `--recontact` only when the member says it is a follow-up.
- Nothing in this tool deletes CRM records; keep it that way.
- After changing code, run `.venv/bin/python -m unittest discover -s tests`.
