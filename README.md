# outreach-mailer

Sends personal one-to-one emails from your own Outlook (school or work Microsoft 365 account) through Outlook on the web, one after another. Each email is written in a real browser window like you would do it by hand, so it lands as a normal email from you, not a newsletter.

After every email it updates an Excel tracker next to your campaign file: status, send time, and empty columns for "Replied?", "Applied?" and notes.

## Install (once)

Needs macOS with Python 3.10+ (`python3 --version`).

```sh
git clone https://github.com/Hagetino/outreach-mailer.git
cd outreach-mailer
./setup.sh
```

`setup.sh` creates a local `.venv`, installs Playwright and openpyxl, and downloads the Chromium browser Playwright drives (about 150 MB).

## Use

1. **Write the campaign** as a CSV with the columns `to, name, subject, body` (see `examples/campaign.csv`). An optional `cc` column puts people in Cc on that email, several separated by `;`. One row per person; the body is the full email text, line breaks included. Extra columns are ignored. Generate it however you like: by hand, from a sign-up sheet, with Claude.

2. **Send yourself a test** with the first row's text:

   ```sh
   .venv/bin/python outreach.py test my-campaign.csv --me you@school.edu
   ```

   A Chromium window opens. The first time, sign in to Outlook in that window (type your email on the Microsoft page, not in the address bar). The login is kept in `.outlook-profile/`, so later runs skip this. Check the test in your inbox.

3. **Send for real:**

   ```sh
   .venv/bin/python outreach.py send my-campaign.csv
   ```

   It waits 20 to 40 seconds between emails (`--gap 60 120` for longer, `--limit 20` to send only a batch). Leave the window open until it finishes.

4. **Track:** `my-campaign.xlsx` updates after every email. Fill in "Replied?" and "Applied?" yourself; reruns keep what you typed. `outreach.py log my-campaign.csv` rebuilds it without sending.

## Safety

- Before each send it checks that Outlook accepted the address, that the full body was typed, and that Send is enabled. If Outlook won't confirm an address, that person is marked **Skipped** in the tracker and the run continues.
- Any other problem stops the run and saves a screenshot `my-campaign.error.png`. Nothing is half-sent.
- Rerunning `send` only sends to people not yet marked Sent or Skipped, so nobody gets the email twice. To retry a skipped person, clear their Status cell.
- Recipient lists, trackers, logs and the Outlook login are in `.gitignore` and never get committed.

## Limits

Microsoft 365 allows about 10,000 recipients a day and 30 messages a minute, but a student account sending hundreds of near-identical emails can still get flagged. Keep campaigns to a few hundred a day and personalise the text.

Works with Outlook on the web in German or English. Other languages need the button labels added at the top of `outreach.py`.
