"""Sync with the club CRM (a Supabase backend, like the Nova AI Club CRM app).

You sign in as yourself, so every contact and email logged here is saved under your name and
the CRM's own rules apply: members only, nothing gets deleted, and a contact with status New
moves to Contacted as soon as an email is logged.

Standard library only. Settings live in crm.env next to this file, your sign-in in
.crm-session.json (both git-ignored).
"""
import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).parent
CONFIG = HERE / "crm.env"
SESSION = HERE / ".crm-session.json"

# Statuses that mean "do not email this person".
DO_NOT_CONTACT = {"Declined", "Blacklist"}
# Free mail providers say nothing about someone's company.
GENERIC_DOMAINS = {
    "gmail.com", "googlemail.com", "outlook.com", "hotmail.com", "live.com", "msn.com", "yahoo.com",
    "icloud.com", "me.com", "mac.com", "gmx.de", "gmx.net", "gmx.at", "web.de", "proton.me",
    "protonmail.com", "aol.com", "sapo.pt", "novasbe.pt", "campus.novasbe.pt",
}
PLACEHOLDER = re.compile(r"\{\{\s*(\w+)\s*\}\}")


class CRMError(Exception):
    pass


def norm(s):
    return (s or "").strip().lower()


def domain_of(email):
    return norm(email).rpartition("@")[2]


def split_name(name):
    parts = (name or "").split()
    return (parts[0] if parts else "", " ".join(parts[1:]))


def read_config():
    vals = {}
    if CONFIG.exists():
        for line in CONFIG.read_text().splitlines():
            k, sep, v = line.partition("=")
            if sep and not k.strip().startswith("#"):
                vals[k.strip()] = v.strip().strip('"').strip("'")
    url = os.environ.get("CRM_URL") or vals.get("CRM_URL") or ""
    key = os.environ.get("CRM_KEY") or vals.get("CRM_KEY") or ""
    return url.rstrip("/"), key


def write_config(url, key):
    CONFIG.write_text(f"# Club CRM connection (not secret, but kept out of git)\nCRM_URL={url.rstrip('/')}\nCRM_KEY={key}\n")


def is_configured():
    url, key = read_config()
    return bool(url and key)


def is_signed_in():
    return is_configured() and SESSION.exists()


def fill(text, values):
    """Replaces {{name}} placeholders. Returns (text, missing placeholder names)."""
    missing = []

    def sub(m):
        v = values.get(m.group(1).lower())
        if v is None or str(v).strip() == "":
            missing.append(m.group(1))
            return m.group(0)
        return str(v)

    return PLACEHOLDER.sub(sub, text or ""), missing


class CRM:
    def __init__(self, url=None, key=None):
        if url is None:
            url, key = read_config()
        if not (url and key):
            raise CRMError("CRM not set up yet. Run: ./outreach crm login")
        self.url, self.key = url, key
        self.session = json.loads(SESSION.read_text()) if SESSION.exists() else None
        self.loaded = False

    # HTTP

    def _http(self, method, path, body=None, params=None, auth=True, prefer=None):
        url = self.url + path
        if params:
            url += "?" + urllib.parse.urlencode(params, safe=",.()*:")
        # A named User-Agent: the CRM's proxy rejects Python's default one.
        headers = {"apikey": self.key, "Content-Type": "application/json", "User-Agent": "outreach-mailer/1.0"}
        if auth:
            headers["Authorization"] = "Bearer " + self._token()
        if prefer:
            headers["Prefer"] = prefer
        data = json.dumps(body).encode() if body is not None else None
        req = urllib.request.Request(url, data=data, method=method, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                raw = r.read()
                return json.loads(raw) if raw else None
        except urllib.error.HTTPError as e:
            text = e.read().decode(errors="replace")
            try:
                j = json.loads(text)
                text = j.get("message") or j.get("msg") or j.get("error_description") or j.get("error") or text
            except ValueError:
                pass
            raise CRMError(f"CRM said {e.code}: {text}") from None
        except urllib.error.URLError as e:
            raise CRMError(f"cannot reach the CRM ({e.reason})") from None

    # Sign-in

    def _save(self, tok):
        self.session = {
            "access_token": tok["access_token"],
            "refresh_token": tok["refresh_token"],
            "expires_at": time.time() + int(tok.get("expires_in", 3600)),
            "email": tok.get("user", {}).get("email", ""),
            "user_id": tok.get("user", {}).get("id", ""),
        }
        SESSION.write_text(json.dumps(self.session))
        os.chmod(SESSION, 0o600)

    def sign_in_password(self, email, password):
        self._save(self._http("POST", "/auth/v1/token", {"email": email, "password": password},
                              params={"grant_type": "password"}, auth=False))

    def send_code(self, email):
        self._http("POST", "/auth/v1/otp", {"email": email, "create_user": False}, auth=False)

    def sign_in_code(self, email, code):
        self._save(self._http("POST", "/auth/v1/verify", {"type": "email", "email": email, "token": code.strip()},
                              auth=False))

    def sign_out(self):
        SESSION.unlink(missing_ok=True)
        self.session = None

    def _token(self):
        if not self.session:
            raise CRMError("not signed in to the CRM. Run: ./outreach crm login")
        if self.session["expires_at"] - 60 < time.time():
            try:
                self._save(self._http("POST", "/auth/v1/token", {"refresh_token": self.session["refresh_token"]},
                                      params={"grant_type": "refresh_token"}, auth=False))
            except CRMError:
                raise CRMError("your CRM sign-in expired. Run: ./outreach crm login") from None
        return self.session["access_token"]

    @property
    def user_id(self):
        return (self.session or {}).get("user_id", "")

    def whoami(self):
        """(email, display name, is_member)."""
        me = self.profile()
        roles = self._http("GET", "/rest/v1/user_roles", params={"select": "role", "user_id": f"eq.{self.user_id}"})
        return self.session["email"], profile_name(me), bool(roles)

    def profile(self):
        rows = self._http("GET", "/rest/v1/profiles", params={"select": "*", "id": f"eq.{self.user_id}"})
        return rows[0] if rows else {}

    # Reading

    def _all(self, table, params):
        out, offset = [], 0
        while True:
            page = self._http("GET", f"/rest/v1/{table}", params={**params, "limit": 1000, "offset": offset})
            out += page
            if len(page) < 1000:
                return out
            offset += 1000

    def load(self, recent_days=14):
        """Loads companies, people, members and recent outreach once per run."""
        self.companies = self._all("companies", {"select": "id,name,industry,country", "deleted_at": "is.null"})
        self.people = self._all("people", {
            "select": "id,first_name,last_name,email,job_title,status,company_id,created_by,hackathon_category",
            "deleted_at": "is.null"})
        self.profiles = {p["id"]: p for p in self._all("profiles", {"select": "id,display_name,first_name,last_name"})}
        since = (datetime.now(timezone.utc) - timedelta(days=recent_days)).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.recent = {}
        for a in self._all("activities", {"select": "person_id,date,logged_by,channel",
                                          "direction": "eq.outgoing", "date": f"gte.{since}"}):
            if a["person_id"] not in self.recent or a["date"] > self.recent[a["person_id"]]["date"]:
                self.recent[a["person_id"]] = a
        self._index()
        self.loaded = True

    def _index(self):
        self.by_email = {norm(p["email"]): p for p in self.people if p["email"].strip()}
        self.company_by_name = {norm(c["name"]): c for c in self.companies}
        self.company_by_id = {c["id"]: c for c in self.companies}
        counts = {}
        for p in self.people:
            d = domain_of(p["email"])
            if d and d not in GENERIC_DOMAINS:
                counts.setdefault(d, {}).setdefault(p["company_id"], 0)
                counts[d][p["company_id"]] += 1
        self.company_by_domain = {d: max(c, key=c.get) for d, c in counts.items()}

    def member_name(self, user_id):
        return profile_name(self.profiles.get(user_id))

    # Planning: what happens to one address, decided before anything is sent

    def plan(self, email, name, company="", recontact=False):
        """Returns a dict: person (existing or None), company_id / company_name for new ones,
        block (reason not to email them), problem (reason the CRM can't record them)."""
        p = self.by_email.get(norm(email))
        out = {"person": p, "company_id": None, "company_name": "", "new_company": False, "block": "", "problem": ""}
        if p:
            out["company_id"] = p["company_id"]
            out["company_name"] = self.company_by_id.get(p["company_id"], {}).get("name", "")
            if p["status"] in DO_NOT_CONTACT:
                out["block"] = f"CRM status is {p['status']}"
            elif not recontact and p["id"] in self.recent:
                a = self.recent[p["id"]]
                who = "you" if a["logged_by"] == self.user_id else self.member_name(a["logged_by"])
                out["block"] = f"already contacted by {who} on {a['date'][:10]} ({a['channel']})"
            return out
        if company.strip():
            c = self.company_by_name.get(norm(company))
            if c:
                out.update(company_id=c["id"], company_name=c["name"])
            else:
                out.update(company_name=company.strip(), new_company=True)
        elif domain_of(email) in self.company_by_domain:
            c = self.company_by_id[self.company_by_domain[domain_of(email)]]
            out.update(company_id=c["id"], company_name=c["name"])
        else:
            out["problem"] = "new contact without a company (add a company column)"
        if not split_name(name)[0]:
            out["problem"] = "new contact without a name"
        return out

    def similar_companies(self, name):
        """Existing companies whose name contains, or is contained in, this one."""
        n = re.sub(r"[^a-z0-9]", "", norm(name))
        if len(n) < 3:
            return []
        hits = []
        for c in self.companies:
            o = re.sub(r"[^a-z0-9]", "", norm(c["name"]))
            if o and o != n and (n in o or o in n):
                hits.append(c["name"])
        return hits[:3]

    # Writing

    def _create_company(self, name):
        try:
            c = self._http("POST", "/rest/v1/companies", {"name": name}, prefer="return=representation")[0]
        except CRMError as e:
            if "duplicate" not in str(e).lower() and "409" not in str(e):
                raise
            raise CRMError(f"a company called '{name}' exists but is archived in the CRM; ask an admin to restore it")
        self.companies.append(c)
        self._index()
        return c

    def record_email(self, plan, email, name, subject, body, job_title="", linkedin="", when=None):
        """Saves the contact if new, then logs the email. Returns a short note for the tracker."""
        p = plan["person"] or self.by_email.get(norm(email))
        created = []
        if not p:
            if plan["problem"]:
                raise CRMError(plan["problem"])
            company_id = plan["company_id"]
            if not company_id:
                existing = self.company_by_name.get(norm(plan["company_name"]))
                company_id = (existing or self._create_company(plan["company_name"]))["id"]
                if not existing:
                    created.append("company")
            first, last = split_name(name)
            p = self._http("POST", "/rest/v1/people", {
                "first_name": first, "last_name": last, "email": email.strip(), "company_id": company_id,
                "job_title": job_title or "", "linkedin_url": linkedin or "",
            }, prefer="return=representation")[0]
            self.people.append(p)
            self._index()
            created.append("contact")
        self._http("POST", "/rest/v1/activities", {
            "person_id": p["id"], "channel": "Email", "direction": "outgoing",
            "summary": ("Email: " + (subject or "(no subject)"))[:500], "full_text": body[:20000],
            "date": (when or datetime.now(timezone.utc)).isoformat(),
        }, prefer="return=minimal")
        self.recent[p["id"]] = {"person_id": p["id"], "date": datetime.now(timezone.utc).isoformat(),
                                "logged_by": self.user_id, "channel": "Email"}
        return ("Logged, new " + " + ".join(created)) if created else "Logged"

    # Templates

    def templates(self):
        return self._http("GET", "/rest/v1/templates", params={"select": "id,name,channel,subject,body", "order": "name"})


def profile_name(profile):
    if not profile:
        return "Team member"
    full = f"{profile.get('first_name', '')} {profile.get('last_name', '')}".strip()
    return full or profile.get("display_name") or "Team member"
