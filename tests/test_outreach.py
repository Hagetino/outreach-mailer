"""Offline tests: no browser, no network. Run with: .venv/bin/python -m unittest"""
import sys
import tempfile
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import crm as crmlib  # noqa: E402
import outreach  # noqa: E402

ME, YANN = "user-me", "user-yann"
NOW = datetime.now(timezone.utc)


class FakeCRM(crmlib.CRM):
    """The real CRM class with the HTTP layer replaced by an in-memory database."""

    def __init__(self):
        super().__init__("https://crm.example", "key")
        self.session = {"access_token": "t", "refresh_token": "r", "expires_at": 9e12, "email": "me@x", "user_id": ME}
        self.db = {
            "companies": [{"id": "c1", "name": "Acme Corp", "industry": "Tech", "country": "Portugal"}],
            "people": [
                {"id": "p1", "first_name": "Ana", "last_name": "Silva", "email": "ana@acme.com", "job_title": "CEO",
                 "status": "New", "company_id": "c1", "created_by": ME, "hackathon_category": None},
                {"id": "p2", "first_name": "Bo", "last_name": "Ng", "email": "bo@acme.com", "job_title": "",
                 "status": "Declined", "company_id": "c1", "created_by": YANN, "hackathon_category": None},
                {"id": "p3", "first_name": "Cy", "last_name": "Ito", "email": "cy@acme.com", "job_title": "",
                 "status": "Contacted", "company_id": "c1", "created_by": YANN, "hackathon_category": None},
            ],
            "profiles": [{"id": ME, "display_name": "me", "first_name": "Lukas", "last_name": "Hager", "signature": ""},
                         {"id": YANN, "display_name": "", "first_name": "Yann", "last_name": "A", "signature": ""}],
            "activities": [{"person_id": "p3", "date": (NOW - timedelta(days=3)).isoformat(), "logged_by": YANN,
                            "channel": "Email", "direction": "outgoing"}],
        }
        self.calls = []

    def _http(self, method, path, body=None, params=None, auth=True, prefer=None):
        self.calls.append((method, path, body))
        table = path.rsplit("/", 1)[-1]
        if method == "GET":
            if table == "user_roles":
                return [{"role": "user"}]
            rows = self.db[table]
            if table == "profiles" and params.get("id"):
                rows = [r for r in rows if r["id"] == params["id"][3:]]
            return rows if params.get("offset", 0) == 0 else []
        if method == "POST":
            row = {**body, "id": f"{table}-{len(self.db[table]) + 1}"}
            if table == "people":
                row.update(status="New", created_by=ME, hackathon_category=None)
                row.setdefault("job_title", "")
            if table == "activities":
                for p in self.db["people"]:  # the CRM trigger: New -> Contacted
                    if p["id"] == body["person_id"] and p["status"] == "New":
                        p["status"] = "Contacted"
            self.db[table].append(row)
            return [row]


def crm():
    c = FakeCRM()
    c.load()
    return c


class Planning(unittest.TestCase):
    def test_existing_contact(self):
        plan = crm().plan("ANA@acme.com ", "Ana Silva")
        self.assertEqual(plan["person"]["id"], "p1")
        self.assertEqual(plan["block"], "")

    def test_declined_is_blocked(self):
        self.assertIn("Declined", crm().plan("bo@acme.com", "Bo Ng")["block"])

    def test_recent_contact_by_teammate_is_blocked(self):
        c = crm()
        self.assertIn("Yann A", c.plan("cy@acme.com", "Cy Ito")["block"])
        self.assertEqual(c.plan("cy@acme.com", "Cy Ito", recontact=True)["block"], "")

    def test_new_contact_reuses_company_by_name(self):
        plan = crm().plan("dee@other.com", "Dee Roe", company=" acme corp ")
        self.assertEqual((plan["company_id"], plan["new_company"]), ("c1", False))

    def test_new_contact_company_from_colleague_domain(self):
        plan = crm().plan("dee@acme.com", "Dee Roe")
        self.assertEqual(plan["company_name"], "Acme Corp")

    def test_new_contact_without_company_is_a_problem(self):
        self.assertIn("company", crm().plan("dee@gmail.com", "Dee Roe")["problem"])

    def test_similar_company_warning(self):
        self.assertEqual(crm().similar_companies("Acme"), ["Acme Corp"])


class Recording(unittest.TestCase):
    def test_new_contact_and_company_are_created_then_logged(self):
        c = crm()
        plan = c.plan("dee@newco.io", "Dee Van Roe", company="NewCo")
        note = c.record_email(plan, "dee@newco.io", "Dee Van Roe", "Hello", "Body", job_title="CTO")
        self.assertEqual(note, "Logged, new company + contact")
        person = c.db["people"][-1]
        self.assertEqual((person["first_name"], person["last_name"], person["job_title"]), ("Dee", "Van Roe", "CTO"))
        act = c.db["activities"][-1]
        self.assertEqual((act["channel"], act["direction"], act["summary"]), ("Email", "outgoing", "Email: Hello"))
        self.assertEqual(person["status"], "Contacted")
        # a second email to the same address in the same run must not create a duplicate
        c.record_email(c.plan("dee@newco.io", "Dee Van Roe", recontact=True), "dee@newco.io", "Dee", "Again", "B")
        self.assertEqual(sum(p["email"] == "dee@newco.io" for p in c.db["people"]), 1)

    def test_existing_contact_only_gets_an_activity(self):
        c = crm()
        self.assertEqual(c.record_email(c.plan("ana@acme.com", "Ana"), "ana@acme.com", "Ana", "Hi", "B"), "Logged")
        self.assertFalse(any(path.endswith("/people") and m == "POST" for m, path, _ in c.calls))


class Campaigns(unittest.TestCase):
    def write(self, text, name="c.csv"):
        d = Path(tempfile.mkdtemp())
        (d / name).write_text(text, encoding="utf-8")
        return d / name

    def test_template_and_placeholders(self):
        tpl = self.write("Subject: Hi {{company}}\n\nHi {{first_name}},\n\n{{my_name}}\n", "t.txt")
        rows = outreach.load_rows(self.write("﻿To,Name,Company\nana@acme.com,Ana Silva,Acme Corp\n"),
                                  outreach.read_template(tpl))
        items, problems = outreach.prepare(rows, outreach.read_template(tpl), {}, crm(), False)
        self.assertEqual(problems, [])
        self.assertEqual(items[0]["subject"], "Hi Acme Corp")
        self.assertEqual(items[0]["body"], "Hi Ana,\n\nLukas Hager")

    def test_problems_stop_before_sending(self):
        tpl = ("S", "Hi {{first_name}} at {{company}}")
        rows = outreach.load_rows(self.write("to,name,company\nnot-an-email,X,\na@b.com,Al,\na@b.com,Al,\n"), tpl)
        _, problems = outreach.prepare(rows, tpl, {}, None, False)
        text = " | ".join(problems)
        self.assertIn("not an email address", text)
        self.assertIn("{{company}}", text)
        self.assertIn("twice", text)

    def test_tracker_keeps_manual_columns(self):
        path = self.write("x").with_suffix(".xlsx")
        items = [{"to": "a@b.com", "name": "Al", "subject": "S"}]
        outreach.write_tracker(path, items, {"a@b.com": {"Status": "Sent", "CRM": "Logged", "Replied?": "yes"}})
        state = outreach.read_tracker(path)
        self.assertEqual((state["a@b.com"]["CRM"], state["a@b.com"]["Replied?"]), ("Logged", "yes"))


if __name__ == "__main__":
    unittest.main()
