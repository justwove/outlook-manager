"""Tests du mappage OWA -> dicts, du texte et des dates, sans navigateur ni session."""
import datetime as dt
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import owa_mapping  # noqa: E402

MAIL = {
    "@odata.type": "#Microsoft.OutlookServices.Message", "Id": "AAA=/+",
    "Subject": "Devis", "From": {"EmailAddress": {"Name": "Jean", "Address": "jean@example.test"}},
    "ToRecipients": [{"EmailAddress": {"Name": "Moi", "Address": "moi@example.test"}}],
    "CcRecipients": [], "ReceivedDateTime": "2026-12-29T08:30:00Z", "IsRead": False,
    "HasAttachments": True,
    "Attachments": [{"Name": "devis.pdf", "IsInline": False}, {"Name": "logo.png", "IsInline": True}],
}


class MappingTests(unittest.TestCase):
    def test_mail_to_dict(self):
        d = owa_mapping.mail_to_dict(MAIL)
        self.assertEqual(d["entry_id"], "AAA=/+")
        self.assertEqual(d["sender"], "Jean")
        self.assertEqual(d["sender_email"], "jean@example.test")
        self.assertTrue(d["unread"])
        self.assertEqual(d["attachments"], ["devis.pdf"])  # l'image inline est masquée
        self.assertIsInstance(d["received"], dt.datetime)
        self.assertIsNone(d["received"].tzinfo)

    def test_parse_utc_converts_to_local_naive(self):
        got = owa_mapping.parse_utc("2026-12-29T08:30:00Z")
        expected = dt.datetime(2026, 12, 29, 8, 30, tzinfo=dt.timezone.utc).astimezone().replace(tzinfo=None)
        self.assertEqual(got, expected)
        self.assertEqual(owa_mapping.parse_utc({"DateTime": "2026-12-29T08:30:00.0000000", "TimeZone": "UTC"}), expected)
        self.assertIsNone(owa_mapping.parse_utc(None))

    def test_event_all_day_not_shifted(self):
        e = {"Id": "e1", "Subject": "Congé", "IsAllDay": True, "Type": "SingleInstance",
             "Start": {"DateTime": "2026-12-30T00:00:00.0000000"}, "End": {"DateTime": "2026-12-31T00:00:00.0000000"}}
        d = owa_mapping.event_to_dict(e)
        self.assertEqual(d["start"], dt.datetime(2026, 12, 30))
        self.assertTrue(d["all_day"])
        self.assertFalse(d["recurring"])

    def test_event_teams_and_recurring(self):
        e = {"Id": "e2", "Subject": "Point", "IsAllDay": False, "Type": "Occurrence", "SeriesMasterId": "m",
             "IsOnlineMeeting": True, "OnlineMeetingProvider": "TeamsForBusiness",
             "Start": {"DateTime": "2026-12-30T09:00:00"}, "End": {"DateTime": "2026-12-30T09:30:00"},
             "Location": {"DisplayName": "Microsoft Teams Meeting"}, "Organizer": {"EmailAddress": {"Name": "Sasha"}}}
        d = owa_mapping.event_to_dict(e)
        self.assertTrue(d["teams"])
        self.assertTrue(d["recurring"])
        self.assertEqual(d["organizer"], "Sasha")
        self.assertFalse(owa_mapping.event_to_dict({"Id": "x", "Start": {}, "End": {}})["teams"])

    def test_person_mapping(self):
        p = {"DisplayName": "Marie Dupont", "CompanyName": "ACME", "JobTitle": "RSSI",
             "Department": "SSI", "PersonType": {"Class": "Person", "Subclass": "OrganizationUser"},
             "ScoredEmailAddresses": [{"Address": "autre@x.test", "RelevanceScore": 1},
                                      {"Address": "marie@acme.test", "RelevanceScore": 9}],
             "Phones": [{"Type": "Mobile", "Number": "0600"}, {"Type": "Business", "Number": "0100"}]}
        d = owa_mapping.person_to_dict(p)
        self.assertEqual(d["smtp"], "marie@acme.test")
        self.assertEqual((d["phone"], d["mobile"]), ("0100", "0600"))
        self.assertEqual(d["gal"], "annuaire")
        self.assertEqual(owa_mapping.person_to_dict({"PersonType": {"Class": "Group"}})["type"], "liste de distribution")

    def test_contact_mapping(self):
        d = owa_mapping.contact_to_dict({"Id": "c", "DisplayName": "Paul", "EmailAddresses": [{"Address": "p@x.test"}],
                                 "BusinessPhones": ["0102"], "MobilePhone1": "0603"})
        self.assertEqual((d["emails"], d["phone"], d["mobile"]), (["p@x.test"], "0102", "0603"))


class TextTests(unittest.TestCase):
    def test_html_to_text(self):
        html = ("<html><head><style>p{color:red}</style></head><body><p>Bonjour&nbsp;Jean,</p>"
                "<div>Ligne 2<br>Ligne 3</div><table><tr><td>a</td><td>b</td></tr></table>"
                "<script>x()</script></body></html>")
        text = owa_mapping.html_to_text(html)
        self.assertIn("Bonjour Jean,", text)
        self.assertIn("Ligne 2\nLigne 3", text)
        self.assertNotIn("color", text)
        self.assertNotIn("x()", text)
        self.assertEqual(owa_mapping.html_to_text("texte brut"), "texte brut")
        self.assertEqual(owa_mapping.html_to_text(""), "")

    def test_html_to_text_links_and_broken_markup(self):
        text = owa_mapping.html_to_text('<p>Voir <a href="https://x.test/doc">le document</a> et '
                                '<a href="https://y.test">https://y.test</a><br/>fin</p>')
        self.assertIn("le document <https://x.test/doc>", text)
        self.assertEqual(text.count("https://y.test"), 1)  # lien déjà lisible : pas de doublon
        self.assertIn("\nfin", text)
        long_link = "https://suivi.test/" + "a" * 400
        self.assertNotIn("suivi.test", owa_mapping.html_to_text(f'<a href="{long_link}">Cliquer</a>'))
        # <head> jamais refermé : le corps doit rester lisible
        self.assertEqual(owa_mapping.html_to_text("<html><head><style>x{}</style><body><p>Bonjour</p>"), "Bonjour")

    def test_safe_filename_and_write_unique(self):
        import tempfile
        self.assertEqual(owa_mapping.safe_filename("../../etc/passwd"), "passwd")
        self.assertEqual(owa_mapping.safe_filename("C:\\tmp\\devis.pdf"), "devis.pdf")
        self.assertEqual(owa_mapping.safe_filename(".."), "piece-jointe")
        self.assertEqual(owa_mapping.safe_filename(None), "piece-jointe")
        with tempfile.TemporaryDirectory() as tmp:
            first = owa_mapping.write_unique(tmp, "a.pdf", b"1")
            second = owa_mapping.write_unique(tmp, "a.pdf", b"2")
            self.assertNotEqual(first, second)
            self.assertTrue(second.endswith("a (2).pdf"))
            with open(first, "rb") as handle:
                self.assertEqual(handle.read(), b"1")  # jamais écrasé


class SearchTests(unittest.TestCase):
    def test_kql_quote_strips_breaking_characters(self):
        self.assertEqual(owa_mapping.kql_quote('a "b" c\\d'), '"a b c d"')


class ZoneTests(unittest.TestCase):
    def test_local_zone(self):
        with mock.patch.dict(os.environ, {"TZ": ":America/Argentina/Buenos_Aires"}):
            self.assertEqual(owa_mapping.local_zone(), "America/Argentina/Buenos_Aires")
        for unusable in ("UTC", "CET-1CEST", "../etc/passwd"):
            with mock.patch.dict(os.environ, {"TZ": unusable}):
                self.assertIsNone(owa_mapping.local_zone())
        with mock.patch.dict(os.environ, {"TZ": ""}), \
                mock.patch.object(owa_mapping.os.path, "realpath", return_value="/usr/share/zoneinfo/posix/Europe/Paris"):
            self.assertEqual(owa_mapping.local_zone(), "Europe/Paris")


if __name__ == "__main__":
    unittest.main()
