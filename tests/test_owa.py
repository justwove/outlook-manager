"""Tests du backend OWA sans navigateur : mappage REST -> dicts et construction des requêtes."""
import datetime as dt
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import owa  # noqa: E402


class FakeSession(owa.OwaSession):
    """OwaSession sans navigateur : request() est simulé."""

    def __init__(self, responses):
        self._init_state()
        self.calls = []
        self._responses = responses
        self._account = "moi@example.test"

    def request(self, method, path, params=None, body=None, prefer="", binary=False):
        self.calls.append((method, path, params, body, prefer))
        for prefix, response in self._responses:
            if path.startswith(prefix):
                return response(params) if callable(response) else response
        raise AssertionError(f"appel inattendu : {method} {path}")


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
        d = owa.mail_to_dict(MAIL)
        self.assertEqual(d["entry_id"], "AAA=/+")
        self.assertEqual(d["sender"], "Jean")
        self.assertEqual(d["sender_email"], "jean@example.test")
        self.assertTrue(d["unread"])
        self.assertEqual(d["attachments"], ["devis.pdf"])  # l'image inline est masquée
        self.assertIsInstance(d["received"], dt.datetime)
        self.assertIsNone(d["received"].tzinfo)

    def test_parse_utc_converts_to_local_naive(self):
        got = owa.parse_utc("2026-12-29T08:30:00Z")
        expected = dt.datetime(2026, 12, 29, 8, 30, tzinfo=dt.timezone.utc).astimezone().replace(tzinfo=None)
        self.assertEqual(got, expected)
        self.assertEqual(owa.parse_utc({"DateTime": "2026-12-29T08:30:00.0000000", "TimeZone": "UTC"}), expected)
        self.assertIsNone(owa.parse_utc(None))

    def test_event_all_day_not_shifted(self):
        e = {"Id": "e1", "Subject": "Congé", "IsAllDay": True, "Type": "SingleInstance",
             "Start": {"DateTime": "2026-12-30T00:00:00.0000000"}, "End": {"DateTime": "2026-12-31T00:00:00.0000000"}}
        d = owa.event_to_dict(e)
        self.assertEqual(d["start"], dt.datetime(2026, 12, 30))
        self.assertTrue(d["all_day"])
        self.assertFalse(d["recurring"])

    def test_event_teams_and_recurring(self):
        e = {"Id": "e2", "Subject": "Point", "IsAllDay": False, "Type": "Occurrence", "SeriesMasterId": "m",
             "IsOnlineMeeting": True, "OnlineMeetingProvider": "TeamsForBusiness",
             "Start": {"DateTime": "2026-12-30T09:00:00"}, "End": {"DateTime": "2026-12-30T09:30:00"},
             "Location": {"DisplayName": "Microsoft Teams Meeting"}, "Organizer": {"EmailAddress": {"Name": "Sasha"}}}
        d = owa.event_to_dict(e)
        self.assertTrue(d["teams"])
        self.assertTrue(d["recurring"])
        self.assertEqual(d["organizer"], "Sasha")
        self.assertFalse(owa.event_to_dict({"Id": "x", "Start": {}, "End": {}})["teams"])

    def test_person_mapping(self):
        p = {"DisplayName": "Marie Dupont", "CompanyName": "ACME", "JobTitle": "RSSI",
             "Department": "SSI", "PersonType": {"Class": "Person", "Subclass": "OrganizationUser"},
             "ScoredEmailAddresses": [{"Address": "autre@x.test", "RelevanceScore": 1},
                                      {"Address": "marie@acme.test", "RelevanceScore": 9}],
             "Phones": [{"Type": "Mobile", "Number": "0600"}, {"Type": "Business", "Number": "0100"}]}
        d = owa.person_to_dict(p)
        self.assertEqual(d["smtp"], "marie@acme.test")
        self.assertEqual((d["phone"], d["mobile"]), ("0100", "0600"))
        self.assertEqual(d["gal"], "annuaire")
        self.assertEqual(owa.person_to_dict({"PersonType": {"Class": "Group"}})["type"], "liste de distribution")

    def test_contact_mapping(self):
        d = owa.contact_to_dict({"Id": "c", "DisplayName": "Paul", "EmailAddresses": [{"Address": "p@x.test"}],
                                 "BusinessPhones": ["0102"], "MobilePhone1": "0603"})
        self.assertEqual((d["emails"], d["phone"], d["mobile"]), (["p@x.test"], "0102", "0603"))


class TextTests(unittest.TestCase):
    def test_html_to_text(self):
        html = ("<html><head><style>p{color:red}</style></head><body><p>Bonjour&nbsp;Jean,</p>"
                "<div>Ligne 2<br>Ligne 3</div><table><tr><td>a</td><td>b</td></tr></table>"
                "<script>x()</script></body></html>")
        text = owa.html_to_text(html)
        self.assertIn("Bonjour Jean,", text)
        self.assertIn("Ligne 2\nLigne 3", text)
        self.assertNotIn("color", text)
        self.assertNotIn("x()", text)
        self.assertEqual(owa.html_to_text("texte brut"), "texte brut")
        self.assertEqual(owa.html_to_text(""), "")

    def test_html_to_text_links_and_broken_markup(self):
        text = owa.html_to_text('<p>Voir <a href="https://x.test/doc">le document</a> et '
                                '<a href="https://y.test">https://y.test</a><br/>fin</p>')
        self.assertIn("le document <https://x.test/doc>", text)
        self.assertEqual(text.count("https://y.test"), 1)  # lien déjà lisible : pas de doublon
        self.assertIn("\nfin", text)
        long_link = "https://suivi.test/" + "a" * 400
        self.assertNotIn("suivi.test", owa.html_to_text(f'<a href="{long_link}">Cliquer</a>'))
        # <head> jamais refermé : le corps doit rester lisible
        self.assertEqual(owa.html_to_text("<html><head><style>x{}</style><body><p>Bonjour</p>"), "Bonjour")

    def test_safe_filename_and_write_unique(self):
        import tempfile
        self.assertEqual(owa.safe_filename("../../etc/passwd"), "passwd")
        self.assertEqual(owa.safe_filename("C:\\tmp\\devis.pdf"), "devis.pdf")
        self.assertEqual(owa.safe_filename(".."), "piece-jointe")
        self.assertEqual(owa.safe_filename(None), "piece-jointe")
        with tempfile.TemporaryDirectory() as tmp:
            first = owa.write_unique(tmp, "a.pdf", b"1")
            second = owa.write_unique(tmp, "a.pdf", b"2")
            self.assertNotEqual(first, second)
            self.assertTrue(second.endswith("a (2).pdf"))
            with open(first, "rb") as handle:
                self.assertEqual(handle.read(), b"1")  # jamais écrasé


class RequestTests(unittest.TestCase):
    def test_search_builds_kql(self):
        s = FakeSession([("/me/mailfolders/inbox/messages", {"value": [MAIL]})])
        out = s.search_mails("inbox", query="réunion budget", subject_only=True, sender="dupont",
                             since=dt.datetime(2026, 8, 1), until=dt.datetime(2026, 12, 29, 23, 59, 59),
                             has_attachments=True, limit=10)
        params = s.calls[0][2]
        self.assertEqual(params["$search"],
                         '"subject:\\"réunion budget\\" from:\\"dupont\\" received>=2026-07-31 '
                         'received<=2026-12-30 hasattachments:true"')  # ±1 jour, affiné côté client
        self.assertNotIn("$orderby", params)
        self.assertEqual(len(out), 1)

    def test_list_unread_filter_and_id_quoting(self):
        s = FakeSession([("/me/mailfolders/", {"value": []})])
        s.list_mails("AAA=/+", 5, unread_only=True)
        method, path, params, *_ = s.calls[0]
        self.assertEqual(path, "/me/mailfolders/AAA%3D%2F%2B/messages")
        self.assertEqual(params["$filter"], "IsRead eq false")

    def test_resolve_folder_aliases_and_path(self):
        children = {"value": [{"Id": "ID-PROJ", "DisplayName": "Projets"}]}
        s = FakeSession([("/me/mailfolders/inbox/childfolders", children),
                         ("/me/mailfolders/msgfolderroot/childfolders", {"value": []})])
        self.assertEqual(s.resolve_folder("Corbeille"), "deleteditems")
        self.assertEqual(s.resolve_folder("sent"), "sentitems")
        self.assertEqual(s.resolve_folder("Boîte de réception/Projets"), "ID-PROJ")
        with self.assertRaises(owa.OwaError):
            s.resolve_folder("inbox/Inconnu")

    def test_calendar_range_cancelled_and_utc_params(self):
        events = {"value": [
            {"Id": "1", "Subject": "A", "Start": {"DateTime": "2026-12-30T09:00:00"}, "End": {"DateTime": "2026-12-30T10:00:00"}},
            {"Id": "2", "Subject": "B", "IsCancelled": True, "Start": {}, "End": {}}]}
        s = FakeSession([("/me/calendarview", events)])
        out = s.appointments_between(dt.datetime(2026, 12, 29), dt.datetime(2027, 1, 5))
        self.assertEqual([a["entry_id"] for a in out], ["1"])
        params = s.calls[0][2]
        self.assertTrue(params["startDateTime"].endswith("Z"))

    def test_calendar_drops_events_ending_at_range_start(self):
        events = {"value": [
            {"Id": "old", "Subject": "Hier", "IsAllDay": True, "Start": {"DateTime": "2026-12-28T00:00:00"}, "End": {"DateTime": "2026-12-29T00:00:00"}},
            {"Id": "ok", "Subject": "Aujourd'hui", "IsAllDay": True, "Start": {"DateTime": "2026-12-29T00:00:00"}, "End": {"DateTime": "2026-12-30T00:00:00"}}]}
        s = FakeSession([("/me/calendarview", events)])
        out = s.appointments_between(dt.datetime(2026, 12, 29), dt.datetime(2027, 1, 5))
        self.assertEqual([a["entry_id"] for a in out], ["ok"])

    def test_move_mail_posts_destination_without_deleting(self):
        s = FakeSession([("/me/messages/AAA%3D/move", {"Id": "AAA=", "Subject": "Devis"})])
        out = s.move_mail("AAA=", "ID-PROJ")
        method, path, _, body, _ = s.calls[0]
        self.assertEqual((method, path, body), ("POST", "/me/messages/AAA%3D/move", {"DestinationId": "ID-PROJ"}))
        self.assertEqual(out, {"entry_id": "AAA=", "subject": "Devis"})
        self.assertNotIn("DELETE", [c[0] for c in s.calls])

    def test_forward_event_requires_send(self):
        s = FakeSession([])
        with self.assertRaises(owa.OwaError):
            s.forward_event("e", ["a@x.test"], None, send=False)

    def test_forward_mail_draft_does_not_send(self):
        s = FakeSession([("/me/messages/m1/createforward", {"Subject": "FW: x", "WebLink": ""})])
        with mock.patch.object(owa.subprocess, "Popen"):
            out = s.forward_mail("m1", ["a@x.test"], "pour info", send=False)
        self.assertEqual(s.calls[0][1], "/me/messages/m1/createforward")
        self.assertIn("brouillon", out["action"])
        self.assertNotIn("/forward", [c[1] for c in s.calls][0].replace("createforward", ""))

    def test_resolve_recipient_ambiguity(self):
        people = {"value": [
            {"DisplayName": "Jean Dupont", "PersonType": {"Class": "Person", "Subclass": "OrganizationUser"},
             "ScoredEmailAddresses": [{"Address": "j1@x.test", "RelevanceScore": 1}]},
            {"DisplayName": "Jeanne Dupont", "PersonType": {"Class": "Person", "Subclass": "OrganizationUser"},
             "ScoredEmailAddresses": [{"Address": "j2@x.test", "RelevanceScore": 1}]}]}
        s = FakeSession([("/me/people", people)])
        with self.assertRaises(owa.OwaError):
            s.resolve_recipient("dupont")
        self.assertEqual(s.resolve_recipient("jean dupont")["smtp"], "j1@x.test")

    def test_folder_names_with_slash_emoji_and_ambiguity(self):
        root = {"value": [
            {"Id": "ID-TEST", "DisplayName": "Divers/Test"},
            {"Id": "ID-LIC", "DisplayName": "Notes / Frais 📒"},
            {"Id": "ID-P24", "DisplayName": "Projets 2024 🚀", "ChildFolderCount": 1},
            {"Id": "ID-P25", "DisplayName": "Projets 2025 🚀"}]}
        s = FakeSession([("/me/mailfolders/msgfolderroot/childfolders", root),
                         ("/me/mailfolders/ID-P24/childfolders", {"value": [{"Id": "ID-C", "DisplayName": "Client A"}]}),
                         ("/me/mailfolders/inbox", {"DisplayName": "Inbox"})])
        self.assertEqual(s.resolve_folder("Divers/Test"), "ID-TEST")       # « / » dans le nom
        self.assertEqual(s.resolve_folder("Notes / Frais"), "ID-LIC")   # émoji omis
        self.assertEqual(s.resolve_folder("projets 2025"), "ID-P25")
        self.assertEqual(s.resolve_folder("Projets 2024/client a"), "ID-C")
        self.assertEqual(s.resolve_folder("frais"), "ID-LIC")             # fragment unique
        self.assertEqual(s.find_folder("Projets 2024/Client A")["name"], "Projets 2024 🚀/Client A")
        self.assertEqual(s.find_folder("reception", with_name=True), {"id": "inbox", "name": "Inbox"})
        with self.assertRaises(owa.OwaError) as ctx:
            s.resolve_folder("Projets")                                   # 2024 ou 2025 ?
        self.assertIn("ambigu", str(ctx.exception))
        with self.assertRaises(owa.OwaError) as ctx:
            s.resolve_folder("Inexistant")
        self.assertIn("Divers/Test", str(ctx.exception))                    # liste des dossiers
        # un seul listing de la racine malgré toutes ces résolutions
        self.assertEqual(sum(1 for c in s.calls if "msgfolderroot" in c[1]), 1)

    def test_search_refines_dates_and_attachments_and_stops_at_limit(self):
        def mail(i, when, atts):
            return {"Id": f"m{i}", "ReceivedDateTime": when, "Attachments": atts}
        local = lambda y, m, d, h: dt.datetime(y, m, d, h).astimezone().astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        pdf, logo = [{"Name": "Devis.PDF"}], [{"Name": "logo.png", "IsInline": True}]
        rows = [mail(1, local(2026, 12, 2, 9), pdf),       # gardé
                mail(2, local(2026, 11, 30, 23), pdf),     # avant --since (élargissement KQL)
                mail(3, local(2026, 12, 3, 9), logo),      # image de signature seulement
                mail(4, local(2026, 12, 4, 9), pdf),       # gardé
                mail(5, local(2026, 12, 5, 9), pdf)]       # au-delà de la limite
        s = FakeSession([("/me/mailfolders/inbox/messages", {"value": rows})])
        out = s.search_mails("inbox", since=dt.datetime(2026, 12, 1), attachment_name=".pdf", limit=2)
        self.assertEqual([m["entry_id"] for m in out], ["m1", "m4"])
        with self.assertRaises(owa.OwaError):
            s.search_mails("inbox")  # aucune condition

    def test_kql_quote_strips_breaking_characters(self):
        self.assertEqual(owa.kql_quote('a "b" c\\d'), '"a b c d"')

    def test_pagination_follows_next_link_lazily(self):
        pages = {"/me/x": {"value": [1, 2], "@odata.nextLink": "https://outlook.office.com/api/v2.0/me/x?$skip=2"},
                 "/me/x?$skip=2": {"value": [3, 4], "@odata.nextLink": "https://h/api/v2.0/me/x?$skip=4"},
                 "/me/x?$skip=4": {"value": [5]}}
        s = FakeSession([])
        s.request = lambda method, path, params=None, **kw: (s.calls.append(path), pages[path])[1]
        self.assertEqual(s.get_all("/me/x", None, 3), [1, 2, 3])
        self.assertEqual(len(s.calls), 2)  # la 3e page n'est pas demandée
        self.assertEqual(s.get_all("/me/x", None, None), [1, 2, 3, 4, 5])

    def test_read_mail_text_body_fallback_and_attachment_errors(self):
        import tempfile
        message = dict(MAIL, Body={"ContentType": "HTML", "Content": "<p>Bonjour</p>"}, BodyPreview="aperçu",
                       Attachments=[{"Id": "a1", "Name": "devis.pdf"}, {"Id": "a2", "Name": "lien.url"},
                                    {"Id": "a3", "Name": "logo.png", "IsInline": True}])

        def value(_params):
            raise owa.OwaError("pas de contenu")
        s = FakeSession([("/me/messages/M/attachments/a1/$value", b"%PDF"),
                         ("/me/messages/M/attachments/a2/$value", value),
                         ("/me/messages/M", message)])
        with tempfile.TemporaryDirectory() as tmp:
            data, saved = s.read_mail("M", attachments_dir=tmp)
            self.assertEqual(data["body"], "Bonjour")
            self.assertEqual([os.path.basename(p) for p in saved], ["devis.pdf"])
            self.assertEqual(len(data["attachment_errors"]), 1)   # le mail reste lisible
        self.assertIn("IdType", owa.BASE_PREFER)
        empty = dict(MAIL, Body={"ContentType": "Text", "Content": ""}, BodyPreview="aperçu")
        self.assertEqual(FakeSession([("/me/messages/M", empty)]).read_mail("M")[0]["body"], "aperçu")
        plain = dict(MAIL, Body={"ContentType": "Text", "Content": "a < b"})
        self.assertEqual(FakeSession([("/me/messages/M", plain)]).read_mail("M")[0]["body"], "a < b")

    def test_forward_resolves_names_and_rejects_empty(self):
        people = {"value": [{"DisplayName": "Jean Dupont", "PersonType": {"Class": "Person", "Subclass": "OrganizationUser"},
                             "ScoredEmailAddresses": [{"Address": "jean@x.test", "RelevanceScore": 1}]}]}
        s = FakeSession([("/me/people", people), ("/me/messages/m1/forward", None),
                         ("/me/messages/m1", {"Subject": "Devis"})])
        out = s.forward_mail("m1", ["a@x.test", "jean dupont"], send=True)
        self.assertEqual(out["to"], ["a@x.test", "jean@x.test"])
        post = [c for c in s.calls if c[0] == "POST"]
        self.assertEqual(len(post), 1)
        self.assertEqual([r["EmailAddress"]["Address"] for r in post[0][3]["ToRecipients"]], out["to"])
        with self.assertRaises(owa.OwaError):
            s.forward_mail("m1", ["  "], send=True)

    def test_invitations_all_day_and_teams_filter_before_limit(self):
        def row(i, teams, all_day=False):
            event = {"IsAllDay": all_day, "Start": {"DateTime": "2026-12-30T00:00:00"}, "End": {"DateTime": "2026-12-31T00:00:00"},
                     "OnlineMeetingProvider": "TeamsForBusiness" if teams else ""}
            return {"Id": f"i{i}", "MeetingMessageType": "MeetingRequest", "Event": event}
        rows = [row(1, False), row(2, True, all_day=True), row(3, False), row(4, True)]
        s = FakeSession([("/me/mailfolders/inbox/messages", {"value": rows})])
        out = s.list_invitations("inbox", teams=True, limit=2)
        self.assertEqual([i["entry_id"] for i in out], ["i2", "i4"])   # filtre avant la limite
        self.assertEqual(out[0]["start"], dt.datetime(2026, 12, 30))   # journée entière : non décalée
        self.assertEqual(out[0]["kind"], "demande")

    def test_check_store(self):
        s = FakeSession([])
        s.check_store(None)
        s.check_store("moi@example.test")
        with self.assertRaises(owa.OwaError):
            s.check_store("ext@autre.test")


class FakePage:
    """Page dont evaluate() rend des réponses programmées pour FETCH_JS."""
    url = "https://outlook.cloud.microsoft/mail/"

    def __init__(self, results):
        self.results = list(results)
        self.fetches = 0

    def evaluate(self, script, arg=None):
        if script is owa.FETCH_JS:
            self.fetches += 1
            return self.results.pop(0)
        return None

    def wait_for_timeout(self, _ms):
        pass


class RetryTests(unittest.TestCase):
    """Une écriture n'est rejouée que si le serveur ne l'a pas traitée."""

    def session(self, results, fresh=True):
        s = owa.OwaSession.__new__(owa.OwaSession)
        s._init_state()
        s._page = FakePage(results)
        s._wait_fresh_token = lambda timeout=30: fresh
        s.reloads = 0

        def reload():
            s.reloads += 1
        s._open_and_capture = reload
        return s

    def test_post_timeout_is_never_replayed(self):
        s = self.session([{"status": 0, "text": "timeout"}])
        with self.assertRaises(owa.OwaError) as ctx:
            s.request("POST", "/me/messages/m/move", body={"DestinationId": "x"})
        self.assertEqual(s._page.fetches, 1)
        self.assertIn("peut-être été effectuée", str(ctx.exception))

    def test_post_401_is_replayed_once_token_refreshed(self):
        s = self.session([{"status": 401, "text": ""}, {"status": 201, "text": '{"Id": "n"}'}])
        self.assertEqual(s.request("POST", "/me/messages/m/move", body={}), {"Id": "n"})
        self.assertEqual((s._page.fetches, s.reloads), (2, 0))

    def test_401_then_reload_when_token_does_not_change(self):
        s = self.session([{"status": 401, "text": ""}, {"status": 200, "text": "{}"}], fresh=False)
        self.assertEqual(s.request("GET", "/me"), {})
        self.assertEqual((s._page.fetches, s.reloads), (2, 1))

    def test_get_retried_once_after_timeout_or_throttling(self):
        s = self.session([{"status": 0, "text": "network"}, {"status": 200, "text": '{"a": 1}'}])
        self.assertEqual(s.request("GET", "/me"), {"a": 1})
        with mock.patch.object(owa.time, "sleep"):
            s = self.session([{"status": 429, "text": ""}, {"status": 200, "text": "{}"}])
            self.assertEqual(s.request("GET", "/me"), {})
            s = self.session([{"status": 503, "text": ""}])
            with self.assertRaises(owa.OwaError):
                s.request("POST", "/me/x", body={})
            self.assertEqual(s._page.fetches, 1)

    def test_errors_are_readable(self):
        long_id = "A" * 152
        s = self.session([{"status": 404, "text": '{"error": {"code": "ErrorItemNotFound", "message": "x"}}'}])
        with self.assertRaises(owa.OwaError) as ctx:
            s.request("GET", f"/me/messages/{long_id}")
        self.assertIn("introuvable", str(ctx.exception))
        self.assertNotIn(long_id, str(ctx.exception))        # identifiant abrégé
        s = self.session([{"status": 200, "text": "<html>"}])
        with self.assertRaises(owa.OwaError):
            s.request("GET", "/me")
        s = self.session([{"status": 500, "b64": ""}])
        with self.assertRaises(owa.OwaError) as ctx:
            s.request("GET", "/me/x/$value", binary=True)
        self.assertNotIn("None", str(ctx.exception))

    def test_prefer_always_asks_immutable_ids(self):
        s = self.session([{"status": 200, "text": "{}"}])
        seen = {}
        original = s._page.evaluate
        s._page.evaluate = lambda script, arg=None: (seen.update(arg or {}), original(script, arg))[1]
        s.request("GET", "/me", prefer='outlook.body-content-type="html"')
        self.assertIn('IdType="ImmutableId"', seen["prefer"])
        self.assertIn("body-content-type", seen["prefer"])
        self.assertTrue(seen["url"].startswith("/api/"))     # toujours relatif à l'origine de la page


class BrowserProcessTests(unittest.TestCase):
    def test_own_chrome_recognised_even_with_rewritten_cmdline(self):
        profile = "/home/u/.local/share/outlook-manager/chrome-profile"
        with mock.patch.object(owa, "profile_dir", return_value=profile):
            # Chrome réécrit sa ligne de commande en une chaîne séparée par des espaces
            flat = f"/opt/chrome --headless=new --user-data-dir={profile} --remote-debugging-port=9223 about:blank "
            with mock.patch.object(owa, "_cmdline", return_value=flat):
                self.assertTrue(owa._is_own(1))
            child = f"/opt/chrome --type=renderer --user-data-dir={profile} "
            with mock.patch.object(owa, "_cmdline", return_value=child):
                self.assertFalse(owa._is_own(1))       # processus enfant
            other = f"/opt/chrome --user-data-dir={profile}-autre "
            with mock.patch.object(owa, "_cmdline", return_value=other):
                self.assertFalse(owa._is_own(1))       # autre profil au nom voisin
            with mock.patch.object(owa, "_cmdline", return_value=""):
                self.assertFalse(owa._is_own(1))

    def test_cdp_command_fails_quietly_without_browser(self):
        with mock.patch.dict(os.environ, {"OLM_CDP_PORT": "1"}):
            self.assertFalse(owa.cdp_command("Browser.close"))

    def test_emergency_exit_stops_chrome_only_when_in_charge(self):
        for in_charge in (True, False):
            with mock.patch.object(owa, "browser_stop") as stop, mock.patch.object(owa.os, "_exit") as leave:
                owa.stop_on_exit(in_charge)
                try:
                    owa.emergency_exit(15)
                finally:
                    owa.stop_on_exit(False)
                self.assertEqual(stop.called, in_charge)
                leave.assert_called_once_with(143)


class LockTests(unittest.TestCase):
    def test_lock_is_exclusive_between_processes_and_reentrant(self):
        import subprocess
        import tempfile
        with tempfile.TemporaryDirectory() as tmp, mock.patch.dict(os.environ, {"XDG_DATA_HOME": tmp}):
            with owa.exclusive():
                with owa.exclusive():        # réentrant dans le même processus
                    pass
                code = ("import sys; sys.path.insert(0, %r); from outlook_manager import owa\n"
                        "try:\n    owa.acquire_lock(0.3)\n    print('pris')\n"
                        "except owa.OwaError:\n    print('refusé')") % os.path.join(os.path.dirname(__file__), "..", "src")
                out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                                     env=dict(os.environ)).stdout.strip()
                self.assertEqual(out, "refusé")
            out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                                 env=dict(os.environ)).stdout.strip()
            self.assertEqual(out, "pris")


if __name__ == "__main__":
    unittest.main()


class CreateFolderTests(unittest.TestCase):
    def test_creates_under_parent_with_name_as_is(self):
        s = FakeSession([("/me/mailfolders/ID-P/childfolders", lambda params: {"value": []} if params else
                          {"Id": "ID-NEW", "DisplayName": "2026/03 Client - Audit"})])
        got = s.create_folder("  2026/03  Client - Audit ", "ID-P")
        self.assertEqual(got, {"id": "ID-NEW", "name": "2026/03 Client - Audit", "created": True})
        method, path, _, body, _ = s.calls[-1]
        self.assertEqual((method, body), ("POST", {"DisplayName": "2026/03 Client - Audit"}))
        self.assertTrue(path.endswith("/me/mailfolders/ID-P/childfolders"))

    def test_existing_folder_is_returned_without_post(self):
        s = FakeSession([("/me/mailfolders/msgfolderroot/childfolders",
                          {"value": [{"Id": "ID-X", "DisplayName": "Équipe 🙂"}]})])
        got = s.create_folder("équipe 🙂")
        self.assertEqual(got, {"id": "ID-X", "name": "Équipe 🙂", "created": False})
        self.assertEqual([c[0] for c in s.calls], ["GET"])

    def test_rejects_empty_and_too_long_names(self):
        s = FakeSession([])
        for bad in ("", "   ", "x" * 256):
            with self.assertRaises(owa.OwaError):
                s.create_folder(bad)
        self.assertEqual(s.calls, [])

    def test_unconfirmed_creation_is_an_error(self):
        s = FakeSession([("/me/mailfolders/msgfolderroot/childfolders",
                          lambda params: {"value": []} if params else None)])
        with self.assertRaises(owa.OwaError):
            s.create_folder("Nouveau")


class RemoveEmptyFolderTests(unittest.TestCase):
    EMPTY = {"DisplayName": "Vieux", "TotalItemCount": 0, "ChildFolderCount": 0}

    def test_empty_folder_goes_to_deleted_items(self):
        s = FakeSession([("/me/mailfolders/ID-F/move", {"Id": "ID-F2"}), ("/me/mailfolders/ID-F", self.EMPTY)])
        self.assertEqual(s.remove_empty_folder("ID-F"), {"id": "ID-F2", "name": "Vieux"})
        method, path, _, body, _ = s.calls[-1]
        self.assertEqual((method, body), ("POST", {"DestinationId": "deleteditems"}))
        self.assertTrue(path.endswith("/me/mailfolders/ID-F/move"))

    def test_non_empty_or_unreadable_folder_is_refused(self):
        for info in ({"DisplayName": "A", "TotalItemCount": 1, "ChildFolderCount": 0},
                     {"DisplayName": "B", "TotalItemCount": 0, "ChildFolderCount": 2},
                     {"DisplayName": "C"}):
            s = FakeSession([("/me/mailfolders/ID-F", info)])
            with self.assertRaises(owa.OwaError):
                s.remove_empty_folder("ID-F")
            self.assertEqual([c[0] for c in s.calls], ["GET"])

    def test_system_folders_are_refused_without_any_call(self):
        s = FakeSession([])
        for system in ("msgfolderroot", "inbox", "deleteditems"):
            with self.assertRaises(owa.OwaError):
                s.remove_empty_folder(system)
        self.assertEqual(s.calls, [])

    def test_unconfirmed_removal_is_an_error(self):
        s = FakeSession([("/me/mailfolders/ID-F/move", None), ("/me/mailfolders/ID-F", self.EMPTY)])
        with self.assertRaises(owa.OwaError):
            s.remove_empty_folder("ID-F")
