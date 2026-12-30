"""Tests du backend OWA sans navigateur : mappage REST -> dicts et construction des requêtes."""
import datetime as dt
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import owa, owa_mapping  # noqa: E402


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


class CreateEventTests(unittest.TestCase):
    START, END = dt.datetime(2026, 8, 19, 14, 0), dt.datetime(2026, 8, 19, 16, 0)

    @staticmethod
    def session(existing=(), made=None):
        answer = {"Id": "EV-1", "Subject": "Rédaction", "ShowAs": "Free",
                  # la réponse réelle donne l'heure du fuseau du rendez-vous, pas de l'UTC
                  "Start": {"DateTime": "2026-08-19T14:00:00.0000000", "TimeZone": "Europe/Paris"},
                  "End": {"DateTime": "2026-08-19T16:00:00.0000000", "TimeZone": "Europe/Paris"}}
        return FakeSession([("/me/calendarview", {"value": list(existing)}),
                            ("/me/events", answer if made is None else made)])

    def existing(self, subject="Rédaction", start=None, show_as="Tentative"):
        utc = lambda value: {"DateTime": value.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")}  # noqa: E731
        return {"Id": "EV-0", "Subject": subject, "ShowAs": show_as,
                "Start": utc(start or self.START), "End": utc(self.END)}

    def test_posts_an_appointment_without_attendees(self):
        s = self.session()
        with mock.patch.object(owa_mapping, "local_zone", return_value="Europe/Paris"):
            got = s.create_event("  Rédaction  ", self.START, self.END, "free", "☐ Plan\n☐ Relecture")
        method, path, _, body, _ = s.calls[-1]
        self.assertEqual((method, path), ("POST", "/me/events"))
        self.assertEqual(body, {
            "Subject": "Rédaction", "ShowAs": "Free",
            "Start": {"DateTime": "2026-08-19T14:00:00", "TimeZone": "Europe/Paris"},
            "End": {"DateTime": "2026-08-19T16:00:00", "TimeZone": "Europe/Paris"},
            "Body": {"ContentType": "Text", "Content": "☐ Plan\n☐ Relecture"}})
        self.assertNotIn("Attendees", body)
        self.assertEqual((got["entry_id"], got["show_as"], got["created"]), ("EV-1", "free", True))
        self.assertEqual((got["start"], got["end"]), (self.START, self.END))  # pas décalées

    def test_html_body_and_utc_when_zone_unknown(self):
        s = self.session()
        with mock.patch.object(owa_mapping, "local_zone", return_value=None):
            s.create_event("Rédaction", self.START, self.END, body="<ul><li>Plan</li></ul>", html=True)
        body = s.calls[-1][3]
        self.assertEqual(body["Body"]["ContentType"], "HTML")
        self.assertEqual(body["ShowAs"], "Busy")
        self.assertEqual(body["Start"]["TimeZone"], "UTC")
        expected = self.START.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%S")
        self.assertEqual(body["Start"]["DateTime"], expected)

    def test_no_body_key_without_content(self):
        s = self.session()
        s.create_event("Rédaction", self.START, self.END)
        self.assertNotIn("Body", s.calls[-1][3])

    def test_same_subject_and_hours_is_not_created_twice(self):
        s = self.session(existing=[self.existing(subject="RÉDACTION")])
        got = s.create_event("rédaction", self.START, self.END, "free")
        self.assertEqual((got["entry_id"], got["created"], got["show_as"]), ("EV-0", False, "tentative"))
        self.assertEqual([c[0] for c in s.calls], ["GET"])

    def test_other_subject_or_other_hours_is_created(self):
        other_start = self.existing(start=self.START + dt.timedelta(minutes=30))
        s = self.session(existing=[self.existing(subject="Autre chose"), other_start,
                                   dict(self.existing(), IsCancelled=True)])
        self.assertTrue(s.create_event("Rédaction", self.START, self.END)["created"])

    def test_dry_run_checks_without_posting(self):
        s = self.session()
        got = s.create_event("Rédaction", self.START, self.END, "oof", dry_run=True)
        self.assertEqual((got["entry_id"], got["created"], got["show_as"]), ("", False, "oof"))
        self.assertEqual([c[0] for c in s.calls], ["GET"])

    def test_rejects_bad_input_without_any_call(self):
        s = self.session()
        for args in (("", self.START, self.END), ("x" * 256, self.START, self.END),
                     ("Rédaction", self.END, self.START), ("Rédaction", self.START, self.START),
                     ("Rédaction", self.START, self.END, "libre")):
            with self.assertRaises(owa.OwaError):
                s.create_event(*args)
        self.assertEqual(s.calls, [])

    def test_unconfirmed_creation_is_an_error(self):
        s = self.session(made={})
        with self.assertRaises(owa.OwaError):
            s.create_event("Rédaction", self.START, self.END)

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

    def test_counts_are_read_only_and_refuse_system_or_unreadable_folders(self):
        s = FakeSession([("/me/mailfolders/ID-F", {"DisplayName": "Vieux", "TotalItemCount": 3,
                                                   "ChildFolderCount": 1})])
        self.assertEqual(s.folder_counts("ID-F"), {"name": "Vieux", "items": 3, "children": 1})
        self.assertEqual([c[0] for c in s.calls], ["GET"])
        for bad in ("inbox", "msgfolderroot"):
            with self.assertRaises(owa.OwaError):
                s.folder_counts(bad)
        s = FakeSession([("/me/mailfolders/ID-F", {"DisplayName": "C"})])
        with self.assertRaises(owa.OwaError):
            s.folder_counts("ID-F")


class FolderExistsTests(unittest.TestCase):
    def test_finds_existing_folder_ignoring_case_and_accents_without_writing(self):
        s = FakeSession([("/me/mailfolders/ID-P/childfolders",
                          {"value": [{"Id": "ID-X", "DisplayName": "Équipe 🙂"}]})])
        self.assertEqual(s.folder_exists(" équipe  🙂 ", "ID-P"), {"id": "ID-X", "name": "Équipe 🙂"})
        self.assertIsNone(s.folder_exists("Autre", "ID-P"))
        self.assertEqual({c[0] for c in s.calls}, {"GET"})

    def test_invalid_name_is_refused_without_any_call(self):
        s = FakeSession([])
        for bad in ("", "  ", "x" * 256):
            with self.assertRaises(owa.OwaError):
                s.folder_exists(bad)
        self.assertEqual(s.calls, [])


if __name__ == "__main__":
    unittest.main()
