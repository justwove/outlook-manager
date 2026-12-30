"""Tests du CLI Linux sans navigateur : câblage des commandes, erreurs, codes de retour."""
import datetime as dt
import json
import os
import sys
import unittest
from unittest import mock

from click.testing import CliRunner

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import cli_linux, owa  # noqa: E402

MAIL = {"entry_id": "ID1", "type": "mail", "subject": "Devis", "sender": "Jean",
        "sender_email": "jean@example.test", "to": "Moi", "cc": "",
        "received": dt.datetime(2026, 12, 29, 9, 30), "unread": True, "attachments": ["devis.pdf"]}


class StubSession:
    """Remplace OwaSession : enregistre les appels, rend des valeurs fixes."""
    calls = []
    move_errors = {}
    rmdir_error = False

    def __init__(self, *args, **kwargs):
        pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        StubSession.calls.append(("close",))

    def close(self):
        StubSession.calls.append(("close",))

    def check_store(self, name):
        if name and name != "moi@example.test":
            raise owa.OwaError("Seule la boîte moi@example.test est accessible via OWA")

    def account(self):
        return "moi@example.test"

    def resolve_folder(self, path=None, default="inbox"):
        return f"id:{path or default}"

    def find_folder(self, path=None, default="inbox", with_name=False):
        if path == "Inconnu":
            raise owa.OwaError("Dossier introuvable : « Inconnu » (disponibles : A, B).")
        return {"id": "ID-DEST", "name": "Projets 2025 🚀"}

    def list_mails(self, folder_id, limit, unread):
        StubSession.calls.append(("list", folder_id, limit, unread))
        return [MAIL]

    def search_mails(self, *args):
        StubSession.calls.append(("search",) + args)
        return [MAIL]

    def read_mail(self, entry_id, html, attachments_dir):
        data = dict(MAIL, body="Bonjour")
        if attachments_dir:
            data["attachment_errors"] = ["lien.url : pas de contenu"]
        return data, (["/tmp/x/devis.pdf"] if attachments_dir else [])

    def create_folder(self, name, parent_id="msgfolderroot"):
        StubSession.calls.append(("mkdir", name, parent_id))
        if name == "Interdit":
            raise owa.OwaError("OWA a répondu 400")
        return {"id": "ID-N", "name": name, "created": name != "Déjà là"}

    def folder_exists(self, name, parent_id="msgfolderroot"):
        return {"id": "ID-E", "name": name} if name == "Déjà là" else None

    def folder_counts(self, folder_id):
        if StubSession.rmdir_error:
            return {"name": "Projets 2025 🚀", "items": 3, "children": 1}
        return {"name": "Projets 2025 🚀", "items": 0, "children": 0}

    def remove_empty_folder(self, folder_id):
        StubSession.calls.append(("rmdir", folder_id))
        if StubSession.rmdir_error:
            raise owa.OwaError("« Projets 2025 🚀 » n'est pas vide (3 élément(s), 0 sous-dossier(s)).")
        return {"id": folder_id, "name": "Projets 2025 🚀"}

    def move_mail(self, entry_id, destination):
        StubSession.calls.append(("move", entry_id, destination))
        if entry_id in StubSession.move_errors:
            raise owa.OwaError(StubSession.move_errors[entry_id])
        return {"entry_id": entry_id, "subject": f"Sujet {entry_id}"}

    def create_event(self, subject, start, end, show_as, body, html, dry_run):
        StubSession.calls.append(("create", subject, start, end, show_as, body, html, dry_run))
        if subject == "Interdit":
            raise owa.OwaError("OWA a répondu 400")
        exists = subject == "Déjà là"
        return {"entry_id": "" if dry_run and not exists else "EV-1", "subject": subject, "start": start,
                "end": end, "location": "", "organizer": "", "all_day": False, "recurring": False,
                "teams": False, "show_as": show_as, "created": not dry_run and not exists}

    def appointments_between(self, start, end):
        StubSession.calls.append(("calendar", start, end))
        return [{"entry_id": "E1", "subject": "Point", "start": dt.datetime(2026, 12, 30, 9),
                 "end": dt.datetime(2026, 12, 30, 9, 30), "location": "", "organizer": "Sasha",
                 "all_day": False, "recurring": False, "teams": True},
                {"entry_id": "E2", "subject": "Congé", "start": dt.datetime(2026, 12, 31),
                 "end": dt.datetime(2027, 1, 1), "location": "", "organizer": "",
                 "all_day": True, "recurring": False, "teams": False}]


class CliTests(unittest.TestCase):
    def setUp(self):
        StubSession.calls = []
        StubSession.move_errors = {}
        StubSession.rmdir_error = False
        patcher = mock.patch.object(cli_linux, "OwaSession", StubSession)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.runner = CliRunner()

    def run_cli(self, *args):
        return self.runner.invoke(cli_linux.cli, list(args))

    def test_every_command_has_help(self):
        for cmd in ([], ["stores"], ["folders"], ["mail", "list"], ["mail", "read"], ["mail", "search"],
                    ["mail", "forward"], ["mail", "move"], ["contacts", "list"], ["contacts", "search"],
                    ["contacts", "resolve"], ["invitations"], ["calendar", "list"], ["calendar", "create"],
                    ["calendar", "forward"], ["mkdir"], ["rmdir"], ["browser", "login"], ["browser", "start"],
                    ["browser", "stop"], ["browser", "status"]):
            self.assertEqual(self.run_cli(*cmd, "--help").exit_code, 0, cmd)

    def test_mail_list_json_and_text(self):
        result = self.run_cli("mail", "list", "sent", "--limit", "5", "--unread", "--json")
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertEqual(json.loads(result.output)[0]["received"], "2026-12-29 09:30")
        self.assertIn(("list", "id:sent", 5, True), StubSession.calls)
        self.assertIn("id ID1", self.run_cli("mail", "list").output)

    def test_limit_must_be_positive(self):
        self.assertEqual(self.run_cli("mail", "list", "--limit", "0").exit_code, 2)
        self.assertEqual(self.run_cli("mail", "search", "x", "--limit", "-3").exit_code, 2)

    def test_search_passes_filters_to_backend(self):
        result = self.run_cli("mail", "search", "audit", "-s", "--since", "2026-12-01",
                              "--until", "2026-12-31", "--attachment-name", ".pdf", "--limit", "7")
        self.assertEqual(result.exit_code, 0, result.output)
        call = next(c for c in StubSession.calls if c[0] == "search")
        self.assertEqual(call[1:], ("id:inbox", "audit", True, None, dt.datetime(2026, 12, 1),
                                    dt.datetime(2026, 12, 31, 23, 59, 59), True, ".pdf", 7))
        self.assertEqual(self.run_cli("mail", "search").exit_code, 2)  # ni texte ni filtre

    def test_store_other_than_own_is_refused_cleanly(self):
        result = self.run_cli("mail", "list", "--store", "ext@autre.test")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("Seule la boîte", result.output)
        self.assertNotIn("Traceback", result.output)
        self.assertIn(("close",), StubSession.calls)  # la session est refermée

    def test_read_reports_attachment_errors_without_failing(self):
        result = self.run_cli("mail", "read", "ID1", "--save-attachments", "/tmp/x", "--json")
        self.assertEqual(result.exit_code, 0)
        # selon la version de click, stderr est mêlé ou non à la sortie capturée
        data = json.loads(result.output[result.output.index("{"):])
        self.assertEqual(data["saved_attachments"], ["/tmp/x/devis.pdf"])
        self.assertEqual(len(data["attachment_errors"]), 1)
        self.assertIn("non enregistrée", result.output)
        self.assertNotIn("attachment_errors", json.loads(self.run_cli("mail", "read", "ID1", "--json").output))

    def test_mkdir_at_root_and_in_parent(self):
        result = self.run_cli("mkdir", "A/B", "Déjà là")
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("Créé dans la racine : « A/B »", result.output)
        self.assertIn("Existe déjà dans la racine : « Déjà là »", result.output)
        self.run_cli("mkdir", "C", "--in", "projets 2025")
        self.assertEqual([c for c in StubSession.calls if c[0] == "mkdir"],
                         [("mkdir", "A/B", "msgfolderroot"), ("mkdir", "Déjà là", "msgfolderroot"),
                          ("mkdir", "C", "ID-DEST")])

    def test_mkdir_dry_run_and_failure(self):
        result = self.run_cli("mkdir", "X", "Déjà là", "--dry-run")
        self.assertIn("Serait créé dans la racine : « X »", result.output)
        self.assertIn("Existe déjà dans la racine : « Déjà là »", result.output)
        self.assertFalse([c for c in StubSession.calls if c[0] == "mkdir"])
        result = self.run_cli("mkdir", "Interdit", "Ok")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("Créé dans la racine : « Ok »", result.output)
        self.assertEqual(self.run_cli("mkdir", "X", "--in", "Inconnu").exit_code, 1)

    def test_rmdir_removes_checks_and_reports(self):
        result = self.run_cli("rmdir", "projets 2025", "--dry-run")
        self.assertIn("Serait retiré s'il est vide : « Projets 2025 🚀 »", result.output)
        self.assertFalse([c for c in StubSession.calls if c[0] == "rmdir"])
        result = self.run_cli("rmdir", "projets 2025")
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("Retiré (éléments supprimés) : « Projets 2025 🚀 »", result.output)
        self.assertEqual([c for c in StubSession.calls if c[0] == "rmdir"], [("rmdir", "ID-DEST")])
        StubSession.rmdir_error = True
        self.assertEqual(self.run_cli("rmdir", "projets 2025", "Inconnu").exit_code, 1)

    def test_rmdir_dry_run_refuses_non_empty_folder(self):
        StubSession.rmdir_error = True
        result = self.run_cli("rmdir", "projets 2025", "--dry-run")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("Non vide : 3 élément(s), 1 sous-dossier(s)", result.output)
        self.assertNotIn("Serait retiré", result.output)
        self.assertFalse([c for c in StubSession.calls if c[0] == "rmdir"])

    def test_contacts_search_other_folder_is_refused_before_opening_a_session(self):
        with mock.patch.object(cli_linux, "OwaSession", side_effect=AssertionError("session ouverte")):
            result = self.run_cli("contacts", "search", "jean", "--folder", "Autre")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("Seul le dossier Contacts", result.output)
        self.assertEqual(StubSession.calls, [])

    def test_move_reports_real_folder_name(self):
        result = self.run_cli("mail", "move", "A", "B", "--to", "projets 2025")
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("Déplacé « Sujet A » → Projets 2025 🚀", result.output)
        self.assertEqual([c for c in StubSession.calls if c[0] == "move"],
                         [("move", "A", "ID-DEST"), ("move", "B", "ID-DEST")])

    def test_move_dry_run_moves_nothing(self):
        result = self.run_cli("mail", "move", "A", "--to", "x", "--dry-run")
        self.assertEqual(result.exit_code, 0)
        self.assertIn("Projets 2025 🚀", result.output)
        self.assertFalse([c for c in StubSession.calls if c[0] == "move"])

    def test_move_continues_after_one_failure_and_exits_1(self):
        StubSession.move_errors = {"B": "Élément introuvable"}
        result = self.run_cli("mail", "move", "A", "B", "C", "--to", "x", "--json")
        self.assertEqual(result.exit_code, 1)
        rows = json.loads(result.output)
        self.assertEqual([r["moved"] for r in rows], [True, False, True])
        self.assertEqual(rows[1]["error"], "Élément introuvable")

    def test_move_unknown_folder_moves_nothing(self):
        result = self.run_cli("mail", "move", "A", "--to", "Inconnu")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("disponibles", result.output)
        self.assertFalse([c for c in StubSession.calls if c[0] == "move"])

    def test_calendar_list_shows_hours(self):
        with mock.patch.object(cli_linux.cache, "get", return_value=None), \
                mock.patch.object(cli_linux.cache, "put"):
            result = self.run_cli("calendar", "list", "--from", "2026-12-29", "--to", "2026-12-31")
            self.assertEqual(result.exit_code, 0, result.output)
            self.assertIn("30/12/2026 09:00 → 09:30", result.output)
            self.assertIn("31/12/2026 (journée)", result.output)
            teams = json.loads(self.run_cli("calendar", "list", "--teams", "--json").output)
            self.assertEqual([a["entry_id"] for a in teams], ["E1"])
        self.assertEqual(self.run_cli("calendar", "list", "--from", "2026-12-31", "--to", "2026-12-01").exit_code, 2)

    def test_calendar_create_passes_everything_and_clears_cache(self):
        with mock.patch.object(cli_linux.cache, "clear") as clear:
            result = self.run_cli("calendar", "create", "Rédaction", "--start", "2026-08-19 14:00",
                                  "--duration", "1h30", "--show-as", "free", "--body", "☐ Plan")
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("Créé : « Rédaction », 19/08/2026 14:00 → 15:30, affiché « disponible ».", result.output)
        self.assertIn("id EV-1", result.output)
        self.assertEqual(StubSession.calls[0], (
            "create", "Rédaction", dt.datetime(2026, 8, 19, 14), dt.datetime(2026, 8, 19, 15, 30),
            "free", "☐ Plan", False, False))
        clear.assert_called_once()

    def test_calendar_create_defaults_end_and_body_from_stdin(self):
        with mock.patch.object(cli_linux.cache, "clear"):
            result = self.runner.invoke(cli_linux.cli, [
                "calendar", "create", "Rédaction", "--start", "19/08/2026 23:30", "--end", "2026-08-20 00:30",
                "--body-file", "-", "--html", "--json"], input="<p>Plan</p>")
            self.assertEqual(result.exit_code, 0, result.output)
            data = json.loads(result.output)
            self.assertEqual((data["start"], data["end"], data["show_as"], data["created"]),
                             ("2026-08-19 23:30", "2026-08-20 00:30", "busy", True))
            self.assertEqual(StubSession.calls[0][5:7], ("<p>Plan</p>", True))
            StubSession.calls = []
            self.run_cli("calendar", "create", "Point", "--start", "2026-08-19 09:00")
            self.assertEqual(StubSession.calls[0][3], dt.datetime(2026, 8, 19, 9, 30))  # 30 minutes par défaut

    def test_calendar_create_existing_and_dry_run_leave_cache_alone(self):
        with mock.patch.object(cli_linux.cache, "clear") as clear:
            result = self.run_cli("calendar", "create", "Déjà là", "--start", "2026-08-19 14:00")
            self.assertIn("Existe déjà : « Déjà là »", result.output)
            result = self.run_cli("calendar", "create", "Rédaction", "--start", "2026-08-19 14:00", "--dry-run")
            self.assertIn("À créer : « Rédaction »", result.output)
            self.assertNotIn("id ", result.output)
            self.assertTrue(StubSession.calls[-2][7])  # dry_run transmis (dernier appel : close)
        clear.assert_not_called()

    def test_calendar_create_refuses_bad_usage_before_any_call(self):
        for args in (["--start", "2026-08-19"],                                    # pas d'heure
                     ["--start", "2026-08-19 14:00", "--duration", "1h", "--end", "2026-08-19 15:00"],
                     ["--start", "2026-08-19 14:00", "--end", "2026-08-19 13:00"],  # fin avant début
                     ["--start", "2026-08-19 14:00", "--duration", "bientôt"],
                     ["--start", "2026-08-19 14:00", "--duration", "0"],
                     ["--start", "2026-08-19 14:00", "--show-as", "libre"],
                     ["--start", "2026-08-19 14:00", "--body", "a", "--body-file", "-"],
                     []):
            result = self.run_cli("calendar", "create", "Rédaction", *args)
            self.assertEqual(result.exit_code, 2, (args, result.output))
        self.assertEqual(StubSession.calls, [])
        result = self.run_cli("calendar", "create", "Interdit", "--start", "2026-08-19 14:00")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("OWA a répondu 400", result.output)

    def test_browser_errors_become_clean_messages(self):
        class Boom(Exception):
            pass
        with mock.patch.object(cli_linux.owa, "playwright_error", return_value=Boom), \
                mock.patch.object(StubSession, "list_mails", side_effect=Boom("Target closed\nstack…")):
            result = self.run_cli("mail", "list")
        self.assertEqual(result.exit_code, 1)
        self.assertIn("Navigateur : Target closed", result.output)
        self.assertNotIn("stack", result.output)


if __name__ == "__main__":
    unittest.main()
