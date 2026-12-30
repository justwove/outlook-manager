"""Tests des aides partagées (dates, durées, JSON, normalisation), sans Outlook ni navigateur."""
import datetime as dt
import io
import json
import os
import pathlib
import sys
import unittest
from contextlib import redirect_stdout

import click

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager.common import TEAMS_RE, emit_json, norm, parse_date, parse_duration  # noqa: E402


class ParseDateTests(unittest.TestCase):
    def test_the_four_formats(self):
        expected = {
            "2026-12-29 14:05": dt.datetime(2026, 12, 29, 14, 5),
            "2026-12-29": dt.datetime(2026, 12, 29),
            "29/12/2026 14:05": dt.datetime(2026, 12, 29, 14, 5),
            "29/12/2026": dt.datetime(2026, 12, 29),
        }
        for text, value in expected.items():
            self.assertEqual(parse_date(text), value, text)

    def test_end_of_day_only_completes_dates_without_time(self):
        self.assertEqual(parse_date("2026-12-29", end_of_day=True), dt.datetime(2026, 12, 29, 23, 59, 59))
        self.assertEqual(parse_date("29/12/2026", end_of_day=True), dt.datetime(2026, 12, 29, 23, 59, 59))
        self.assertEqual(parse_date("2026-12-29 08:00", end_of_day=True), dt.datetime(2026, 12, 29, 8, 0))

    def test_invalid_date_is_a_bad_parameter(self):
        for bad in ("demain", "2026-13-01", "29-12-2026", ""):
            with self.assertRaises(click.BadParameter):
                parse_date(bad)


class ParseDurationTests(unittest.TestCase):
    def test_parse_duration(self):
        for text, minutes in (("90", 90), ("45m", 45), ("45 min", 45), ("2h", 120), ("1h30", 90),
                              ("1H 05", 65)):
            self.assertEqual(parse_duration(text), dt.timedelta(minutes=minutes), text)
        for bad in ("", "0", "h", "1,5h", "-30", "demain"):
            with self.assertRaises(click.BadParameter):
                parse_duration(bad)


class EmitJsonTests(unittest.TestCase):
    def emitted(self, data):
        buffer = io.StringIO()
        with redirect_stdout(buffer):
            emit_json(data)
        return json.loads(buffer.getvalue())

    def test_datetimes_are_written_to_the_minute(self):
        data = {"start": dt.datetime(2026, 12, 29, 9, 5, 42), "n": 1}
        self.assertEqual(self.emitted(data), {"start": "2026-12-29 09:05", "n": 1})
        self.assertEqual(self.emitted({"day": dt.date(2026, 12, 29)}), {"day": "2026-12-29"})

    def test_accents_are_kept_and_unknown_types_become_text(self):
        self.assertEqual(self.emitted([{"name": "Équipe 🙂", "path": pathlib.PurePosixPath("a/b")}]),
                         [{"name": "Équipe 🙂", "path": "a/b"}])


class NormTests(unittest.TestCase):
    def test_norm_lowercases_strips_accents_and_collapses_spaces(self):
        self.assertEqual(norm("  Équipe   Été\tÀ-côté "), "equipe ete a-cote")
        self.assertEqual(norm(None), "")

    def test_teams_pattern(self):
        for text in ("https://teams.microsoft.com/l/meetup-join/19%3a", "teams.live.com/meet/123",
                     "Réunion Microsoft Teams", "Microsoft Teams meeting"):
            self.assertTrue(TEAMS_RE.search(text), text)
        self.assertIsNone(TEAMS_RE.search("Point d'équipe au café"))


if __name__ == "__main__":
    unittest.main()
