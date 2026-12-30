"""Tests du cache local : toujours dans un dossier temporaire, jamais le vrai cache."""
import datetime as dt
import os
import stat
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import cache  # noqa: E402


class CacheTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = tmp.name
        patcher = mock.patch.dict(os.environ, {"XDG_CACHE_HOME": self.tmp, "LOCALAPPDATA": ""})
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_round_trip_restores_datetime_fields(self):
        rows = [{"subject": "Point", "start": dt.datetime(2026, 12, 30, 9, 15), "end": None}]
        cache.put(("calendar", "a"), rows, date_fields=("start", "end"))
        got = cache.get(("calendar", "a"), 60, date_fields=("start", "end"))
        self.assertEqual(got, rows)
        self.assertIsNone(cache.get(("calendar", "autre"), 60))  # autre requête : autre entrée

    def test_unparsable_date_becomes_none(self):
        cache.put(("k",), [{"start": "pas une date"}])
        self.assertEqual(cache.get(("k",), 60, date_fields=("start",)), [{"start": None}])

    def test_entry_expires_after_ttl(self):
        cache.put(("k",), [{"n": 1}])
        with mock.patch.object(cache.time, "time", return_value=cache.time.time() + 120):
            self.assertIsNone(cache.get(("k",), 60))
            self.assertEqual(cache.get(("k",), 600), [{"n": 1}])

    def test_ttl_zero_never_reads(self):
        cache.put(("k",), [{"n": 1}])
        self.assertIsNone(cache.get(("k",), 0))

    def test_corrupted_or_malformed_file_is_a_miss(self):
        cache.put(("k",), [{"n": 1}])
        path = cache._path(("k",))
        for content in ("{pas du json", '{"created": 9999999999, "rows": "texte"}', ""):
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(content)
            self.assertIsNone(cache.get(("k",), 60), content)

    def test_default_ttl_from_environment(self):
        for value, expected in (("0", 0), ("45", 45), ("-5", 0), ("beaucoup", cache.DEFAULT_TTL)):
            with mock.patch.dict(os.environ, {"OLM_CACHE_TTL": value}):
                self.assertEqual(cache.default_ttl(), expected, value)
        with mock.patch.dict(os.environ):
            os.environ.pop("OLM_CACHE_TTL", None)
            self.assertEqual(cache.default_ttl(), cache.DEFAULT_TTL)

    @unittest.skipIf(os.name == "nt", "modes POSIX")
    def test_cache_directory_is_private(self):
        cache.put(("k",), [{"n": 1}])
        mode = stat.S_IMODE(os.stat(cache._cache_dir()).st_mode)
        self.assertEqual(mode, 0o700)

    def test_cache_clear_removes_cached_listings(self):
        cache.put(("calendar", "x"), [{"subject": "Point"}])
        self.assertEqual(cache.get(("calendar", "x"), 60), [{"subject": "Point"}])
        cache.clear()
        self.assertIsNone(cache.get(("calendar", "x"), 60))
        cache.clear()  # sans entrée : sans effet, sans erreur


if __name__ == "__main__":
    unittest.main()
