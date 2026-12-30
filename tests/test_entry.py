"""Tests du point d'entrée : choix du backend selon le système."""
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import cli_linux, entry  # noqa: E402


class EntryTests(unittest.TestCase):
    def test_linux_runs_the_owa_cli(self):
        with mock.patch.object(entry.sys, "platform", "linux"), \
                mock.patch.object(cli_linux, "main") as run:
            entry.main()
        run.assert_called_once_with()

    def test_macos_and_other_systems_are_refused_with_a_message(self):
        for platform in ("darwin", "freebsd14"):
            with mock.patch.object(entry.sys, "platform", platform), \
                    mock.patch.object(cli_linux, "main") as run, \
                    self.assertRaises(SystemExit) as raised:
                entry.main()
            run.assert_not_called()
            self.assertIn("macOS n'est pas géré", str(raised.exception.code))
            self.assertIn(platform, str(raised.exception.code))


if __name__ == "__main__":
    unittest.main()
