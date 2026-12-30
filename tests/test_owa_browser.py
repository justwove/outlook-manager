"""Tests du Chrome dédié (reconnaissance du processus, arrêt d'urgence, verrou), sans lancer Chrome."""
import os
import sys
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
from outlook_manager import owa_browser  # noqa: E402


class BrowserProcessTests(unittest.TestCase):
    def test_own_chrome_recognised_even_with_rewritten_cmdline(self):
        profile = "/home/u/.local/share/outlook-manager/chrome-profile"
        with mock.patch.object(owa_browser, "profile_dir", return_value=profile):
            # Chrome réécrit sa ligne de commande en une chaîne séparée par des espaces
            flat = f"/opt/chrome --headless=new --user-data-dir={profile} --remote-debugging-port=9223 about:blank "
            with mock.patch.object(owa_browser, "_cmdline", return_value=flat):
                self.assertTrue(owa_browser._is_own(1))
            child = f"/opt/chrome --type=renderer --user-data-dir={profile} "
            with mock.patch.object(owa_browser, "_cmdline", return_value=child):
                self.assertFalse(owa_browser._is_own(1))       # processus enfant
            other = f"/opt/chrome --user-data-dir={profile}-autre "
            with mock.patch.object(owa_browser, "_cmdline", return_value=other):
                self.assertFalse(owa_browser._is_own(1))       # autre profil au nom voisin
            with mock.patch.object(owa_browser, "_cmdline", return_value=""):
                self.assertFalse(owa_browser._is_own(1))

    def test_cdp_command_fails_quietly_without_browser(self):
        with mock.patch.dict(os.environ, {"OLM_CDP_PORT": "1"}):
            self.assertFalse(owa_browser.cdp_command("Browser.close"))

    def test_emergency_exit_stops_chrome_only_when_in_charge(self):
        for in_charge in (True, False):
            with mock.patch.object(owa_browser, "browser_stop") as stop, \
                    mock.patch.object(owa_browser.os, "_exit") as leave:
                owa_browser.stop_on_exit(in_charge)
                try:
                    owa_browser.emergency_exit(15)
                finally:
                    owa_browser.stop_on_exit(False)
                self.assertEqual(stop.called, in_charge)
                leave.assert_called_once_with(143)


class LockTests(unittest.TestCase):
    def test_lock_is_exclusive_between_processes_and_reentrant(self):
        import subprocess
        import tempfile
        with tempfile.TemporaryDirectory() as tmp, mock.patch.dict(os.environ, {"XDG_DATA_HOME": tmp}):
            with owa_browser.exclusive():
                with owa_browser.exclusive():        # réentrant dans le même processus
                    pass
                code = ("import sys; sys.path.insert(0, %r); from outlook_manager import owa_browser\n"
                        "try:\n    owa_browser.acquire_lock(0.3)\n    print('pris')\n"
                        "except owa_browser.OwaError:\n    print('refusé')") % os.path.join(os.path.dirname(__file__), "..", "src")
                out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                                     env=dict(os.environ)).stdout.strip()
                self.assertEqual(out, "refusé")
            out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True,
                                 env=dict(os.environ)).stdout.strip()
            self.assertEqual(out, "pris")


if __name__ == "__main__":
    unittest.main()
