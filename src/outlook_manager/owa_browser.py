"""Chrome dédié d'OWA : chemins, verrou, processus et commande CDP.

Couche « navigateur » du backend Linux : repère, lance et arrête le Chrome au
profil dédié, et garantit qu'une seule commande olm le pilote à la fois (verrou
fichier). Ne dépend ni de Playwright ni de l'API REST d'OWA (voir owa.py).
"""

from __future__ import annotations

import base64
import contextlib
import json
import os
import re
import shlex
import shutil
import signal
import socket
import subprocess
import time
import urllib.request
from pathlib import Path
from urllib.parse import urlparse


class OwaError(RuntimeError):
    """Erreur fonctionnelle du backend OWA."""


def _env_float(name: str, default: float) -> float:
    try:
        return float(os.environ.get(name, default))
    except ValueError:
        return default


# --- Chemins ---


def data_dir() -> Path:
    base = os.environ.get("XDG_DATA_HOME") or str(Path.home() / ".local" / "share")
    path = Path(base) / "outlook-manager"
    path.mkdir(mode=0o700, parents=True, exist_ok=True)
    return path


def profile_dir() -> Path:
    path = data_dir() / "chrome-profile"
    path.mkdir(mode=0o700, exist_ok=True)
    return path


def _pid_file() -> Path:
    return data_dir() / "browser.pid"


def cdp_port() -> int:
    try:
        return int(os.environ.get("OLM_CDP_PORT", "9223"))
    except ValueError:
        return 9223


# --- Verrou : une seule commande olm pilote le navigateur à la fois ---

_lock_handle = None
_lock_depth = 0


def acquire_lock(timeout: float | None = None) -> None:
    """Verrou exclusif entre processus (réentrant dans un même processus)."""
    global _lock_handle, _lock_depth
    if _lock_depth:
        _lock_depth += 1
        return
    import fcntl
    if timeout is None:
        timeout = _env_float("OLM_LOCK_TIMEOUT", 300)
    handle = open(data_dir() / "olm.lock", "w")
    deadline = time.time() + timeout
    while True:
        try:
            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
            break
        except OSError:
            if time.time() >= deadline:
                handle.close()
                raise OwaError("Une autre commande olm occupe le navigateur depuis trop "
                               "longtemps (« olm browser login » en attente ?).") from None
            time.sleep(0.2)
    _lock_handle, _lock_depth = handle, 1


def release_lock() -> None:
    global _lock_handle, _lock_depth
    if _lock_depth > 1:
        _lock_depth -= 1
        return
    if _lock_handle is not None:
        try:
            _lock_handle.close()  # fermer le fichier libère le verrou
        except OSError:
            pass
    _lock_handle, _lock_depth = None, 0


@contextlib.contextmanager
def exclusive(timeout: float | None = None):
    acquire_lock(timeout)
    try:
        yield
    finally:
        release_lock()


# --- Navigateur dédié ---


def chrome_bin() -> str:
    for candidate in (os.environ.get("OLM_CHROME"), "google-chrome-stable",
                      "google-chrome", "chromium", "chromium-browser"):
        if candidate:
            found = shutil.which(candidate)
            if found:
                return found
    raise OwaError("Chrome/Chromium est introuvable (variable OLM_CHROME pour "
                   "indiquer le binaire).")


def _user_agent() -> str:
    """UA de Chrome normal : le mode headless annonce « HeadlessChrome »."""
    version = "130.0.0.0"
    try:
        out = subprocess.run([chrome_bin(), "--version"], capture_output=True,
                             text=True, timeout=10).stdout
        match = re.search(r"(\d+)\.\d+\.\d+\.\d+", out)
        if match:
            version = f"{match.group(1)}.0.0.0"
    except (OSError, subprocess.SubprocessError, OwaError):
        pass
    return ("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
            f"(KHTML, like Gecko) Chrome/{version} Safari/537.36")


def _ensure_prefs() -> None:
    """« Reprendre là où on s'est arrêté » : Chrome conserve ainsi les cookies de
    session (dont msal.cache.encryption, qui déchiffre le cache de jetons d'OWA)
    d'un lancement à l'autre. À appeler Chrome arrêté."""
    default = profile_dir() / "Default"
    default.mkdir(mode=0o700, exist_ok=True)
    path = default / "Preferences"
    try:
        prefs = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    except (OSError, ValueError):
        prefs = {}
    if not isinstance(prefs, dict):
        prefs = {}
    for section in ("session", "profile"):
        if not isinstance(prefs.get(section), dict):
            prefs[section] = {}
    prefs["session"]["restore_on_startup"] = 1
    prefs["profile"]["exit_type"] = "Normal"
    prefs["profile"]["exited_cleanly"] = True
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(prefs), encoding="utf-8")
    os.chmod(tmp, 0o600)
    tmp.replace(path)


def cdp_alive(port: int | None = None) -> bool:
    try:
        with urllib.request.urlopen(
                f"http://127.0.0.1:{port or cdp_port()}/json/version", timeout=1.5):
            return True
    except Exception:
        return False


def _running(pid: int) -> bool:
    """Vrai si le processus tourne. Un zombie (enfant mort mais non « récolté »,
    ce qui arrive quand olm lance puis arrête Chrome dans le même processus)
    laisse /proc/<pid> en place : on le récolte et on ne le compte pas."""
    try:
        done, _ = os.waitpid(pid, os.WNOHANG)
        if done:
            return False
    except ChildProcessError:
        pass
    try:
        state = Path(f"/proc/{pid}/stat").read_text().rsplit(")", 1)[1].split()[0]
    except (OSError, IndexError):
        return False
    return state != "Z"


def _cmdline(pid: int) -> str:
    """Ligne de commande à plat. Chrome réécrit la sienne en une seule chaîne
    séparée par des espaces : on ne peut pas compter sur les séparateurs NUL."""
    try:
        raw = Path(f"/proc/{pid}/cmdline").read_bytes()
    except OSError:
        return ""
    return raw.replace(b"\0", b" ").decode(errors="replace") + " "


def _is_own(pid: int) -> bool:
    """Processus principal d'un Chrome lancé sur le profil dédié."""
    text = _cmdline(pid)
    return f"--user-data-dir={profile_dir()} " in text and " --type=" not in text


def own_browser() -> tuple[int, str] | None:
    """(pid, mode) du Chrome dédié en cours, sinon None. mode : « auto » (lancé
    pour une commande, à arrêter ensuite) ou « manual » (olm browser start)."""
    try:
        fields = _pid_file().read_text().split()
        pid, mode = int(fields[0]), (fields[1] if len(fields) > 1 else "manual")
        if _is_own(pid) and _running(pid):
            return pid, mode
    except (OSError, ValueError, IndexError):
        pass
    # fichier de PID perdu : on cherche le processus par son profil
    try:
        for entry in Path("/proc").iterdir():
            if entry.name.isdigit() and _is_own(int(entry.name)) and _running(int(entry.name)):
                return int(entry.name), "manual"
    except OSError:
        pass
    return None


def browser_start(headless: bool = True, url: str = "about:blank", timeout: float = 30,
                  mode: str = "manual") -> bool:
    """Lance le Chrome dédié. Renvoie False s'il tournait déjà."""
    port = cdp_port()
    if cdp_alive(port):
        if own_browser() is None:
            raise OwaError(f"Le port {port} est déjà utilisé par un autre programme "
                           "(variable OLM_CDP_PORT pour en changer).")
        return False
    if own_browser() is not None:
        browser_stop()  # Chrome dédié présent mais sans port de debug : on repart propre
    _ensure_prefs()
    store = os.environ.get("OLM_PASSWORD_STORE", "gnome-libsecret")
    args = [chrome_bin()]
    if headless:
        args += ["--headless=new", f"--user-agent={_user_agent()}"]
    args += shlex.split(os.environ.get("OLM_CHROME_ARGS", ""))
    args += [f"--user-data-dir={profile_dir()}", f"--password-store={store}",
             f"--remote-debugging-port={port}", "--remote-debugging-address=127.0.0.1",
             "--no-first-run", "--no-default-browser-check", url]
    process = subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                               stderr=subprocess.DEVNULL, start_new_session=True)
    _pid_file().write_text(f"{process.pid} {mode}")
    deadline = time.time() + timeout
    while time.time() < deadline:
        if cdp_alive(port):
            return True
        if process.poll() is not None:
            _pid_file().unlink(missing_ok=True)
            raise OwaError("Chrome s'est arrêté au démarrage (pas d'affichage "
                           "disponible, ou profil dédié déjà utilisé ?).")
        time.sleep(0.2)
    browser_stop()
    raise OwaError("Chrome n'a pas ouvert son port de debug à temps.")


def adopt_browser(pid: int) -> None:
    """Marque le Chrome dédié `pid`, déjà lancé (par une commande interrompue
    par exemple), comme lancé à la main : il n'est plus arrêté en fin de commande."""
    _pid_file().write_text(f"{pid} manual")


def cdp_command(method: str, timeout: float = 3) -> bool:
    """Envoie une commande CDP sans paramètre au navigateur, par un client
    WebSocket minimal. Pas de Playwright ici : cette fonction doit rester
    utilisable depuis un gestionnaire de signal."""
    try:
        with urllib.request.urlopen(
                f"http://127.0.0.1:{cdp_port()}/json/version", timeout=1.5) as response:
            target = urlparse(json.load(response)["webSocketDebuggerUrl"])
        with socket.create_connection((target.hostname, target.port), timeout=timeout) as sock:
            key = base64.b64encode(os.urandom(16)).decode()
            sock.sendall((f"GET {target.path} HTTP/1.1\r\nHost: {target.hostname}:{target.port}\r\n"
                          "Upgrade: websocket\r\nConnection: Upgrade\r\n"
                          f"Sec-WebSocket-Key: {key}\r\nSec-WebSocket-Version: 13\r\n\r\n").encode())
            if b" 101 " not in sock.recv(4096).split(b"\r\n", 1)[0]:
                return False
            payload = json.dumps({"id": 1, "method": method}).encode()
            if len(payload) > 125:  # la longueur tient sur 7 bits : pas de trame étendue ici
                return False
            mask = os.urandom(4)  # une trame cliente est toujours masquée
            frame = bytes([0x81, 0x80 | len(payload)]) + mask + bytes(
                byte ^ mask[i % 4] for i, byte in enumerate(payload))
            sock.sendall(frame)
            try:
                sock.recv(4096)  # réponse, ou fermeture si Chrome quitte
            except OSError:
                pass
        return True
    except (OSError, ValueError, KeyError):
        return False


def _graceful_close(pid: int, timeout: float = 8, send: bool = True) -> None:
    """Quitte Chrome par la commande CDP Browser.close : il enregistre sa session
    (cookies de session inclus), ce que SIGTERM/SIGKILL n'obtiennent pas à temps.
    send=False : la commande est déjà partie, on attend seulement la sortie."""
    if send and not cdp_command("Browser.close"):
        return
    deadline = time.time() + timeout
    while time.time() < deadline and _running(pid):
        time.sleep(0.1)


def browser_stop(close_sent: bool = False) -> bool:
    """Arrête le Chrome lancé sur le profil dédié (jamais un autre)."""
    found = own_browser()
    if found is None:
        _pid_file().unlink(missing_ok=True)
        return False
    pid = found[0]
    _graceful_close(pid, send=not close_sent)
    if _running(pid):
        try:
            os.kill(pid, signal.SIGTERM)
        except ProcessLookupError:
            pass
        for _ in range(50):
            if not _running(pid):
                break
            time.sleep(0.2)
        else:
            try:
                os.kill(pid, signal.SIGKILL)
            except ProcessLookupError:
                pass
    _pid_file().unlink(missing_ok=True)
    return True


# Vrai quand ce processus doit arrêter Chrome s'il est interrompu.
_stop_on_exit = False


def stop_on_exit(enabled: bool) -> None:
    global _stop_on_exit
    _stop_on_exit = enabled


def emergency_exit(signum, frame=None) -> None:
    """Gestionnaire de signal (SIGTERM, SIGINT, SIGHUP) : arrête le Chrome dont
    ce processus a la charge, puis quitte sans délai. On ne lève surtout pas
    d'exception ici : elle surgirait dans la boucle d'événements de Playwright,
    qui tournerait ensuite à vide sans jamais rendre la main."""
    try:
        if _stop_on_exit:
            browser_stop()
    finally:
        os._exit(128 + signum)
