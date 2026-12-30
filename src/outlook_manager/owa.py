"""Backend Linux : Outlook sur le web (OWA) piloté dans un Chrome dédié.

Pourquoi : COM n'existe que sous Windows, et l'API Microsoft Graph n'est pas
toujours utilisable dans une organisation. OWA, lui, reste ouvert à
l'utilisateur. On lance donc un Chrome avec un profil dédié (connecté une fois
à OWA), on s'y attache en CDP (Playwright) et on appelle l'API REST Outlook
v2.0 *depuis la page* : le jeton OAuth d'OWA est recopié dans la page à partir
de ses propres requêtes et n'en sort jamais.

Garanties :
- le jeton n'est jamais renvoyé à Python, ni affiché, ni écrit sur disque ;
- seules les requêtes de même origine que la page servent à le capter, et les
  appels REST sont relatifs à cette origine ;
- le port de debug n'écoute que sur 127.0.0.1 ; le navigateur lancé
  automatiquement est arrêté en fin de commande (sauf si on l'a démarré avec
  « olm browser start ») ;
- une seule commande olm pilote le navigateur à la fois (verrou fichier) ;
- une écriture (déplacement, transfert) n'est jamais rejouée si l'on ignore
  si le serveur l'a déjà traitée.

L'API REST Outlook v2.0 n'est plus documentée côté Microsoft mais OWA s'en sert
encore : elle peut changer sans préavis (variable OLM_API_VERSION pour passer
sur « beta »).
"""

from __future__ import annotations

import base64
import contextlib
import datetime as dt
import html as html_lib
import json
import os
import re
import shlex
import shutil
import signal
import socket
import subprocess
import time
import unicodedata
import urllib.request
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import quote, urlparse

OWA_URL = "https://outlook.cloud.microsoft/mail/"
OWA_HOSTS = ("outlook.cloud.microsoft", "outlook.office.com", "outlook.office365.com")
LOGIN_HOSTS = ("login.microsoftonline.com", "login.live.com", "login.microsoft.com")
API_PREFIX = "/api/" + os.environ.get("OLM_API_VERSION", "v2.0")
# Identifiants immuables : ils ne changent pas quand un élément est déplacé.
BASE_PREFER = 'outlook.timezone="UTC", IdType="ImmutableId"'
MAX_PAGES = 400  # garde-fou contre une pagination sans fin
EMAIL_RE = re.compile(r"^[^@\s<>,;]+@[^@\s<>,;]+\.[^@\s<>,;]+$")


class OwaError(RuntimeError):
    """Erreur fonctionnelle du backend OWA."""


def _playwright_error():
    """Classe d'erreur de Playwright (tuple vide s'il n'est pas installé)."""
    try:
        from playwright.sync_api import Error
        return Error
    except ImportError:
        return ()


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


# --- Scripts exécutés dans la page ---

# Capte le jeton d'OWA sans le sortir de la page. OWA envoie sur sa propre
# origine des jetons de plusieurs services : on ne retient comme jeton principal
# que celui dont l'audience est Outlook (« auth »), les autres servant de repli
# (« other ») si le format des jetons venait à changer.
HOOK_JS = r"""
(() => {
  if (window.__olmHooked) return;
  window.__olmHooked = true;
  const o = window.__olm = { auth: null, other: null, anchor: null };
  const same = (u) => { try { return new URL(u, location.href).origin === location.origin; } catch (_) { return false; } };
  const audience = (a) => {
    try {
      const p = a.split(' ')[1].split('.')[1].replace(/-/g, '+').replace(/_/g, '/');
      return String(JSON.parse(atob(p)).aud || '');
    } catch (_) { return null; }
  };
  const take = (u, h) => {
    try {
      if (!same(u)) return;
      const a = h.get('authorization');
      if (!a || !/^bearer /i.test(a)) return;
      const m = h.get('x-anchormailbox');
      const aud = audience(a);
      if (aud !== null && /^https:\/\/outlook\.office(365)?\.com\/?$/i.test(aud)) {
        o.auth = a;
        if (m) o.anchor = m;
      } else {
        o.other = a;
        if (m && !o.anchor) o.anchor = m;
      }
    } catch (_) {}
  };
  const f = window.fetch;
  window.fetch = function (input, init) {
    try {
      const url = typeof input === 'string' ? input : (input && input.url) || '';
      take(url, new Headers((init && init.headers) || (input && input.headers) || {}));
    } catch (_) {}
    return f.apply(this, arguments);
  };
  const open = XMLHttpRequest.prototype.open, set = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.open = function (m, u) { this.__olmU = u; this.__olmH = new Headers(); return open.apply(this, arguments); };
  XMLHttpRequest.prototype.setRequestHeader = function (k, v) {
    try { this.__olmH.set(k, v); take(this.__olmU, this.__olmH); } catch (_) {}
    return set.apply(this, arguments);
  };
})();
"""

# 0 : aucun jeton ; 1 : seulement un jeton de repli ; 2 : jeton Outlook.
STATE_JS = "() => { const o = window.__olm; return !o ? 0 : (o.auth ? 2 : (o.other ? 1 : 0)); }"

# Appel REST. status 0 = pas de réponse ; « text » dit pourquoi :
# no-token (rien n'est parti), timeout, network.
FETCH_JS = r"""
async ({ method, url, body, prefer, binary, timeout }) => {
  const o = window.__olm || {};
  const token = o.auth || o.other;
  if (!token) return { status: 0, text: 'no-token' };
  const h = { 'Authorization': token, 'Accept': 'application/json', 'Prefer': prefer };
  if (o.anchor) h['X-AnchorMailbox'] = o.anchor;
  const hasBody = body !== null && body !== undefined;
  if (hasBody) h['Content-Type'] = 'application/json';
  const ctl = new AbortController();
  const timer = setTimeout(() => ctl.abort(), timeout);
  try {
    const r = await fetch(url, { method, headers: h, signal: ctl.signal, body: hasBody ? JSON.stringify(body) : undefined });
    if (binary && r.ok) {
      const b = new Uint8Array(await r.arrayBuffer());
      let s = '';
      for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
      return { status: r.status, b64: btoa(s) };
    }
    return { status: r.status, text: await r.text() };
  } catch (e) {
    return { status: 0, text: (e && e.name === 'AbortError') ? 'timeout' : 'network' };
  } finally {
    clearTimeout(timer);
  }
}
"""


# --- Utilitaires ---


def norm(text: str) -> str:
    """Minuscules, sans accents, espaces réduits (comparaison de noms)."""
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    return " ".join(text.lower().split())


def loose(text: str) -> str:
    """Comme norm, en ne gardant que lettres et chiffres : « Infos 🙂 » -> « infos »."""
    return " ".join(re.sub(r"[^\w]+|_", " ", norm(text)).split())


def parse_utc(value) -> dt.datetime | None:
    """Date REST (UTC) -> datetime naïf en heure locale."""
    if not value:
        return None
    if isinstance(value, dict):
        value = value.get("DateTime")
    try:
        naive = dt.datetime.fromisoformat(str(value).rstrip("Z")[:19])
    except ValueError:
        return None
    return naive.replace(tzinfo=dt.timezone.utc).astimezone().replace(tzinfo=None)


def parse_wall(value) -> dt.datetime | None:
    """Date REST sans conversion (événements « journée entière »)."""
    if isinstance(value, dict):
        value = value.get("DateTime")
    try:
        return dt.datetime.fromisoformat(str(value)[:19]) if value else None
    except ValueError:
        return None


def to_utc_param(value: dt.datetime) -> str:
    return value.astimezone(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def kql_quote(text: str) -> str:
    """Texte libre -> expression KQL entre guillemets (guillemets et barres
    obliques inverses retirés : ils casseraient la requête)."""
    return '"' + " ".join(re.sub(r'["\\]+', " ", text).split()) + '"'


def search_param(text: str) -> str:
    """Valeur du paramètre $search : la requête entre guillemets, échappée."""
    return '"' + text.replace("\\", " ").replace('"', '\\"') + '"'


def _short_path(path: str) -> str:
    """Chemin d'API pour un message d'erreur : sans paramètres, identifiants abrégés."""
    parts = path.split("?")[0].split("/")
    return "/".join(p if len(p) <= 40 else p[:12] + "…" for p in parts)


def safe_filename(name: str) -> str:
    """Nom de pièce jointe -> nom de fichier local sans chemin ni caractère piège."""
    name = (name or "").replace("\x00", "").replace("\\", "/").split("/")[-1].strip()
    name = "".join(c for c in name if c.isprintable())
    if name in ("", ".", ".."):
        return "piece-jointe"
    stem, ext = os.path.splitext(name)
    return stem[:150] + ext[:20]


def write_unique(directory: str, name: str, content: bytes) -> str:
    """Écrit sans jamais écraser un fichier existant ; renvoie le chemin absolu."""
    stem, ext = os.path.splitext(name)
    for number in range(1, 1000):
        candidate = name if number == 1 else f"{stem} ({number}){ext}"
        target = os.path.join(directory, candidate)
        try:
            with open(target, "xb") as handle:
                handle.write(content)
            return os.path.abspath(target)
        except FileExistsError:
            continue
    raise OSError(f"trop de fichiers nommés « {name} »")


TEAMS_RE = re.compile(
    r"teams\.microsoft\.com/l/meetup-join|teams\.live\.com/meet"
    r"|r[ée]union\s+microsoft\s+teams|microsoft\s+teams\s+meeting", re.IGNORECASE)

MEETING_KINDS = {
    "MeetingRequest": "demande",
    "MeetingCancelled": "annulation",
    "MeetingDeclined": "réponse (refus)",
    "MeetingAccepted": "réponse (acceptation)",
    "MeetingTenativelyAccepted": "réponse (provisoire)",  # faute d'orthographe de l'API
    "MeetingTentativelyAccepted": "réponse (provisoire)",
}

# Alias (comparés sans accents ni casse) -> nom « bien connu » de l'API.
FOLDER_ALIASES = {
    "inbox": "inbox", "reception": "inbox", "boite de reception": "inbox",
    "sent": "sentitems", "envoyes": "sentitems", "elements envoyes": "sentitems",
    "sent items": "sentitems", "drafts": "drafts", "brouillons": "drafts",
    "deleted": "deleteditems", "corbeille": "deleteditems",
    "elements supprimes": "deleteditems", "deleted items": "deleteditems",
    "outbox": "outbox", "boite d'envoi": "outbox",
    "junk": "junkemail", "spam": "junkemail", "indesirables": "junkemail",
    "junk email": "junkemail", "courrier indesirable": "junkemail",
    "archive": "archive", "archives": "archive",
}

MAIL_SELECT = "Id,Subject,From,ToRecipients,CcRecipients,ReceivedDateTime,IsRead,HasAttachments"
ATT_EXPAND = "Attachments($select=Name,IsInline,Size)"
FOLDER_SELECT = "DisplayName,ChildFolderCount,TotalItemCount,UnreadItemCount"
CONTACT_SELECT = "DisplayName,EmailAddresses,CompanyName,JobTitle,MobilePhone1,BusinessPhones"


class _TextExtractor(HTMLParser):
    BLOCKS = {"p", "div", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6",
              "table", "ul", "ol", "blockquote"}
    BREAKS = {"br", "hr"}
    HIDDEN = {"style", "script", "head", "title"}
    MAX_LINK = 250  # au-delà : lien de suivi illisible, on ne garde que son texte

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._skip = 0
        self._href = None
        self._link_start = 0

    def handle_starttag(self, tag, attrs):
        if tag == "body":
            self._skip = 0  # un <head> jamais refermé ne doit pas masquer le corps
        elif tag in self.HIDDEN:
            self._skip += 1
        elif tag in self.BLOCKS or tag in self.BREAKS:
            self.parts.append("\n")
        elif tag in ("td", "th"):
            self.parts.append("\t")
        elif tag == "a":
            href = (dict(attrs).get("href") or "").strip()
            keep = href.startswith(("http://", "https://")) and len(href) <= self.MAX_LINK
            self._href = href if keep else None
            self._link_start = len(self.parts)

    def handle_endtag(self, tag):
        if tag in self.HIDDEN:
            self._skip = max(0, self._skip - 1)
        elif tag in self.BLOCKS:
            self.parts.append("\n")
        elif tag == "a" and self._href:
            label = "".join(self.parts[self._link_start:])
            if not self._skip and self._href.rstrip("/") not in label:
                self.parts.append(f" <{self._href}>")
            self._href = None

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def html_to_text(content: str) -> str:
    """Corps HTML -> texte brut lisible, liens conservés entre chevrons."""
    if not content or "<" not in content:
        return content or ""
    parser = _TextExtractor()
    try:
        parser.feed(content)
        parser.close()
        text = "".join(parser.parts)
    except Exception:  # HTML trop abîmé pour le parseur
        text = ""
    if not text.strip():  # repli : on retire simplement les balises
        text = html_lib.unescape(re.sub(r"(?s)<(style|script)\b.*?</\1>|<[^>]+>", " ", content))
    text = text.replace("\xa0", " ").replace("‌", "").replace("​", "")
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()]
    out, blank = [], 0
    for line in lines:
        blank = blank + 1 if not line else 0
        if blank <= 1:
            out.append(line)
    return "\n".join(out).strip()


def _addr(recipient) -> dict:
    return (recipient or {}).get("EmailAddress") or {}


def _names(recipients) -> str:
    return "; ".join(r for r in (_addr(x).get("Name") or _addr(x).get("Address")
                                 for x in recipients or []) if r)


def visible_attachments(message: dict) -> list[str]:
    return [a.get("Name") or "" for a in message.get("Attachments") or []
            if not a.get("IsInline") and a.get("Name")]


def mail_to_dict(m: dict) -> dict:
    sender = _addr(m.get("From") or m.get("Sender"))
    kind = str(m.get("@odata.type") or "")
    return {
        "entry_id": m.get("Id") or "",
        "type": "réunion" if "EventMessage" in kind else "mail",
        "subject": m.get("Subject") or "(sans objet)",
        "sender": sender.get("Name") or "",
        "sender_email": sender.get("Address") or "",
        "to": _names(m.get("ToRecipients")),
        "cc": _names(m.get("CcRecipients")),
        "received": parse_utc(m.get("ReceivedDateTime")),
        "unread": m.get("IsRead") is False,
        "attachments": visible_attachments(m),
    }


def event_is_teams(event: dict) -> bool:
    provider = str(event.get("OnlineMeetingProvider") or "")
    url = event.get("OnlineMeetingUrl") or (event.get("OnlineMeeting") or {}).get("JoinUrl") or ""
    location = (event.get("Location") or {}).get("DisplayName") or ""
    return bool("teams" in provider.lower() or TEAMS_RE.search(url)
                or TEAMS_RE.search(location)
                or (event.get("IsOnlineMeeting") and "teams" in url.lower()))


def _event_times(event: dict) -> tuple[dt.datetime | None, dt.datetime | None]:
    """Début et fin en heure locale ; « journée entière » : dates non décalées."""
    convert = parse_wall if event.get("IsAllDay") else parse_utc
    return convert(event.get("Start")), convert(event.get("End"))


def event_to_dict(e: dict) -> dict:
    start, end = _event_times(e)
    return {
        "entry_id": e.get("Id") or "",
        "subject": e.get("Subject") or "(sans objet)",
        "start": start,
        "end": end,
        "location": (e.get("Location") or {}).get("DisplayName") or "",
        "organizer": _addr(e.get("Organizer")).get("Name") or "",
        "all_day": bool(e.get("IsAllDay")),
        "recurring": e.get("Type") in ("Occurrence", "Exception", "SeriesMaster")
                     or bool(e.get("SeriesMasterId")),
        "teams": event_is_teams(e),
    }


def contact_to_dict(c: dict) -> dict:
    emails = [a.get("Address") for a in c.get("EmailAddresses") or [] if a.get("Address")]
    phones = c.get("BusinessPhones") or []
    return {
        "entry_id": c.get("Id") or "",
        "type": "contact",
        "name": c.get("DisplayName") or "(sans nom)",
        "company": c.get("CompanyName") or "",
        "job_title": c.get("JobTitle") or "",
        "emails": emails,
        "phone": phones[0] if phones else "",
        "mobile": c.get("MobilePhone1") or "",
    }


def person_to_dict(p: dict) -> dict:
    cls = ((p.get("PersonType") or {}).get("Class") or "")
    sub = ((p.get("PersonType") or {}).get("Subclass") or "")
    scored = sorted(p.get("ScoredEmailAddresses") or [],
                    key=lambda a: -(a.get("RelevanceScore") or 0))
    smtp = (scored[0].get("Address") if scored else "") or p.get("UserPrincipalName") or ""
    phones = p.get("Phones") or []

    def phone(kind):
        for item in phones:
            if kind in str(item.get("Type") or "").lower() and item.get("Number"):
                return item["Number"]
        return ""

    return {
        "name": p.get("DisplayName") or "(sans nom)",
        "smtp": smtp,
        "company": p.get("CompanyName") or "",
        "job_title": p.get("JobTitle") or "",
        "department": p.get("Department") or "",
        "phone": phone("business") or (phones[0].get("Number") if phones else "") or "",
        "mobile": phone("mobile"),
        "type": "liste de distribution" if cls == "Group" else "personne",
        "gal": "annuaire" if sub in ("OrganizationUser", "PublicDistributionList",
                                      "UnifiedGroup", "DistributionList") else "contacts fréquents",
    }


# --- Session ---


class OwaSession:
    """Session OWA : attache le Chrome dédié, récupère le jeton dans la page,
    expose des méthodes qui renvoient les mêmes dicts que le backend COM."""

    def __init__(self, autostart: bool = True, token_timeout: float = 60,
                 interactive: bool = False):
        self._init_state()
        self._interactive = interactive
        self._token_timeout = token_timeout
        acquire_lock()
        self._locked = True
        try:
            self._connect(autostart)
        except _playwright_error() as exc:
            self.close()
            raise OwaError(f"Navigateur : {str(exc).splitlines()[0][:200]}") from exc
        except BaseException:
            self.close()
            raise

    def _init_state(self) -> None:
        self._pw = self._browser = self._page = None
        self._stop_on_close = False
        self._locked = False
        self._account = None
        self._children_cache: dict[str, list[dict]] = {}

    # -- cycle de vie --

    def _connect(self, autostart: bool) -> None:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise OwaError("Playwright est requis sous Linux : "
                           "pipx inject outlook-manager playwright") from exc
        started = False
        if cdp_alive():
            found = own_browser()
            if found is None:
                raise OwaError(f"Le port {cdp_port()} est utilisé par un autre programme "
                               "que le Chrome d'olm (variable OLM_CDP_PORT pour en changer).")
            # « auto » encore en vie : laissé par une commande interrompue, on le
            # reprend et on l'arrêtera en sortant.
            self._stop_on_close = found[1] == "auto"
            stop_on_exit(self._stop_on_close)
        else:
            if not autostart:
                raise OwaError("Aucun navigateur OWA actif (« olm browser start »).")
            stop_on_exit(True)  # avant le lancement : une interruption l'arrêtera
            started = browser_start(headless=True, mode="auto")
            self._stop_on_close = True
        self._pw = sync_playwright().start()
        self._browser = self._attach()
        if not self._browser.contexts:
            raise OwaError("Chrome n'expose pas son profil (contexte par défaut absent).")
        context = self._browser.contexts[0]
        context.add_init_script(HOOK_JS)
        self._page = None if started else self._reusable_page(context)
        if self._page is None:
            pages = list(context.pages)
            self._page = pages[0] if pages else context.new_page()
            if started:
                # Une seule page : la reprise de session de Chrome restaure les
                # onglets de la fois précédente (lent s'ils s'accumulent).
                for extra in pages[1:]:
                    try:
                        extra.close()
                    except Exception:
                        pass
            self._open_and_capture()

    def _attach(self):
        """connect_over_cdp, avec un second essai : juste après le démarrage,
        Chrome ferme parfois des pages restaurées pendant l'attache."""
        last = None
        for _ in range(2):
            try:
                browser = self._pw.chromium.connect_over_cdp(f"http://127.0.0.1:{cdp_port()}")
                if browser.contexts:
                    browser.contexts[0].pages  # provoque l'erreur ici si la cible vient de se fermer
                return browser
            except Exception as exc:  # TargetClosedError, etc.
                last = exc
                time.sleep(2)
        raise OwaError(f"Impossible de s'attacher à Chrome : {str(last).splitlines()[0][:160]}")

    @staticmethod
    def _host(page) -> str:
        return urlparse(page.url).hostname or ""

    @classmethod
    def _reusable_page(cls, context):
        """Page OWA laissée ouverte par une exécution précédente : son accroche
        est toujours en place, donc aucun rechargement."""
        for page in context.pages:
            try:
                if cls._host(page) in OWA_HOSTS and page.evaluate(STATE_JS):
                    return page
            except Exception:
                continue
        return None

    def _open_and_capture(self) -> None:
        """Charge OWA et attend que la page ait émis une requête authentifiée."""
        pw_error = _playwright_error()
        try:
            self._page.goto(OWA_URL, wait_until="domcontentloaded", timeout=60000)
        except pw_error as exc:
            raise OwaError(f"OWA est injoignable : {str(exc).splitlines()[0][:160]}") from exc
        started = time.time()
        deadline = started + self._token_timeout
        on_login_since = None
        picked = False
        while time.time() < deadline:
            try:
                host = self._host(self._page)
                state = self._page.evaluate(STATE_JS) if host in OWA_HOSTS else 0
            except pw_error:  # navigation en cours
                self._page.wait_for_timeout(400)
                continue
            # jeton Outlook, ou à défaut (format inconnu) un autre jeton après 10 s
            if state == 2 or (state == 1 and time.time() - started > 10):
                return
            if host in LOGIN_HOSTS:
                on_login_since = on_login_since or time.time()
                if not self._interactive and not picked and time.time() - on_login_since > 3:
                    picked = True
                    self._pick_account()
                if not self._interactive and time.time() - on_login_since > 8:
                    raise OwaError("Session OWA absente ou expirée : lancez "
                                   "« olm browser login » pour vous reconnecter.")
            else:
                on_login_since = None
            self._page.wait_for_timeout(400)
        raise OwaError("OWA n'a pas émis de requête authentifiée à temps "
                       "(« olm browser login » si la session a expiré).")

    def _pick_account(self) -> None:
        """Sélecteur de compte d'Entra (prompt=select_account) : clique sur le
        compte déjà connecté. Sans effet si la page demande un mot de passe."""
        try:
            self._page.locator('div[role="button"]:has-text("@"), [data-test-id*="@"]').first.click(timeout=2500)
        except Exception:
            pass

    def close(self) -> None:
        page, browser, pw = self._page, self._browser, self._pw
        stop, locked = self._stop_on_close, self._locked
        self._page = self._browser = self._pw = None
        self._stop_on_close = self._locked = False
        close_sent = False
        if stop and page:
            # On quitte sur une page vide : la reprise de session garde les
            # cookies mais n'aura pas d'OWA à recharger au prochain démarrage.
            try:
                page.goto("about:blank", wait_until="commit", timeout=5000)
            except Exception:
                pass
        if stop and browser:
            try:
                browser.new_browser_cdp_session().send("Browser.close")
                close_sent = True
            except Exception:
                close_sent = not cdp_alive()  # la connexion tombe quand Chrome quitte
        for step in (browser.close if browser else None, pw.stop if pw else None):
            try:
                if step:
                    step()
            except Exception:
                pass
        try:
            if stop:
                browser_stop(close_sent=close_sent)
                stop_on_exit(False)
        finally:
            if locked:
                release_lock()

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()

    # -- appels REST (exécutés dans la page) --

    def _evaluate(self, script, arg=None):
        try:
            return self._page.evaluate(script, arg)
        except _playwright_error() as exc:
            raise OwaError(f"Navigateur : {str(exc).splitlines()[0][:200]}") from exc

    def _raw(self, method, path, body=None, prefer="", binary=False):
        arg = {"method": method, "url": API_PREFIX + path, "body": body,
               "prefer": f"{BASE_PREFER}, {prefer}" if prefer else BASE_PREFER,
               "binary": binary, "timeout": 300000 if binary else 60000}

        def rejected(res):  # la requête n'a pas été traitée : la rejouer est sans risque
            return res["status"] == 401 or (res["status"] == 0 and res.get("text") == "no-token")

        result = self._evaluate(FETCH_JS, arg)
        if rejected(result):
            # Jeton périmé : OWA le renouvelle de lui-même, on attend le nouveau ;
            # sinon on recharge la page (qui signale une session expirée).
            if self._wait_fresh_token():
                result = self._evaluate(FETCH_JS, arg)
            if rejected(result):
                self._open_and_capture()
                result = self._evaluate(FETCH_JS, arg)
        if method == "GET":
            # Lecture seule : un second essai après une coupure ou une limitation.
            if result["status"] == 0 and result.get("text") in ("timeout", "network"):
                result = self._evaluate(FETCH_JS, arg)
            elif result["status"] in (429, 503, 504):
                time.sleep(3)
                result = self._evaluate(FETCH_JS, arg)
        return result

    def _wait_fresh_token(self, timeout: float = 30) -> bool:
        """Attend que la page capte un jeton différent de l'actuel."""
        pw_error = _playwright_error()
        try:
            self._page.evaluate(
                "() => { const o = window.__olm; window.__olmOld = o ? (o.auth || o.other) : null; }")
        except pw_error:
            pass
        check = ("() => { const o = window.__olm; const t = o && (o.auth || o.other); "
                 "return !!t && t !== window.__olmOld; }")
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                if self._page.evaluate(check):
                    return True
                if self._host(self._page) in LOGIN_HOSTS:
                    return False
                self._page.wait_for_timeout(400)
            except pw_error:  # navigation en cours
                time.sleep(0.4)
        return False

    def request(self, method, path, params=None, body=None, prefer="", binary=False):
        if params:
            path += ("&" if "?" in path else "?") + "&".join(
                f"{k}={quote(str(v), safe='')}" for k, v in params.items() if v is not None)
        result = self._raw(method, path, body, prefer, binary)
        status = result["status"]
        where = f"{method} {_short_path(path)}"
        if status == 0:
            reason = {"timeout": "délai dépassé", "network": "connexion coupée",
                      "no-token": "pas de jeton"}.get(result.get("text"), "pas de réponse")
            hint = "" if method == "GET" else (" L'opération a peut-être été effectuée : "
                                               "vérifiez avant de la relancer.")
            raise OwaError(f"OWA n'a pas répondu ({reason}) sur {where}.{hint}")
        if status >= 400:
            detail = ""
            try:
                err = json.loads(result.get("text") or "{}").get("error") or {}
                if err:
                    detail = f" ({err.get('code')}: {str(err.get('message'))[:200]})"
            except (ValueError, AttributeError):
                pass
            if status == 404:
                raise OwaError("Élément introuvable : identifiant inconnu ou périmé "
                               f"(404 sur {where}){detail}")
            raise OwaError(f"OWA a répondu {status} sur {where}{detail}")
        if binary:
            return base64.b64decode(result.get("b64") or "")
        text = result.get("text") or ""
        if not text:
            return None
        try:
            return json.loads(text)
        except ValueError as exc:
            raise OwaError(f"Réponse illisible d'OWA sur {where}.") from exc

    def get(self, path, params=None, prefer=""):
        return self.request("GET", path, params, prefer=prefer)

    def iter_items(self, path, params=None):
        """Parcourt une collection en suivant @odata.nextLink, page par page."""
        page = self.get(path, params) or {}
        for _ in range(MAX_PAGES):
            yield from page.get("value") or []
            nxt = page.get("@odata.nextLink")
            if not nxt:
                return
            parsed = urlparse(nxt)
            rel = parsed.path[len(API_PREFIX):] if parsed.path.startswith(API_PREFIX) else parsed.path
            page = self.get(rel + ("?" + parsed.query if parsed.query else "")) or {}

    def get_all(self, path, params, limit):
        """Jusqu'à `limit` éléments d'une collection (None = tout)."""
        items = []
        for item in self.iter_items(path, params):
            items.append(item)
            if limit and len(items) >= limit:
                break
        return items

    # -- boîte et dossiers --

    def account(self) -> str:
        if not self._account:
            me = self.get("/me") or {}
            self._account = me.get("EmailAddress") or me.get("Alias") or "OWA"
        return self._account

    def check_store(self, name):
        if name and norm(name) not in norm(self.account()):
            raise OwaError(f"Seule la boîte {self.account()} est accessible via OWA "
                           f"(« {name} » demandée).")

    def _children(self, parent: str) -> list[dict]:
        if parent not in self._children_cache:
            self._children_cache[parent] = self.get_all(
                f"/me/mailfolders/{quote(parent, safe='')}/childfolders",
                {"$top": 250, "$select": FOLDER_SELECT}, None)
        return self._children_cache[parent]

    @staticmethod
    def _match_folder(children: list[dict], wanted: str, fuzzy: bool) -> dict | None:
        """Sous-dossier nommé `wanted`. Égalité stricte, puis sans accents ni
        casse, puis sans émojis ni ponctuation ; avec `fuzzy`, début puis
        fragment du nom à condition qu'un seul dossier corresponde."""
        def name(child):
            return child.get("DisplayName") or ""

        tiers = [lambda c: name(c) == wanted,
                 lambda c: norm(name(c)) == norm(wanted)]
        key = loose(wanted)
        if key:
            tiers.append(lambda c: loose(name(c)) == key)
            if fuzzy:
                tiers += [lambda c: loose(name(c)).startswith(key),
                          lambda c: key in loose(name(c))]
        for tier in tiers:
            hits = [c for c in children if tier(c)]
            if len(hits) == 1:
                return hits[0]
            if len(hits) > 1:
                names = ", ".join(sorted(name(c) for c in hits)[:8])
                raise OwaError(f"Dossier ambigu : « {wanted} » correspond à {names}. "
                               "Précisez le nom.")
        if fuzzy:
            names = ", ".join(sorted(name(c) for c in children)[:30]) or "aucun sous-dossier"
            raise OwaError(f"Dossier introuvable : « {wanted} » (disponibles : {names}).")
        return None

    def find_folder(self, path=None, default="inbox", with_name=False) -> dict:
        """Alias ou chemin « A/B/C » -> {"id", "name"}.

        Un nom de dossier peut lui-même contenir « / » (« Divers/Test ») : à
        chaque niveau on essaie d'abord le nom le plus long possible."""
        text = (path or default).strip().strip("/\\").strip()
        tokens = re.split(r"([/\\])", text)  # noms et séparateurs alternés
        names, seps = tokens[0::2], tokens[1::2]

        def joined(start, count):
            out = names[start]
            for index in range(start + 1, start + count):
                out += seps[index - 1] + names[index]
            return out.strip()

        parent, labels, index, alias = "msgfolderroot", [], 0, None
        while index < len(names):
            if not names[index].strip():
                index += 1
                continue
            folder = used = None
            for count in range(len(names) - index, 0, -1):
                candidate = joined(index, count)
                if not candidate:
                    continue
                if not labels and count == 1 and norm(candidate) in FOLDER_ALIASES:
                    alias = FOLDER_ALIASES[norm(candidate)]
                    folder, used = {"Id": alias, "DisplayName": candidate}, 1
                    break
                folder = self._match_folder(self._children(parent), candidate, fuzzy=False)
                if folder:
                    used = count
                    break
            if not folder:
                folder = self._match_folder(self._children(parent), joined(index, 1), fuzzy=True)
                used = 1
            parent = folder["Id"]
            labels.append(folder.get("DisplayName"))
            index += used
        if parent == "msgfolderroot":
            raise OwaError("Nom de dossier vide.")
        if with_name and alias:  # alias : on demande le vrai nom au serveur
            info = self.get(f"/me/mailfolders/{alias}", {"$select": "DisplayName"}) or {}
            labels[0] = info.get("DisplayName") or labels[0]
        return {"id": parent, "name": "/".join(label or "?" for label in labels)}

    def create_folder(self, name: str, parent_id: str = "msgfolderroot") -> dict:
        """Crée le sous-dossier `name` dans `parent_id` -> {"id", "name", "created"}.

        `name` est pris tel quel : il peut contenir « / ». Si un dossier du même
        nom existe déjà (casse et accents ignorés), il est renvoyé sans rien
        créer : relancer la commande est donc sans risque."""
        name = re.sub(r"\s+", " ", name or "").strip()
        if not name:
            raise OwaError("Nom de dossier vide.")
        if len(name) > 255:
            raise OwaError("Nom de dossier trop long (255 caractères au plus).")
        for child in self._children(parent_id):
            if norm(child.get("DisplayName") or "") == norm(name):
                return {"id": child["Id"], "name": child.get("DisplayName") or name, "created": False}
        made = self.request("POST", f"/me/mailfolders/{quote(parent_id, safe='')}/childfolders",
                            body={"DisplayName": name}) or {}
        if not made.get("Id"):
            raise OwaError(f"OWA n'a pas confirmé la création du dossier « {name} ».")
        self._children_cache.pop(parent_id, None)
        return {"id": made["Id"], "name": made.get("DisplayName") or name, "created": True}

    def remove_empty_folder(self, folder_id: str) -> dict:
        """Met le dossier `folder_id` à la corbeille s'il est vide -> {"id", "name"}.

        Refusé s'il contient un élément ou un sous-dossier, ou si c'est un
        dossier système. Rien n'est effacé : le dossier va dans les éléments
        supprimés, d'où il peut être ressorti."""
        if folder_id == "msgfolderroot" or folder_id in FOLDER_ALIASES.values():
            raise OwaError("Dossier système : il ne se retire pas.")
        path = f"/me/mailfolders/{quote(folder_id, safe='')}"
        info = self.get(path, {"$select": "DisplayName,TotalItemCount,ChildFolderCount"}) or {}
        name = info.get("DisplayName") or "?"
        items, children = info.get("TotalItemCount"), info.get("ChildFolderCount")
        if items is None or children is None:
            raise OwaError(f"Contenu de « {name} » illisible : dossier laissé en place.")
        if items or children:
            raise OwaError(f"« {name} » n'est pas vide ({items} élément(s), {children} sous-dossier(s)).")
        moved = self.request("POST", f"{path}/move", body={"DestinationId": "deleteditems"}) or {}
        if not moved.get("Id"):
            raise OwaError(f"OWA n'a pas confirmé le retrait du dossier « {name} ».")
        self._children_cache.clear()
        return {"id": moved["Id"], "name": name}

    def resolve_folder(self, path=None, default="inbox") -> str:
        """Alias ou chemin « A/B/C » -> identifiant (ou nom bien connu) de dossier."""
        return self.find_folder(path, default)["id"]

    def folder_tree(self, folder_id: str | None = None, depth=None) -> dict:
        if folder_id is None:
            root = {"DisplayName": self.account(), "Id": "msgfolderroot", "ChildFolderCount": 1}
        else:
            root = self.get(f"/me/mailfolders/{quote(folder_id, safe='')}",
                            {"$select": FOLDER_SELECT}) or {}
        return self._subtree(root, depth, "")

    def _subtree(self, folder: dict, depth, parent_path: str) -> dict:
        name = folder.get("DisplayName") or ""
        path = f"{parent_path}/{name}" if parent_path else name
        node = {"name": name, "path": path, "items": folder.get("TotalItemCount") or 0,
                "unread": folder.get("UnreadItemCount") or 0, "children": []}
        if (depth is None or depth > 1) and folder.get("ChildFolderCount"):
            nxt = None if depth is None else depth - 1
            for kid in self._children(folder["Id"]):
                node["children"].append(self._subtree(kid, nxt, path))
        return node

    # -- mails --

    def list_mails(self, folder_id: str, limit=20, unread_only=False) -> list[dict]:
        params = {"$top": min(limit or 250, 250), "$orderby": "ReceivedDateTime desc",
                  "$select": MAIL_SELECT, "$expand": ATT_EXPAND}
        if unread_only:
            params["$filter"] = "IsRead eq false"
        rows = self.get_all(f"/me/mailfolders/{quote(folder_id, safe='')}/messages", params, limit)
        return [mail_to_dict(m) for m in rows]

    def search_mails(self, folder_id, query=None, subject_only=False, sender=None,
                     since=None, until=None, has_attachments=False, attachment_name=None,
                     limit=50, scan_limit=5000) -> list[dict]:
        """Recherche KQL dans un dossier, affinée côté client.

        Les bornes de date de KQL sont à la journée et en UTC : on élargit la
        requête d'un jour de chaque côté, puis on filtre sur l'heure locale
        exacte. De même « hasattachments » compte les images de signature : on
        ne garde que les mails ayant une pièce jointe visible."""
        day = dt.timedelta(days=1)
        needle = norm(attachment_name) if attachment_name else None
        want_attachments = bool(has_attachments or needle)
        terms = []
        if query:
            terms.append(f"subject:{kql_quote(query)}" if subject_only else kql_quote(query))
        if sender:
            terms.append(f"from:{kql_quote(sender)}")
        if since:
            terms.append(f"received>={since - day:%Y-%m-%d}")
        if until:
            terms.append(f"received<={until + day:%Y-%m-%d}")
        if want_attachments:
            terms.append("hasattachments:true")
        if not terms:
            raise OwaError("Recherche vide : indiquez un texte ou un filtre.")
        refine = bool(since or until or want_attachments)
        params = {"$search": search_param(" ".join(terms)),
                  "$top": 250 if refine else min(limit or 250, 250),
                  "$select": MAIL_SELECT, "$expand": ATT_EXPAND}
        out = []
        rows = self.iter_items(f"/me/mailfolders/{quote(folder_id, safe='')}/messages", params)
        for scanned, row in enumerate(rows, 1):
            mail = mail_to_dict(row)
            received = mail["received"]
            keep = not (since and received and received < since)
            keep = keep and not (until and received and received > until)
            keep = keep and not (want_attachments and not mail["attachments"])
            keep = keep and not (needle and not any(needle in norm(n) for n in mail["attachments"]))
            if keep:
                out.append(mail)
            if (limit and len(out) >= limit) or scanned >= scan_limit:
                break
        return out

    def read_mail(self, entry_id: str, html=False, attachments_dir=None):
        """Renvoie (mail avec « body », chemins des pièces jointes enregistrées).
        Une pièce jointe illisible n'empêche pas de lire le mail : elle est
        listée dans « attachment_errors »."""
        path = f"/me/messages/{quote(entry_id, safe='')}"
        message = self.get(path, {"$select": MAIL_SELECT + ",Body,BodyPreview,Sender",
                                  "$expand": ATT_EXPAND},
                           prefer='outlook.body-content-type="html"') or {}
        data = mail_to_dict(message)
        body = message.get("Body") or {}
        content = body.get("Content") or ""
        is_html = str(body.get("ContentType") or "").lower() == "html"
        data["body"] = html_to_text(content) if (is_html and not html) else content
        if not data["body"].strip():  # corps vide : aperçu fourni par le serveur
            data["body"] = (message.get("BodyPreview") or "").strip()
        saved, errors = [], []
        if attachments_dir:
            try:
                os.makedirs(attachments_dir, exist_ok=True)
            except OSError as exc:
                raise OwaError(f"Dossier de destination inutilisable : {exc}") from exc
            for att in message.get("Attachments") or []:
                if att.get("IsInline"):
                    continue  # images de signature : même règle que la liste « pj »
                name = safe_filename(att.get("Name"))
                try:
                    blob = self.request(
                        "GET", f"{path}/attachments/{quote(att.get('Id') or '', safe='')}/$value",
                        binary=True)
                    saved.append(write_unique(attachments_dir, name, blob))
                except (OwaError, OSError) as exc:
                    errors.append(f"{name} : {exc}")
            data["attachment_errors"] = errors
        return data, saved

    def _addresses(self, recipients) -> list[str]:
        """Adresses telles quelles ; un nom sans « @ » est résolu dans l'annuaire
        (erreur s'il est ambigu), comme le fait Outlook."""
        out = []
        for value in recipients or []:
            value = (value or "").strip()
            if not value:
                continue
            out.append(value if EMAIL_RE.match(value) else self.resolve_recipient(value)["smtp"])
        if not out:
            raise OwaError("Aucun destinataire.")
        return out

    def forward_mail(self, entry_id, recipients, message=None, send=False) -> dict:
        addresses = self._addresses(recipients)
        body = {"Comment": message or "",
                "ToRecipients": [{"EmailAddress": {"Address": a}} for a in addresses]}
        path = f"/me/messages/{quote(entry_id, safe='')}"
        if send:
            subject = (self.get(path, {"$select": "Subject"}) or {}).get("Subject") or ""
            self.request("POST", path + "/forward", body=body)
            return {"action": "envoyé", "to": addresses, "subject": subject}
        draft = self.request("POST", path + "/createforward", body=body) or {}
        link = draft.get("WebLink") or ""
        action = "brouillon enregistré dans Brouillons"
        if link and os.environ.get("OLM_OPEN_DRAFT", "1") != "0":
            try:
                subprocess.Popen(["xdg-open", link], stdin=subprocess.DEVNULL,
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                 start_new_session=True)
                action += " (ouvert dans le navigateur)"
            except OSError:
                pass
        return {"action": action, "to": addresses, "subject": draft.get("Subject") or "",
                "draft_id": draft.get("Id") or "", "link": link}

    def move_mail(self, entry_id: str, destination: str) -> dict:
        """Déplace un mail vers un dossier (identifiant ou nom bien connu).
        Ne supprime jamais : la corbeille est un simple dossier de destination."""
        moved = self.request("POST", f"/me/messages/{quote(entry_id, safe='')}/move",
                             body={"DestinationId": destination}) or {}
        return {"entry_id": moved.get("Id") or entry_id,
                "subject": moved.get("Subject") or ""}

    # -- invitations et agenda --

    def list_invitations(self, folder_id: str, teams=None, limit=50, scan_limit=2000) -> list[dict]:
        """Invitations (recherche KQL « kind:meetings »), lues en une seule
        requête : type de message et événement associé via $select/$expand."""
        cast = "Microsoft.OutlookServices.EventMessage"
        params = {
            "$search": search_param("kind:meetings"),
            "$top": 100 if teams is not None else min(limit or 100, 100),
            "$select": f"Id,Subject,From,ReceivedDateTime,{cast}/MeetingMessageType",
            "$expand": (f"{cast}/Event($select=Start,End,IsAllDay,Location,IsOnlineMeeting,"
                        "OnlineMeetingUrl,OnlineMeetingProvider)"),
        }
        out = []
        rows = self.iter_items(f"/me/mailfolders/{quote(folder_id, safe='')}/messages", params)
        for scanned, row in enumerate(rows, 1):
            event = row.get("Event") or {}
            start, end = _event_times(event)
            is_teams = event_is_teams(event)
            if teams is None or is_teams is teams:
                out.append({
                    "entry_id": row.get("Id") or "",
                    "kind": MEETING_KINDS.get(row.get("MeetingMessageType") or "") or (
                        "demande" if "EventMessageRequest" in str(row.get("@odata.type")) else "réunion"),
                    "subject": row.get("Subject") or "(sans objet)",
                    "organizer": _addr(row.get("From")).get("Name") or "",
                    "received": parse_utc(row.get("ReceivedDateTime")),
                    "start": start,
                    "end": end,
                    "location": (event.get("Location") or {}).get("DisplayName") or "",
                    "teams": is_teams,
                })
            if (limit and len(out) >= limit) or scanned >= scan_limit:
                break
        return out

    def appointments_between(self, start: dt.datetime, end: dt.datetime, max_items=5000) -> list[dict]:
        params = {"startDateTime": to_utc_param(start), "endDateTime": to_utc_param(end),
                  "$top": 100, "$orderby": "Start/DateTime",
                  "$select": "Subject,Start,End,Location,IsAllDay,Organizer,Type,SeriesMasterId,"
                             "IsOnlineMeeting,OnlineMeetingUrl,OnlineMeetingProvider,IsCancelled"}
        rows = self.get_all("/me/calendarview", params, max_items)
        events = [event_to_dict(e) for e in rows if not e.get("IsCancelled")]
        # la fin d'un événement est exclusive : un « journée entière » de la
        # veille finit à minuit pile et n'appartient pas à la plage demandée
        return [e for e in events if not (e["end"] and e["end"] <= start)
                and not (e["start"] and e["start"] >= end)]

    def forward_event(self, entry_id, recipients, message=None, send=False) -> dict:
        if not send:
            raise OwaError(
                "OWA n'a pas de brouillon pour le transfert d'un rendez-vous : relancez "
                "avec --send, ou transférez le mail d'invitation (« olm mail forward »).")
        addresses = self._addresses(recipients)
        path = f"/me/events/{quote(entry_id, safe='')}"
        subject = (self.get(path, {"$select": "Subject"}) or {}).get("Subject") or ""
        self.request("POST", path + "/forward", body={
            "Comment": message or "",
            "ToRecipients": [{"EmailAddress": {"Address": a}} for a in addresses]})
        return {"action": "envoyé", "to": addresses, "subject": subject}

    # -- contacts et annuaire --

    def list_contacts(self, limit=50) -> list[dict]:
        rows = self.get_all("/me/contacts", {"$top": min(limit or 100, 100),
                                             "$select": CONTACT_SELECT}, limit)
        return [contact_to_dict(c) for c in rows]

    def search_contacts(self, query, limit=50) -> list[dict]:
        rows = self.get_all("/me/contacts", {"$top": min(limit or 100, 100),
                                             "$select": CONTACT_SELECT,
                                             "$search": kql_quote(query)}, limit)
        return [contact_to_dict(c) for c in rows]

    def search_directory(self, query, limit=50) -> list[dict]:
        rows = self.get_all("/me/people", {"$top": min(limit or 50, 100),
                                           "$search": kql_quote(query)}, limit)
        people = [person_to_dict(p) for p in rows]
        people.sort(key=lambda p: (p["gal"] != "annuaire", norm(p["name"])))
        return people[:limit] if limit else people

    def resolve_recipient(self, text: str) -> dict:
        candidates = [p for p in self.search_directory(text, 15) if p["smtp"]]
        directory = [p for p in candidates if p["gal"] == "annuaire"] or candidates
        exact = [p for p in directory if norm(p["name"]) == norm(text)
                 or p["smtp"].lower() == text.lower()]
        pool = exact or directory
        distinct = {p["smtp"].lower() for p in pool}
        if len(distinct) != 1:
            hint = ", ".join(sorted({p["name"] for p in pool})[:5])
            raise OwaError(
                f"« {text} » est introuvable ou ambigu dans l'annuaire"
                + (f" (candidats : {hint})" if hint else "")
                + ". Précisez le nom (prénom + nom) ou l'adresse complète.")
        best = pool[0]
        return {"name": best["name"], "address": best["smtp"], "smtp": best["smtp"],
                "company": best["company"], "job_title": best["job_title"],
                "department": best["department"], "phone": best["phone"], "mobile": best["mobile"]}
