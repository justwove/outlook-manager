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

Découpage : owa_browser.py gère le Chrome dédié et le verrou, owa_mapping.py
convertit les objets REST en dicts (sans navigateur) ; ce module porte la
session (jeton, appels REST depuis la page) qui s'appuie sur les deux.
"""

from __future__ import annotations

import base64
import datetime as dt
import json
import os
import re
import subprocess
import time
from urllib.parse import quote, urlparse

from .common import norm
from .owa_browser import (
    acquire_lock, browser_start, browser_stop, cdp_alive, cdp_port, OwaError, own_browser, release_lock,
    stop_on_exit,
)
from .owa_mapping import (
    addr, ATT_EXPAND, CONTACT_SELECT, contact_to_dict, event_is_teams, event_time, event_times,
    event_to_dict, FOLDER_ALIASES, FOLDER_SELECT, html_to_text, kql_quote, loose, MAIL_SELECT,
    mail_to_dict, MEETING_KINDS, parse_utc, person_to_dict, safe_filename, search_param, short_path,
    SHOW_AS, to_utc_param, write_unique,
)


OWA_URL = "https://outlook.cloud.microsoft/mail/"
OWA_HOSTS = ("outlook.cloud.microsoft", "outlook.office.com", "outlook.office365.com")
LOGIN_HOSTS = ("login.microsoftonline.com", "login.live.com", "login.microsoft.com")
API_PREFIX = "/api/" + os.environ.get("OLM_API_VERSION", "v2.0")
# Identifiants immuables : ils ne changent pas quand un élément est déplacé.
BASE_PREFER = 'outlook.timezone="UTC", IdType="ImmutableId"'
MAX_PAGES = 400  # garde-fou contre une pagination sans fin
EMAIL_RE = re.compile(r"^[^@\s<>,;]+@[^@\s<>,;]+\.[^@\s<>,;]+$")


def playwright_error():
    """Classe d'erreur de Playwright (tuple vide s'il n'est pas installé)."""
    try:
        from playwright.sync_api import Error
        return Error
    except ImportError:
        return ()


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
        except playwright_error() as exc:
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
        pw_error = playwright_error()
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
        except playwright_error() as exc:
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
        pw_error = playwright_error()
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
        """Appelle l'API REST d'OWA depuis la page -> JSON décodé (None si corps vide).

        Règle de rejeu (voir `_raw`) : toute méthode est rejouée si la requête n'a
        pas été traitée (401, ou pas de jeton) ; seul GET est rejoué après une
        coupure, un délai dépassé ou une limitation (429/503/504). Un POST sans
        réponse n'est jamais rejoué : il a pu aboutir."""
        if params:
            path += ("&" if "?" in path else "?") + "&".join(
                f"{k}={quote(str(v), safe='')}" for k, v in params.items() if v is not None)
        result = self._raw(method, path, body, prefer, binary)
        status = result["status"]
        where = f"{method} {short_path(path)}"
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

    @staticmethod
    def _folder_name(name: str) -> str:
        """Nom de dossier nettoyé (espaces réduits) ; refuse un nom vide ou trop long."""
        name = re.sub(r"\s+", " ", name or "").strip()
        if not name:
            raise OwaError("Nom de dossier vide.")
        if len(name) > 255:
            raise OwaError("Nom de dossier trop long (255 caractères au plus).")
        return name

    def folder_exists(self, name: str, parent_id: str = "msgfolderroot") -> dict | None:
        """Sous-dossier de `parent_id` portant ce nom (casse et accents ignorés)
        -> {"id", "name"}, ou None. Lecture seule ; refuse un nom invalide."""
        name = self._folder_name(name)
        for child in self._children(parent_id):
            if norm(child.get("DisplayName") or "") == norm(name):
                return {"id": child["Id"], "name": child.get("DisplayName") or name}
        return None

    def folder_counts(self, folder_id: str) -> dict:
        """Contenu du dossier -> {"name", "items", "children"}. Lecture seule ;
        refuse un dossier système ou dont le contenu est illisible."""
        if folder_id == "msgfolderroot" or folder_id in FOLDER_ALIASES.values():
            raise OwaError("Dossier système : il ne se retire pas.")
        info = self.get(f"/me/mailfolders/{quote(folder_id, safe='')}",
                        {"$select": "DisplayName,TotalItemCount,ChildFolderCount"}) or {}
        name = info.get("DisplayName") or "?"
        items, children = info.get("TotalItemCount"), info.get("ChildFolderCount")
        if items is None or children is None:
            raise OwaError(f"Contenu de « {name} » illisible : dossier laissé en place.")
        return {"name": name, "items": items, "children": children}

    def create_folder(self, name: str, parent_id: str = "msgfolderroot") -> dict:
        """Crée le sous-dossier `name` dans `parent_id` -> {"id", "name", "created"}.

        `name` est pris tel quel : il peut contenir « / ». Si un dossier du même
        nom existe déjà (casse et accents ignorés), il est renvoyé sans rien
        créer : relancer la commande est donc sans risque."""
        name = self._folder_name(name)
        existing = self.folder_exists(name, parent_id)
        if existing:
            return dict(existing, created=False)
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
        counts = self.folder_counts(folder_id)
        name = counts["name"]
        if counts["items"] or counts["children"]:
            raise OwaError(f"« {name} » n'est pas vide ({counts['items']} élément(s), "
                           f"{counts['children']} sous-dossier(s)).")
        path = f"/me/mailfolders/{quote(folder_id, safe='')}"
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
            start, end = event_times(event)
            is_teams = event_is_teams(event)
            if teams is None or is_teams is teams:
                out.append({
                    "entry_id": row.get("Id") or "",
                    "kind": MEETING_KINDS.get(row.get("MeetingMessageType") or "") or (
                        "demande" if "EventMessageRequest" in str(row.get("@odata.type")) else "réunion"),
                    "subject": row.get("Subject") or "(sans objet)",
                    "organizer": addr(row.get("From")).get("Name") or "",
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

    def create_event(self, subject: str, start: dt.datetime, end: dt.datetime,
                     show_as: str = "busy", body: str | None = None, html: bool = False,
                     dry_run: bool = False) -> dict:
        """Crée un rendez-vous dans le calendrier -> dict + {"show_as", "created"}.

        Le rendez-vous n'a aucun participant : rien n'est envoyé à personne.
        `start` et `end` sont en heure locale. Si un rendez-vous de même objet
        existe déjà aux mêmes heures, il est renvoyé sans rien créer : relancer
        la commande est donc sans risque. `dry_run` fait cette vérification et
        s'arrête là."""
        subject = re.sub(r"\s+", " ", subject or "").strip()
        if not subject:
            raise OwaError("Objet du rendez-vous vide.")
        if len(subject) > 255:
            raise OwaError("Objet du rendez-vous trop long (255 caractères au plus).")
        if show_as not in SHOW_AS:
            raise OwaError(f"Disponibilité inconnue « {show_as} » (choix : {', '.join(SHOW_AS)}).")
        if end <= start:
            raise OwaError("La fin du rendez-vous doit être postérieure à son début.")
        select = "Subject,Start,End,ShowAs,Location,IsAllDay,Organizer,Type"
        same_slot = self.get_all("/me/calendarview", {
            "startDateTime": to_utc_param(start), "endDateTime": to_utc_param(end),
            "$top": 100, "$select": select + ",IsCancelled"}, 500)
        for event in same_slot:
            if (not event.get("IsCancelled") and norm(event.get("Subject") or "") == norm(subject)
                    and event_times(event) == (start, end)):
                return self._created_event(event, start, end, created=False)
        if dry_run:
            return {"entry_id": "", "subject": subject, "start": start, "end": end,
                    "show_as": show_as, "created": False}
        payload = {"Subject": subject, "Start": event_time(start), "End": event_time(end),
                   "ShowAs": SHOW_AS[show_as]}
        if body:
            payload["Body"] = {"ContentType": "HTML" if html else "Text", "Content": body}
        made = self.request("POST", "/me/events", {"$select": select}, body=payload) or {}
        if not made.get("Id"):
            raise OwaError(f"OWA n'a pas confirmé la création du rendez-vous « {subject} ».")
        return self._created_event(made, start, end, created=True)

    @staticmethod
    def _created_event(event: dict, start: dt.datetime, end: dt.datetime, created: bool) -> dict:
        names = {rest: name for name, rest in SHOW_AS.items()}
        result = event_to_dict(event)
        # heures demandées : la réponse à une création les donne dans le fuseau
        # du rendez-vous, pas en UTC comme les lectures
        result.update(start=start, end=end, created=created,
                      show_as=names.get(event.get("ShowAs"), "busy"))
        return result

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
