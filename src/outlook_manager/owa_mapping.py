"""Mappage OWA -> dicts d'olm : Python pur, sans navigateur.

Convertit les objets REST de l'API Outlook (mails, rendez-vous, contacts,
personnes) dans les mêmes dicts que le backend COM, et regroupe les aides de
texte, de dates, de noms de fichiers et de recherche (KQL) qu'ils utilisent.
"""

from __future__ import annotations

import datetime as dt
import html as html_lib
import os
import re
from html.parser import HTMLParser

from .common import TEAMS_RE, norm


# --- Utilitaires ---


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


def local_zone() -> str | None:
    """Fuseau de la machine sous son nom IANA (« Europe/Paris »), ou None s'il est inconnu."""
    name = os.environ.get("TZ", "").lstrip(":")
    if not name:
        _, _, name = os.path.realpath("/etc/localtime").partition("/zoneinfo/")
    name = re.sub(r"^(posix|right)/", "", name)
    return name if re.fullmatch(r"[A-Za-z_]+(/[A-Za-z0-9_+-]+){1,2}", name) else None


def event_time(value: dt.datetime) -> dict:
    """Heure locale naïve -> date REST d'un rendez-vous à créer.

    Avec le fuseau de la machine quand il est connu, pour qu'Outlook affiche
    le rendez-vous dans ce fuseau ; en UTC sinon."""
    zone = local_zone()
    if not zone:
        value, zone = value.astimezone(dt.timezone.utc), "UTC"
    return {"DateTime": value.strftime("%Y-%m-%dT%H:%M:%S"), "TimeZone": zone}


def kql_quote(text: str) -> str:
    """Texte libre -> expression KQL entre guillemets (guillemets et barres
    obliques inverses retirés : ils casseraient la requête)."""
    return '"' + " ".join(re.sub(r'["\\]+', " ", text).split()) + '"'


def search_param(text: str) -> str:
    """Valeur du paramètre $search : la requête entre guillemets, échappée."""
    return '"' + text.replace("\\", " ").replace('"', '\\"') + '"'


def short_path(path: str) -> str:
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


MEETING_KINDS = {
    "MeetingRequest": "demande",
    "MeetingCancelled": "annulation",
    "MeetingDeclined": "réponse (refus)",
    "MeetingAccepted": "réponse (acceptation)",
    "MeetingTenativelyAccepted": "réponse (provisoire)",  # faute d'orthographe de l'API
    "MeetingTentativelyAccepted": "réponse (provisoire)",
}

# disponibilité affichée aux autres : nom de l'option -> valeur REST
SHOW_AS = {"free": "Free", "tentative": "Tentative", "busy": "Busy",
           "oof": "Oof", "elsewhere": "WorkingElsewhere"}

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


def addr(recipient) -> dict:
    return (recipient or {}).get("EmailAddress") or {}


def _names(recipients) -> str:
    return "; ".join(r for r in (addr(x).get("Name") or addr(x).get("Address")
                                 for x in recipients or []) if r)


def visible_attachments(message: dict) -> list[str]:
    return [a.get("Name") or "" for a in message.get("Attachments") or []
            if not a.get("IsInline") and a.get("Name")]


def mail_to_dict(m: dict) -> dict:
    sender = addr(m.get("From") or m.get("Sender"))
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


def event_times(event: dict) -> tuple[dt.datetime | None, dt.datetime | None]:
    """Début et fin en heure locale ; « journée entière » : dates non décalées."""
    convert = parse_wall if event.get("IsAllDay") else parse_utc
    return convert(event.get("Start")), convert(event.get("End"))


def event_to_dict(e: dict) -> dict:
    start, end = event_times(e)
    return {
        "entry_id": e.get("Id") or "",
        "subject": e.get("Subject") or "(sans objet)",
        "start": start,
        "end": end,
        "location": (e.get("Location") or {}).get("DisplayName") or "",
        "organizer": addr(e.get("Organizer")).get("Name") or "",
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
