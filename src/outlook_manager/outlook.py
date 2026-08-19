"""Couche d'accès à Outlook classique (Windows) via COM — Outlook Object Model."""

from __future__ import annotations

import datetime as dt
import html as _html
import re
import unicodedata

import pythoncom
import pywintypes
import win32com.client


class OutlookError(RuntimeError):
    """Erreur fonctionnelle levée par la couche Outlook."""


# --- Constantes du modèle objet Outlook (OlObjectClass / OlDefaultFolders) ---

OL_MAIL = 43
OL_APPOINTMENT = 26
OL_CONTACT = 40
OL_DISTRIBUTION_LIST = 69

MEETING_KINDS = {
    53: "demande",
    54: "annulation",
    55: "réponse (refus)",
    56: "réponse (acceptation)",
    57: "réponse (provisoire)",
}

# Alias de dossiers connus -> constante OlDefaultFolders
DEFAULT_FOLDERS = {
    "inbox": 6,
    "reception": 6,
    "boite de reception": 6,
    "sent": 5,
    "envoyes": 5,
    "elements envoyes": 5,
    "drafts": 16,
    "brouillons": 16,
    "deleted": 3,
    "corbeille": 3,
    "elements supprimes": 3,
    "outbox": 4,
    "junk": 23,
    "spam": 23,
    "indesirables": 23,
    "calendar": 9,
    "calendrier": 9,
    "contacts": 10,
    "tasks": 13,
    "taches": 13,
}

TEAMS_RE = re.compile(
    r"teams\.microsoft\.com/l/meetup-join"
    r"|teams\.live\.com/meet"
    r"|r[ée]union\s+microsoft\s+teams"
    r"|microsoft\s+teams\s+meeting",
    re.IGNORECASE,
)

DASL_SUBJECT = "urn:schemas:httpmail:subject"
DASL_BODY = "urn:schemas:httpmail:textdescription"
DASL_FROM_NAME = "urn:schemas:httpmail:fromname"
DASL_FROM_EMAIL = "urn:schemas:httpmail:fromemail"
DASL_RECEIVED = "urn:schemas:httpmail:datereceived"
DASL_HAS_ATTACHMENT = "urn:schemas:httpmail:hasattachment"
DASL_MESSAGE_CLASS = "http://schemas.microsoft.com/mapi/proptag/0x001A001F"
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"

CALENDAR_SWEEP_COLUMNS = ("Start", "End", "Subject", "Location")

DASL_CONTACT_FIELDS = (
    "urn:schemas:contacts:cn",        # nom complet
    "urn:schemas:contacts:fileas",    # nom de classement
    "urn:schemas:contacts:email1",
    "urn:schemas:contacts:email2",
    "urn:schemas:contacts:email3",
    "urn:schemas:contacts:o",         # société
)


def norm(text: str) -> str:
    """Normalise pour comparaison : minuscules, sans accents, espaces réduits."""
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    return " ".join(text.lower().split())


def to_datetime(value):
    """Convertit une date COM (pywintypes) en datetime naïf local, ou None."""
    if value is None:
        return None
    try:
        return dt.datetime(
            value.year, value.month, value.day,
            value.hour, value.minute, value.second,
        )
    except (AttributeError, ValueError):
        return None


def _minute(value):
    """Tronque un datetime à la minute (clé de jointure stable)."""
    return value.replace(second=0, microsecond=0) if value else None


def _list_separator():
    """Séparateur de liste Windows (« ; » sur les systèmes français) —
    SetColumns le suit au lieu de la virgule documentée."""
    try:
        import win32api

        LOCALE_USER_DEFAULT, LOCALE_SLIST = 0x0400, 0x000C
        return win32api.GetLocaleInfo(LOCALE_USER_DEFAULT, LOCALE_SLIST) or ","
    except Exception:
        return ","


def fmt_jet(d: dt.datetime) -> str:
    """Formate une date pour un filtre Jet ([Start] >= '...') selon la locale Windows."""
    try:
        import win32api

        t = pywintypes.Time(d)
        LOCALE_USER_DEFAULT, DATE_SHORTDATE, TIME_NOSECONDS = 0x0400, 0x1, 0x2
        date_s = win32api.GetDateFormat(LOCALE_USER_DEFAULT, DATE_SHORTDATE, t)
        time_s = win32api.GetTimeFormat(LOCALE_USER_DEFAULT, TIME_NOSECONDS, t)
        return f"{date_s} {time_s}"
    except Exception:
        return d.strftime("%d/%m/%Y %H:%M")


def dasl_date(d: dt.datetime) -> str:
    """Formate une date pour un filtre DASL (les comparaisons se font en UTC)."""
    utc = d.astimezone(dt.timezone.utc)
    return utc.strftime("%Y/%m/%d %H:%M")


def _dasl_escape(value: str) -> str:
    return value.replace("'", "''")


def build_mail_filter(query=None, subject_only=False, sender=None,
                      since=None, until=None, has_attachments=False) -> str:
    """Construit un filtre DASL (@SQL=...) pour Items.Restrict."""
    clauses = []
    if has_attachments:
        clauses.append(f'"{DASL_HAS_ATTACHMENT}" = 1')
    if query:
        q = _dasl_escape(query)
        if subject_only:
            clauses.append(f'"{DASL_SUBJECT}" LIKE \'%{q}%\'')
        else:
            fields = (DASL_SUBJECT, DASL_BODY, DASL_FROM_NAME, DASL_FROM_EMAIL)
            ors = " OR ".join(f'"{f}" LIKE \'%{q}%\'' for f in fields)
            clauses.append(f"({ors})")
    if sender:
        s = _dasl_escape(sender)
        clauses.append(
            f'("{DASL_FROM_NAME}" LIKE \'%{s}%\' OR "{DASL_FROM_EMAIL}" LIKE \'%{s}%\')'
        )
    if since:
        clauses.append(f'"{DASL_RECEIVED}" >= \'{dasl_date(since)}\'')
    if until:
        clauses.append(f'"{DASL_RECEIVED}" <= \'{dasl_date(until)}\'')
    if not clauses:
        raise OutlookError("Aucun critère de recherche fourni.")
    return "@SQL=" + " AND ".join(clauses)


def build_contact_filter(query: str) -> str:
    """Filtre DASL sur nom, adresses email et société d'un contact."""
    q = _dasl_escape(query)
    ors = " OR ".join(f'"{f}" LIKE \'%{q}%\'' for f in DASL_CONTACT_FIELDS)
    return f"@SQL=({ors})"


class OutlookSession:
    """Connexion à Outlook classique via COM."""

    def __init__(self):
        try:
            self.app = win32com.client.Dispatch("Outlook.Application")
            self.ns = self.app.GetNamespace("MAPI")
        except pythoncom.com_error as exc:
            raise OutlookError(
                "Impossible de se connecter à Outlook via COM. Vérifiez qu'Outlook "
                "classique (et non le « nouveau Outlook ») est installé et configuré. "
                f"Détail : {exc}"
            ) from exc

    # --- Magasins (boîtes aux lettres / fichiers PST) ---

    def stores(self):
        return list(self.ns.Stores)

    def default_store(self):
        return self.ns.DefaultStore

    def get_store(self, name=None):
        """Retourne le magasin par défaut, ou celui dont le nom contient `name`."""
        if not name:
            return self.default_store()
        wanted = norm(name)
        candidates = self.stores()
        for store in candidates:
            if norm(store.DisplayName) == wanted:
                return store
        for store in candidates:
            if wanted in norm(store.DisplayName):
                return store
        names = ", ".join(s.DisplayName for s in candidates)
        raise OutlookError(
            f"Aucune boîte ne correspond à « {name} ». Boîtes disponibles : {names}"
        )

    # --- Dossiers ---

    def resolve_folder(self, path=None, store_name=None, default="inbox"):
        """Résout un dossier depuis un alias (inbox, calendrier...) ou un chemin
        (« Boîte de réception/Projets »)."""
        store = self.get_store(store_name)
        segments = [s for s in re.split(r"[/\\]", path or default) if s]
        first = norm(segments[0])
        if first in DEFAULT_FOLDERS:
            try:
                current = store.GetDefaultFolder(DEFAULT_FOLDERS[first])
            except pythoncom.com_error as exc:
                raise OutlookError(
                    f"Dossier « {segments[0]} » indisponible dans la boîte "
                    f"« {store.DisplayName} »."
                ) from exc
            segments = segments[1:]
        else:
            current = store.GetRootFolder()
        for segment in segments:
            current = self._child_folder(current, segment)
        return current

    def _child_folder(self, folder, name):
        wanted = norm(name)
        children = list(folder.Folders)
        for child in children:
            if norm(child.Name) == wanted:
                return child
        for child in children:
            if wanted in norm(child.Name):
                return child
        names = ", ".join(c.Name for c in children) or "(aucun sous-dossier)"
        raise OutlookError(
            f"Sous-dossier « {name} » introuvable dans « {folder.Name} ». "
            f"Disponibles : {names}"
        )

    def folder_tree(self, folder, depth=None, _path=""):
        """Retourne l'arborescence d'un dossier sous forme de dict imbriqué."""
        path = f"{_path}/{folder.Name}" if _path else folder.Name
        node = {
            "name": folder.Name,
            "path": path,
            "items": _safe(lambda: folder.Items.Count, 0),
            "unread": _safe(lambda: folder.UnReadItemCount, 0),
            "children": [],
        }
        if depth is None or depth > 1:
            next_depth = None if depth is None else depth - 1
            for child in folder.Folders:
                node["children"].append(self.folder_tree(child, next_depth, path))
        return node

    # --- Accès par EntryID ---

    def get_item(self, entry_id):
        try:
            return self.ns.GetItemFromID(entry_id)
        except pythoncom.com_error:
            pass
        for store in self.stores():
            try:
                return self.ns.GetItemFromID(entry_id, store.StoreID)
            except pythoncom.com_error:
                continue
        raise OutlookError(
            "Aucun élément ne correspond à cet EntryID (élément supprimé, déplacé, "
            "ou identifiant tronqué)."
        )

    # --- Mails ---

    def list_mails(self, folder, limit=20, unread_only=False):
        items = folder.Items
        if unread_only:
            items = items.Restrict("[UnRead] = True")
        items.Sort("[ReceivedTime]", True)
        return _iter_items(items, limit)

    def search_mails(self, folder, dasl_filter, limit=50):
        items = folder.Items.Restrict(dasl_filter)
        items.Sort("[ReceivedTime]", True)
        return _iter_items(items, limit)

    # --- Invitations de réunion (demandes, annulations, réponses) ---

    def list_invitations(self, folder, teams=None, limit=50):
        """Invitations du dossier ; teams=True (Teams seulement), False (hors Teams),
        None (toutes). Sans filtre, la détection Teams se fonde sur le lieu
        seulement ; avec filtre, le corps est lu pour les cas indécis."""
        dasl = f'@SQL="{DASL_MESSAGE_CLASS}" LIKE \'IPM.Schedule.Meeting%\''
        items = folder.Items.Restrict(dasl)
        items.Sort("[ReceivedTime]", True)
        results = []
        for item in _iter_items(items, None):
            info = meeting_to_dict(item, check_body=teams is not None)
            if teams is not None and info["teams"] is not teams:
                continue
            results.append(info)
            if limit and len(results) >= limit:
                break
        return results

    # --- Contacts ---

    def list_contacts(self, folder, limit=50):
        items = folder.Items
        _safe(lambda: items.Sort("[FileAs]"))
        return _iter_items(items, limit)

    def search_contacts(self, folder, query, limit=50):
        items = folder.Items.Restrict(build_contact_filter(query))
        _safe(lambda: items.Sort("[FileAs]"))
        return _iter_items(items, limit)

    def resolve_recipient(self, text):
        """Résout un nom ou une adresse dans l'annuaire complet (contacts
        personnels + liste d'adresses globale Exchange)."""
        recipient = self.ns.CreateRecipient(text)
        recipient.Resolve()
        if not recipient.Resolved:
            raise OutlookError(
                f"« {text} » est introuvable ou ambigu dans l'annuaire. "
                "Précisez le nom (prénom + nom) ou l'adresse complète."
            )
        entry = recipient.AddressEntry
        data = {
            "name": _safe(lambda: entry.Name, "") or "",
            "address": _safe(lambda: entry.Address, "") or "",
            "smtp": "",
        }
        if _safe(lambda: entry.Type, "") == "EX":
            user = _safe(lambda: entry.GetExchangeUser())
            if user:
                data.update({
                    "smtp": _safe(lambda: user.PrimarySmtpAddress, "") or "",
                    "company": _safe(lambda: user.CompanyName, "") or "",
                    "job_title": _safe(lambda: user.JobTitle, "") or "",
                    "department": _safe(lambda: user.Department, "") or "",
                    "phone": _safe(lambda: user.BusinessTelephoneNumber, "") or "",
                    "mobile": _safe(lambda: user.MobileTelephoneNumber, "") or "",
                })
        else:
            data["smtp"] = data["address"]
        return data

    # --- Calendrier ---

    def appointments_between(self, folder, start, end, max_items=5000):
        """Rendez-vous entre deux dates (récurrences développées), en dicts.

        Optimisé pour les grandes plages : chaque occurrence n'est lue que
        sur 4 colonnes mises en cache (Start, End, Subject, Location), et le
        reste (entry_id, organisateur, journée entière, récurrence) provient
        d'une Table lue en masse, jointe par objet — avec lecture directe de
        l'élément en repli sur toute ambiguïté. Le champ teams est ici une
        heuristique fondée sur le lieu (le corps n'est jamais lu ; voir
        refine_teams pour la vérification complète).
        """
        jet = f"[Start] >= '{fmt_jet(start)}' AND [Start] <= '{fmt_jet(end)}'"
        masters, singles, masters_by_id = self._calendar_rows(folder, jet)
        results = []
        for item, occ in self._sweep_occurrences(folder, jet, max_items):
            subject_key = norm(occ["subject"])
            row = singles.get((subject_key, _minute(occ["start"])))
            if row is None:
                candidates = masters.get(subject_key)
                if candidates and len(candidates) == 1:
                    row = candidates[0]
            if row is None:
                # Sujet ambigu (plusieurs séries homonymes actives) ou
                # occurrence renommée : l'EntryID de l'occurrence est celui
                # de sa série — une seule lecture suffit à retrouver la
                # bonne ligne, sans risque de confusion entre homonymes.
                entry_id = _safe(lambda: item.EntryID, "") or ""
                row = masters_by_id.get(entry_id)
                if row is None:
                    row = {
                        "entry_id": entry_id,
                        "organizer": _safe(lambda: item.Organizer, "") or "",
                        "all_day": bool(_safe(lambda: item.AllDayEvent, False)),
                        "recurring": bool(_safe(lambda: item.IsRecurring, False)),
                    }
            location = occ["location"] or ""
            results.append({
                "entry_id": row["entry_id"],
                "subject": occ["subject"] or "(sans objet)",
                "start": occ["start"],
                "end": occ["end"],
                "location": location,
                "organizer": row["organizer"],
                "all_day": row["all_day"],
                "recurring": row["recurring"],
                "teams": bool(TEAMS_RE.search(location)),
            })
        return results

    def _fast_rows(self, restricted, columns, max_items, extra=()):
        """Itère (item COM, dict {colonne: valeur}) sur une collection
        restreinte : colonnes mises en cache (SetColumns) et dispids résolus
        une seule fois — chaque GetNext renvoie un proxy neuf dont le cache
        de noms est vide, d'où un aller-retour COM évité par lecture.
        Les propriétés `extra` (non cacheables, ex. EntryID) sont lues en
        plus — dans ce cas le cache est désactivé pour toute la passe, car
        avec SetColumns actif les propriétés hors colonnes reviennent
        vides."""
        if not extra:
            separators = [_list_separator(), ";", ","]
            for separator in dict.fromkeys(separators):
                try:
                    restricted.SetColumns(separator.join(columns))
                    break
                except pythoncom.com_error:
                    continue
        item = restricted.GetFirst()
        if item is None:
            return
        names = tuple(columns) + tuple(extra)
        try:
            dispids = {name: item._oleobj_.GetIDsOfNames(0, name)
                       for name in names}
        except pythoncom.com_error:
            dispids = None
        get = pythoncom.DISPATCH_PROPERTYGET
        count = 0
        while item is not None and count < max_items:
            row = {}
            try:
                if dispids is None:
                    raise TypeError
                ob = item._oleobj_
                for name in names:
                    row[name] = ob.Invoke(dispids[name], 0, get, True)
            except (pythoncom.com_error, TypeError):
                for name in names:
                    row[name] = _safe(lambda: getattr(item, name))
            yield item, row
            count += 1
            item = restricted.GetNext()

    def _calendar_rows(self, folder, jet):
        """Séries récurrentes (toutes) et éléments simples de la fenêtre,
        avec leurs vrais EntryID : dicts indexés par sujet normalisé, plus
        un index des séries par EntryID pour lever les homonymies."""
        masters, singles, masters_by_id = {}, {}, {}
        recurring = folder.Items.Restrict("[IsRecurring] = True")
        for _item, values in self._fast_rows(
                recurring, ("Subject", "Organizer", "AllDayEvent"),
                2000, extra=("EntryID",)):
            row = {
                "entry_id": values["EntryID"] or "",
                "organizer": values["Organizer"] or "",
                "all_day": bool(values["AllDayEvent"]),
                "recurring": True,
            }
            masters.setdefault(norm(values["Subject"] or ""), []).append(row)
            if row["entry_id"]:
                masters_by_id[row["entry_id"]] = row
        # Éléments stockés de la fenêtre (sans développer les récurrences) :
        # les simples, plus les débuts de série qu'on ignore ici.
        stored = folder.Items.Restrict(jet)
        for _item, values in self._fast_rows(
                stored, ("Subject", "Organizer", "AllDayEvent", "Start",
                         "IsRecurring"), 2000, extra=("EntryID",)):
            if values["IsRecurring"]:
                continue
            row = {
                "entry_id": values["EntryID"] or "",
                "organizer": values["Organizer"] or "",
                "all_day": bool(values["AllDayEvent"]),
                "recurring": False,
            }
            key = (norm(values["Subject"] or ""),
                   _minute(to_datetime(values["Start"])))
            singles[key] = None if key in singles else row
        return masters, singles, masters_by_id

    def _sweep_occurrences(self, folder, jet, max_items):
        """Itère (item COM, dict des 4 colonnes) sur les occurrences de la
        plage, récurrences développées."""
        items = folder.Items
        items.Sort("[Start]")
        items.IncludeRecurrences = True
        restricted = items.Restrict(jet)
        for item, values in self._fast_rows(
                restricted, CALENDAR_SWEEP_COLUMNS, max_items):
            yield item, {
                "start": to_datetime(values["Start"]),
                "end": to_datetime(values["End"]),
                "subject": values["Subject"] or "",
                "location": values["Location"] or "",
            }

    def refine_teams(self, appointments):
        """Complète la détection Teams en lisant le corps des éléments dont
        le lieu n'a pas suffi à décider (une seule lecture par EntryID)."""
        cache = {}
        for appointment in appointments:
            if appointment["teams"] or not appointment["entry_id"]:
                continue
            entry_id = appointment["entry_id"]
            if entry_id not in cache:
                try:
                    cache[entry_id] = is_teams(self.get_item(entry_id))
                except OutlookError:
                    cache[entry_id] = False
            appointment["teams"] = cache[entry_id]


# --- Fonctions utilitaires sur les éléments ---


def _iter_items(items, limit):
    item = items.GetFirst()
    count = 0
    while item is not None and (limit is None or count < limit):
        yield item
        count += 1
        item = items.GetNext()


def _safe(fn, default=None):
    try:
        return fn()
    except (pythoncom.com_error, AttributeError):
        return default


def sender_smtp(item):
    """Adresse SMTP de l'expéditeur (résout les adresses Exchange « EX »)."""
    try:
        if getattr(item, "SenderEmailType", "") == "EX":
            exchange_user = item.Sender.GetExchangeUser()
            if exchange_user:
                return exchange_user.PrimarySmtpAddress
        return getattr(item, "SenderEmailAddress", "") or ""
    except (pythoncom.com_error, AttributeError):
        return ""


def item_type(item):
    klass = _safe(lambda: item.Class)
    if klass == OL_MAIL:
        return "mail"
    if klass in MEETING_KINDS:
        return f"invitation ({MEETING_KINDS[klass]})"
    if klass == OL_APPOINTMENT:
        return "rendez-vous"
    return _safe(lambda: item.MessageClass, "inconnu")


def attachment_names(item):
    """Noms des pièces jointes visibles (ignore les images incrustées, par
    exemple celles des signatures, marquées « cachées » par Outlook)."""
    names = []
    try:
        for attachment in item.Attachments:
            hidden = _safe(
                lambda: attachment.PropertyAccessor.GetProperty(PR_ATTACHMENT_HIDDEN),
                False,
            )
            if hidden:
                continue
            name = _safe(lambda: attachment.FileName) or \
                _safe(lambda: attachment.DisplayName)
            if name:
                names.append(name)
    except (pythoncom.com_error, AttributeError):
        pass
    return names


def is_teams(*items):
    """Vrai si l'un des éléments contient un lien / une mention de réunion Teams."""
    for item in items:
        if item is None:
            continue
        for attr in ("Location", "Body"):
            text = _safe(lambda: getattr(item, attr), "") or ""
            if TEAMS_RE.search(text):
                return True
    return False


def associated_appointment(meeting_item):
    """Rendez-vous associé à une invitation (sans l'ajouter au calendrier)."""
    return _safe(lambda: meeting_item.GetAssociatedAppointment(False))


def mail_to_dict(item, with_body=False, html=False):
    attachments = attachment_names(item)
    data = {
        "entry_id": _safe(lambda: item.EntryID, ""),
        "type": item_type(item),
        "subject": _safe(lambda: item.Subject, "") or "(sans objet)",
        "sender": _safe(lambda: item.SenderName, "") or "",
        "sender_email": sender_smtp(item),
        "to": _safe(lambda: item.To, "") or "",
        "cc": _safe(lambda: item.CC, "") or "",
        "received": to_datetime(_safe(lambda: item.ReceivedTime)),
        "unread": bool(_safe(lambda: item.UnRead, False)),
        "attachments": attachments,
    }
    if with_body:
        body_attr = "HTMLBody" if html else "Body"
        data["body"] = _safe(lambda: getattr(item, body_attr), "") or ""
    return data


def meeting_to_dict(item, check_body=False):
    """Dict d'une invitation. Par défaut la détection Teams se fonde sur le
    lieu seulement (lire le corps de chaque élément est la lecture COM la
    plus coûteuse) ; check_body=True complète via le corps si le lieu n'a
    pas suffi à décider."""
    appointment = associated_appointment(item)
    location = (_safe(lambda: appointment.Location, "") if appointment else "") or ""
    teams = bool(TEAMS_RE.search(location))
    if not teams and check_body:
        teams = is_teams(item, appointment)
    klass = _safe(lambda: item.Class)
    return {
        "entry_id": _safe(lambda: item.EntryID, ""),
        "kind": MEETING_KINDS.get(klass, "réunion"),
        "subject": _safe(lambda: item.Subject, "") or "(sans objet)",
        "organizer": _safe(lambda: item.SenderName, "") or "",
        "received": to_datetime(_safe(lambda: item.ReceivedTime)),
        "start": to_datetime(_safe(lambda: appointment.Start) if appointment else None),
        "end": to_datetime(_safe(lambda: appointment.End) if appointment else None),
        "location": location,
        "teams": teams,
    }


def contact_to_dict(item):
    klass = _safe(lambda: item.Class)
    if klass == OL_DISTRIBUTION_LIST:
        return {
            "entry_id": _safe(lambda: item.EntryID, ""),
            "type": "liste de distribution",
            "name": _safe(lambda: item.DLName, "") or
                    _safe(lambda: item.Subject, "") or "(sans nom)",
            "members": _safe(lambda: item.MemberCount, 0),
        }
    emails = [e for e in (
        _safe(lambda: item.Email1Address, ""),
        _safe(lambda: item.Email2Address, ""),
        _safe(lambda: item.Email3Address, ""),
    ) if e]
    return {
        "entry_id": _safe(lambda: item.EntryID, ""),
        "type": "contact",
        "name": _safe(lambda: item.FullName, "") or
                _safe(lambda: item.FileAs, "") or "(sans nom)",
        "company": _safe(lambda: item.CompanyName, "") or "",
        "job_title": _safe(lambda: item.JobTitle, "") or "",
        "emails": emails,
        "phone": _safe(lambda: item.BusinessTelephoneNumber, "") or "",
        "mobile": _safe(lambda: item.MobileTelephoneNumber, "") or "",
    }


def _forward_action(item):
    """Action « Transférer » de l'élément, cherchée par nom avec tolérance
    (le nom peut être localisé selon le profil)."""
    try:
        for action in item.Actions:
            if norm(_safe(lambda: action.Name, "")) in ("forward", "transferer"):
                return action
    except (pythoncom.com_error, AttributeError):
        pass
    return None


def _create_forward(item):
    """Crée l'ébauche de transfert d'un élément.

    MailItem et MeetingItem exposent Forward(), mais AppointmentItem
    (Class 26) ne l'a pas dans la bibliothèque de types Outlook : on passe
    alors par l'action « Forward » (équivalent du bouton Transférer de
    l'interface, qui produit une vraie demande de réunion), puis par
    ForwardAsVcal() (mail avec pièce jointe .ics) en dernier recours.
    """
    if _safe(lambda: item.Class) != OL_APPOINTMENT:
        try:
            return item.Forward()
        except (AttributeError, pythoncom.com_error):
            pass
    action = _forward_action(item)
    if action is not None:
        try:
            return action.Execute()
        except pythoncom.com_error:
            pass
    try:
        return item.ForwardAsVcal()
    except (AttributeError, pythoncom.com_error) as exc:
        raise OutlookError(
            "Impossible de transférer cet élément : ni Forward(), ni action "
            "« Transférer », ni ForwardAsVcal() ne sont disponibles."
        ) from exc


def _meeting_inspector_open(item):
    """Vrai si une fenêtre de réunion/rendez-vous est ouverte dans Outlook.

    Display() sur un nouvel élément reste bloqué tant qu'un inspecteur de
    réunion est ouvert (vérifié sur Outlook 16.0) ; dans ce cas on
    enregistre le brouillon au lieu de l'afficher.
    """
    try:
        inspectors = item.Application.Inspectors
        for index in range(inspectors.Count):
            current = inspectors.Item(index + 1).CurrentItem
            klass = _safe(lambda: current.Class)
            if klass in MEETING_KINDS or klass == OL_APPOINTMENT:
                return True
    except (pythoncom.com_error, AttributeError):
        pass
    return False


def forward_item(item, recipients, message=None, send=False):
    """Transfère un mail ou un rendez-vous. Brouillon affiché par défaut,
    envoi direct si send=True."""
    forward = _create_forward(item)
    for address in recipients:
        forward.Recipients.Add(address)
    forward.Recipients.ResolveAll()
    if message:
        try:
            if getattr(forward, "BodyFormat", 1) == 2:  # HTML
                note = _html.escape(message).replace("\n", "<br>")
                forward.HTMLBody = f"<p>{note}</p>" + (forward.HTMLBody or "")
            else:
                forward.Body = message + "\r\n\r\n" + (forward.Body or "")
        except (AttributeError, pythoncom.com_error):
            try:
                forward.Body = message + "\r\n\r\n" + (forward.Body or "")
            except (AttributeError, pythoncom.com_error):
                pass
    if send:
        forward.Send()
        action = "envoyé"
    elif _meeting_inspector_open(forward):
        forward.Save()
        action = ("brouillon enregistré dans Brouillons (une fenêtre de "
                  "réunion ouverte dans Outlook empêche l'affichage)")
    else:
        forward.Display()
        action = "brouillon ouvert dans Outlook"
    return {
        "action": action,
        "to": list(recipients),
        "subject": _safe(lambda: forward.Subject, "") or "",
    }
