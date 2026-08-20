"""CLI « olm » — pilote Outlook classique (Windows) via COM."""

from __future__ import annotations

import datetime as dt
import functools
import json
import os
import sys

import click
import pythoncom

from . import __version__, cache
from .outlook import (
    MEETING_KINDS,
    OutlookError,
    OutlookSession,
    associated_appointment,
    build_mail_filter,
    contact_to_dict,
    forward_item,
    mail_to_dict,
    norm,
)
from .gal import search_gal

DATE_FORMATS = ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%d/%m/%Y %H:%M", "%d/%m/%Y")


# --- Options et aides communes ---


def com_guard(fn):
    """Convertit les erreurs COM / OutlookError en erreurs CLI lisibles."""

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except OutlookError as exc:
            raise click.ClickException(str(exc))
        except pythoncom.com_error as exc:
            raise click.ClickException(f"Erreur COM Outlook : {exc}")

    return wrapper


def json_option(fn):
    return click.option("--json", "as_json", is_flag=True,
                        help="Sortie au format JSON.")(fn)


def cache_option(fn):
    return click.option(
        "--cache", "cache_ttl", type=int, default=None, metavar="SECONDES",
        help="Réutilise un résultat local plus récent que SECONDES au lieu "
             "d'interroger Outlook (défaut : variable OLM_CACHE_TTL, sinon "
             "300 ; 0 force l'interrogation).")(fn)


def store_option(fn):
    return click.option("--store", "store_name", default=None, metavar="NOM",
                        help="Boîte aux lettres cible (voir « olm stores »).")(fn)


def parse_date(value, end_of_day=False):
    for fmt in DATE_FORMATS:
        try:
            parsed = dt.datetime.strptime(value, fmt)
        except ValueError:
            continue
        if "%H" not in fmt and end_of_day:
            parsed = parsed.replace(hour=23, minute=59, second=59)
        return parsed
    raise click.BadParameter(
        f"Date invalide « {value} » (formats : AAAA-MM-JJ, JJ/MM/AAAA, "
        "avec heure optionnelle HH:MM)."
    )


def emit_json(data):
    def default(value):
        if isinstance(value, (dt.datetime, dt.date)):
            return value.isoformat(sep=" ", timespec="minutes")
        return str(value)

    click.echo(json.dumps(data, ensure_ascii=False, indent=2, default=default))


def fmt_dt(value, fallback="?"):
    return value.strftime("%d/%m/%Y %H:%M") if value else fallback


def print_mail_line(index, mail):
    flag = "●" if mail["unread"] else " "
    attachments = f" ({len(mail['attachments'])} pj)" if mail["attachments"] else ""
    sender = (mail["sender"] or mail["sender_email"])[:28]
    click.echo(f"{index:>3}. {flag} {fmt_dt(mail['received'])}  "
               f"{sender:<28}  {mail['subject']}{attachments}")
    if mail["attachments"]:
        shown = ", ".join(mail["attachments"][:3])
        more = f" (+{len(mail['attachments']) - 3})" if len(mail["attachments"]) > 3 else ""
        click.echo(f"        pj : {shown}{more}")
    click.echo(f"        id {mail['entry_id']}")


def print_invitation(index, invitation):
    tag = "Teams" if invitation["teams"] else "hors Teams"
    click.echo(f"{index:>3}. [{invitation['kind']} · {tag}] "
               f"{fmt_dt(invitation['received'])}  "
               f"{invitation['organizer'][:24]:<24}  {invitation['subject']}")
    when = fmt_dt(invitation["start"], fallback="")
    where = invitation["location"]
    if when or where:
        details = "  ".join(p for p in (f"Début : {when}" if when else "",
                                        f"Lieu : {where}" if where else "") if p)
        click.echo(f"        {details}")
    click.echo(f"        id {invitation['entry_id']}")


def print_appointment(index, appointment):
    tag = "Teams" if appointment["teams"] else "     "
    start, end = appointment["start"], appointment["end"]
    if appointment["all_day"]:
        when = f"{start.strftime('%d/%m/%Y') if start else '?'} (journée)"
    else:
        end_s = end.strftime("%H:%M") if end else "?"
        when = f"{fmt_dt(start)} → {end_s}"
    recur = " ↻" if appointment["recurring"] else ""
    click.echo(f"{index:>3}. {when}  [{tag}]{recur}  {appointment['subject']}")
    details = "  ".join(p for p in (
        f"Lieu : {appointment['location']}" if appointment["location"] else "",
        f"Organisateur : {appointment['organizer']}" if appointment["organizer"] else "",
    ) if p)
    if details:
        click.echo(f"        {details}")
    click.echo(f"        id {appointment['entry_id']}")


# --- Groupe principal ---


@click.group(context_settings={"help_option_names": ["-h", "--help"]})
@click.version_option(__version__, prog_name="olm")
def cli():
    """olm — pilote Outlook classique (Windows) depuis la ligne de commande.

    Nécessite Outlook classique installé et configuré (le « nouveau Outlook »
    ne prend pas en charge COM).
    """


# --- Boîtes et dossiers ---


@cli.command()
@json_option
@com_guard
def stores(as_json):
    """Liste les boîtes aux lettres (comptes, boîtes partagées, PST)."""
    session = OutlookSession()
    default_id = session.default_store().StoreID
    data = [
        {"name": s.DisplayName, "default": s.StoreID == default_id}
        for s in session.stores()
    ]
    if as_json:
        emit_json(data)
        return
    for store in data:
        marker = "  (défaut)" if store["default"] else ""
        click.echo(f"- {store['name']}{marker}")


@cli.command()
@click.argument("path", required=False)
@store_option
@click.option("--depth", type=int, default=None,
              help="Profondeur maximale de l'arborescence.")
@json_option
@com_guard
def folders(path, store_name, depth, as_json):
    """Affiche l'arborescence des dossiers (toute la boîte, ou depuis PATH)."""
    session = OutlookSession()
    if path:
        root = session.resolve_folder(path, store_name)
        tree = session.folder_tree(root, depth)
    else:
        store = session.get_store(store_name)
        tree = session.folder_tree(store.GetRootFolder(), depth)
    if as_json:
        emit_json(tree)
        return

    def walk(node, indent=0):
        unread = f", {node['unread']} non lus" if node["unread"] else ""
        click.echo(f"{'  ' * indent}{node['name']} ({node['items']} éléments{unread})")
        for child in node["children"]:
            walk(child, indent + 1)

    walk(tree)


# --- Mails ---


@cli.group()
def mail():
    """Lister, lire, rechercher et transférer des mails."""


@mail.command("list")
@click.argument("folder", required=False, default="inbox")
@click.option("--limit", type=int, default=20, show_default=True,
              help="Nombre maximal de mails.")
@click.option("--unread", is_flag=True, help="Seulement les mails non lus.")
@store_option
@json_option
@com_guard
def mail_list(folder, limit, unread, store_name, as_json):
    """Liste les mails d'un dossier (par défaut la boîte de réception).

    FOLDER accepte un alias (inbox, sent, drafts, spam, corbeille...) ou un
    chemin comme « Boîte de réception/Projets ».
    """
    session = OutlookSession()
    target = session.resolve_folder(folder, store_name)
    mails = [mail_to_dict(m) for m in session.list_mails(target, limit, unread)]
    if as_json:
        emit_json(mails)
        return
    if not mails:
        click.echo("Aucun mail.")
        return
    for index, item in enumerate(mails, 1):
        print_mail_line(index, item)


@mail.command("read")
@click.argument("entry_id")
@click.option("--html", "as_html", is_flag=True,
              help="Afficher le corps HTML au lieu du texte brut.")
@click.option("--save-attachments", "attachments_dir", metavar="DOSSIER",
              help="Enregistre les pièces jointes dans ce dossier local.")
@json_option
@com_guard
def mail_read(entry_id, as_html, attachments_dir, as_json):
    """Affiche un mail complet à partir de son EntryID (voir « olm mail list »)."""
    session = OutlookSession()
    item = session.get_item(entry_id)
    data = mail_to_dict(item, with_body=True, html=as_html)
    saved = []
    if attachments_dir:
        os.makedirs(attachments_dir, exist_ok=True)
        for attachment in item.Attachments:
            target = os.path.abspath(os.path.join(attachments_dir, attachment.FileName))
            attachment.SaveAsFile(target)
            saved.append(target)
        data["saved_attachments"] = saved
    if as_json:
        emit_json(data)
        return
    click.echo(f"De      : {data['sender']} <{data['sender_email']}>")
    click.echo(f"À       : {data['to']}")
    if data["cc"]:
        click.echo(f"Cc      : {data['cc']}")
    click.echo(f"Date    : {fmt_dt(data['received'])}")
    click.echo(f"Objet   : {data['subject']}")
    if data["attachments"]:
        click.echo(f"PJ      : {', '.join(data['attachments'])}")
    click.echo("-" * 60)
    click.echo(data["body"])
    for path in saved:
        click.echo(f"Pièce jointe enregistrée : {path}")


@mail.command("search")
@click.argument("query", required=False)
@click.option("--subject-only", "-s", is_flag=True,
              help="Rechercher uniquement dans le titre (objet) des mails.")
@click.option("--sender", metavar="TEXTE",
              help="Filtrer par expéditeur (nom ou adresse).")
@click.option("--since", metavar="DATE", help="Mails reçus depuis cette date.")
@click.option("--until", metavar="DATE", help="Mails reçus jusqu'à cette date.")
@click.option("--has-attachments", is_flag=True,
              help="Seulement les mails avec pièce(s) jointe(s).")
@click.option("--attachment-name", metavar="TEXTE",
              help="Filtrer sur le nom des pièces jointes "
                   "(implique --has-attachments).")
@click.option("--folder", default="inbox", show_default=True,
              help="Dossier dans lequel chercher.")
@click.option("--limit", type=int, default=50, show_default=True)
@store_option
@json_option
@com_guard
def mail_search(query, subject_only, sender, since, until, has_attachments,
                attachment_name, folder, limit, store_name, as_json):
    """Recherche des mails (objet + corps + expéditeur, ou titre seul avec -s).

    Exemples :

        olm mail search "facture"

        olm mail search "réunion budget" --subject-only --since 2026-08-01

        olm mail search --attachment-name .pdf --since 2026-08-01
    """
    if attachment_name:
        has_attachments = True
    if not query and not sender and not since and not until \
            and not has_attachments:
        raise click.UsageError(
            "Indiquez un texte à chercher ou au moins un filtre "
            "(--sender, --since, --until, --has-attachments, --attachment-name)."
        )
    session = OutlookSession()
    target = session.resolve_folder(folder, store_name)
    dasl = build_mail_filter(
        query=query,
        subject_only=subject_only,
        sender=sender,
        since=parse_date(since) if since else None,
        until=parse_date(until, end_of_day=True) if until else None,
        has_attachments=has_attachments,
    )
    needle = norm(attachment_name) if attachment_name else None
    mails = []
    for item in session.search_mails(target, dasl, None):
        data = mail_to_dict(item)
        # Le filtre DASL inclut les pièces jointes cachées (images de
        # signature) : on confirme côté Python sur les pièces visibles.
        if has_attachments and not data["attachments"]:
            continue
        if needle and not any(needle in norm(n) for n in data["attachments"]):
            continue
        mails.append(data)
        if limit and len(mails) >= limit:
            break
    if as_json:
        emit_json(mails)
        return
    if not mails:
        click.echo("Aucun résultat.")
        return
    for index, item in enumerate(mails, 1):
        print_mail_line(index, item)


@mail.command("forward")
@click.argument("entry_id")
@click.option("--to", "recipients", multiple=True, required=True, metavar="ADRESSE",
              help="Destinataire (répéter l'option pour plusieurs).")
@click.option("--message", default=None,
              help="Note ajoutée en tête du mail transféré.")
@click.option("--send", is_flag=True,
              help="Envoyer immédiatement (sinon un brouillon s'ouvre dans Outlook).")
@json_option
@com_guard
def mail_forward(entry_id, recipients, message, send, as_json):
    """Transfère un mail identifié par son EntryID."""
    session = OutlookSession()
    item = session.get_item(entry_id)
    result = forward_item(item, recipients, message, send)
    if as_json:
        emit_json(result)
        return
    click.echo(f"Transfert « {result['subject']} » → {', '.join(result['to'])} : "
               f"{result['action']}.")


def print_contact(index, contact):
    if contact["type"] == "liste de distribution":
        click.echo(f"{index:>3}. {contact['name']} "
                   f"(liste de distribution, {contact['members']} membres)")
        click.echo(f"        id {contact['entry_id']}")
        return
    header = contact["name"]
    extra = " — ".join(p for p in (contact["company"], contact["job_title"]) if p)
    if extra:
        header += f" — {extra}"
    click.echo(f"{index:>3}. {header}")
    details = "  ".join(p for p in (
        f"email : {', '.join(contact['emails'])}" if contact["emails"] else "",
        f"tél : {contact['phone']}" if contact["phone"] else "",
        f"mobile : {contact['mobile']}" if contact["mobile"] else "",
    ) if p)
    if details:
        click.echo(f"        {details}")
    click.echo(f"        id {contact['entry_id']}")


def print_gal_entry(index, entry):
    header = entry["name"]
    if entry["type"] != "personne":
        header += f" [{entry['type']}]"
    click.echo(f"{index:>3}. {header}")
    details = "  ".join(p for p in (
        f"email : {entry['smtp']}" if entry["smtp"] else "",
        f"tél : {entry['phone']}" if entry["phone"] else "",
    ) if p)
    if details:
        click.echo(f"        {details}")


# --- Contacts ---


@cli.group()
def contacts():
    """Lister et rechercher les contacts, résoudre un nom dans l'annuaire."""


@contacts.command("list")
@click.argument("folder", required=False, default="contacts")
@click.option("--limit", type=int, default=50, show_default=True)
@store_option
@json_option
@com_guard
def contacts_list(folder, limit, store_name, as_json):
    """Liste les contacts du dossier Contacts (ou d'un sous-dossier)."""
    session = OutlookSession()
    target = session.resolve_folder(folder, store_name)
    results = [contact_to_dict(c) for c in session.list_contacts(target, limit)]
    if as_json:
        emit_json(results)
        return
    if not results:
        click.echo("Aucun contact.")
        return
    for index, contact in enumerate(results, 1):
        print_contact(index, contact)


@contacts.command("search")
@click.argument("query")
@click.option("--gal", "use_gal", is_flag=True,
              help="Chercher dans l'annuaire d'entreprise (GAL) comme la "
                   "saisie semi-automatique d'Outlook.")
@click.option("--folder", default="contacts", show_default=True,
              help="Dossier de contacts dans lequel chercher (sans --gal).")
@click.option("--limit", type=int, default=50, show_default=True)
@store_option
@json_option
@com_guard
def contacts_search(query, use_gal, folder, limit, store_name, as_json):
    """Recherche dans les contacts (nom, adresses email, société).

    Avec --gal, la recherche interroge l'annuaire d'entreprise et renvoie
    toutes les correspondances, comme quand on commence à taper un nom dans
    le champ À d'Outlook.

    Exemples :

        olm contacts search dupont

        olm contacts search marie --gal

        olm contacts search "@exemple.com"
    """
    if use_gal:
        results = search_gal(query, limit)
        if as_json:
            emit_json(results)
            return
        if not results:
            click.echo("Aucune correspondance dans l'annuaire.")
            return
        for index, entry in enumerate(results, 1):
            print_gal_entry(index, entry)
        return
    session = OutlookSession()
    target = session.resolve_folder(folder, store_name)
    results = [contact_to_dict(c)
               for c in session.search_contacts(target, query, limit)]
    if as_json:
        emit_json(results)
        return
    if not results:
        click.echo("Aucun contact trouvé.")
        return
    for index, contact in enumerate(results, 1):
        print_contact(index, contact)


@contacts.command("resolve")
@click.argument("name")
@json_option
@com_guard
def contacts_resolve(name, as_json):
    """Résout un nom dans l'annuaire complet (contacts + GAL Exchange).

    Exemple : olm contacts resolve "jean dupont"
    """
    session = OutlookSession()
    data = session.resolve_recipient(name)
    if as_json:
        emit_json(data)
        return
    click.echo(f"Nom     : {data['name']}")
    if data.get("smtp"):
        click.echo(f"Email   : {data['smtp']}")
    for label, key in (("Société", "company"), ("Fonction", "job_title"),
                       ("Service", "department"), ("Tél", "phone"),
                       ("Mobile", "mobile")):
        if data.get(key):
            click.echo(f"{label:<8}: {data[key]}")


# --- Invitations de réunion ---


@cli.command()
@click.argument("folder", required=False, default="inbox")
@click.option("--teams/--non-teams", "teams", default=None,
              help="Ne garder que les invitations Teams, ou que les autres.")
@click.option("--limit", type=int, default=50, show_default=True)
@store_option
@cache_option
@json_option
@com_guard
def invitations(folder, teams, limit, store_name, cache_ttl, as_json):
    """Liste les invitations de réunion (demandes, annulations, réponses).

    Par défaut toutes les invitations de la boîte de réception ; utilisez
    --teams ou --non-teams pour filtrer.
    """
    ttl = cache_ttl if cache_ttl is not None else cache.default_ttl()
    key = ("invitations", store_name or "", folder, teams, limit)
    results = cache.get(key, ttl, ("received", "start", "end"))
    if results is None:
        session = OutlookSession()
        target = session.resolve_folder(folder, store_name)
        results = session.list_invitations(target, teams, limit)
        if ttl > 0:
            cache.put(key, results, ("received", "start", "end"))
    if as_json:
        emit_json(results)
        return
    if not results:
        click.echo("Aucune invitation trouvée.")
        return
    for index, invitation in enumerate(results, 1):
        print_invitation(index, invitation)


# --- Calendrier ---


@cli.group()
def calendar():
    """Lister et transférer des rendez-vous du calendrier."""


@calendar.command("list")
@click.option("--from", "date_from", metavar="DATE",
              help="Début de la plage (défaut : aujourd'hui).")
@click.option("--to", "date_to", metavar="DATE",
              help="Fin de la plage (défaut : dans 7 jours).")
@click.option("--teams/--non-teams", "teams", default=None,
              help="Ne garder que les réunions Teams, ou que les autres.")
@store_option
@cache_option
@json_option
@com_guard
def calendar_list(date_from, date_to, teams, store_name, cache_ttl, as_json):
    """Liste les rendez-vous dans une plage de dates (récurrences développées).

    Exemple : olm calendar list --from 2026-08-19 --to 2026-08-31

    Sans filtre, le champ teams est une heuristique fondée sur le lieu de la
    réunion ; avec --teams / --non-teams, le corps des éléments indécis est
    lu pour une détection complète.
    """
    start = parse_date(date_from) if date_from else \
        dt.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    end = parse_date(date_to, end_of_day=True) if date_to else \
        start + dt.timedelta(days=7, hours=23, minutes=59)
    if end <= start:
        raise click.UsageError("--to doit être postérieur à --from.")
    ttl = cache_ttl if cache_ttl is not None else cache.default_ttl()
    key = ("calendar", store_name or "", start.isoformat(), end.isoformat(),
           teams)
    appointments = cache.get(key, ttl, ("start", "end"))
    if appointments is None:
        session = OutlookSession()
        folder = session.resolve_folder("calendar", store_name)
        appointments = session.appointments_between(folder, start, end)
        if teams is not None:
            session.refine_teams(appointments)
            appointments = [a for a in appointments if a["teams"] is teams]
        if ttl > 0:
            cache.put(key, appointments, ("start", "end"))
    if as_json:
        emit_json(appointments)
        return
    if not appointments:
        click.echo(f"Aucun rendez-vous entre {fmt_dt(start)} et {fmt_dt(end)}.")
        return
    click.echo(f"Rendez-vous du {fmt_dt(start)} au {fmt_dt(end)} :")
    for index, appointment in enumerate(appointments, 1):
        print_appointment(index, appointment)


@calendar.command("forward")
@click.argument("entry_id")
@click.option("--to", "recipients", multiple=True, required=True, metavar="ADRESSE",
              help="Destinataire (répéter l'option pour plusieurs).")
@click.option("--message", default=None, help="Note ajoutée au transfert.")
@click.option("--send", is_flag=True,
              help="Envoyer immédiatement (sinon un brouillon s'ouvre dans Outlook).")
@json_option
@com_guard
def calendar_forward(entry_id, recipients, message, send, as_json):
    """Transfère un rendez-vous (ou une invitation) identifié par son EntryID."""
    session = OutlookSession()
    item = session.get_item(entry_id)
    if getattr(item, "Class", None) in MEETING_KINDS:
        appointment = associated_appointment(item)
        if appointment is not None:
            item = appointment
    result = forward_item(item, recipients, message, send)
    if as_json:
        emit_json(result)
        return
    click.echo(f"Transfert « {result['subject']} » → {', '.join(result['to'])} : "
               f"{result['action']}.")


def main():
    if sys.stdout and hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(errors="replace")
        except Exception:
            pass
    cli()


if __name__ == "__main__":
    main()
