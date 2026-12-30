"""CLI « olm » pour Linux — pilote Outlook via OWA (voir owa.py).

Mêmes commandes, options et sorties que la version COM (cli.py).
"""

from __future__ import annotations

import datetime as dt
import functools
import signal
import sys

import click

from . import __version__, cache, owa
from .common import (
    cache_option, emit_json, fmt_dt, json_option, parse_date, print_appointment,
    print_contact, print_gal_entry, print_invitation, print_mail_line, store_option,
)
from .owa import OwaError, OwaSession, norm


LIMIT = click.IntRange(min=1)


def owa_guard(fn):
    """Convertit les erreurs du backend (OWA, navigateur) en erreur CLI lisible."""

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except OwaError as exc:
            raise click.ClickException(str(exc))
        except owa._playwright_error() as exc:
            raise click.ClickException(f"Navigateur : {str(exc).splitlines()[0][:200]}")

    return wrapper


def session_for(store_name=None) -> OwaSession:
    session = OwaSession()
    try:
        session.check_store(store_name)
    except Exception:
        session.close()
        raise
    return session


@click.group(context_settings={"help_option_names": ["-h", "--help"]})
@click.version_option(__version__, prog_name="olm")
def cli():
    """olm — pilote Outlook depuis la ligne de commande (Linux, via OWA).

    Utilise Outlook sur le web dans un Chrome dédié (profil connecté une
    fois avec « olm browser login »). Aucun jeton n'est affiché ni stocké.
    """


# --- Navigateur dédié ---


@cli.group()
def browser():
    """Gérer le Chrome dédié qui porte la session OWA."""


@browser.command("login")
@owa_guard
def browser_login():
    """Ouvre Chrome pour se connecter à OWA (une seule fois, ou après expiration)."""
    with owa.exclusive():
        owa.browser_stop()
        if owa.cdp_alive():
            raise click.ClickException(
                f"Le port {owa.cdp_port()} est déjà utilisé par un autre programme.")
        owa.stop_on_exit(True)  # Ctrl-C pendant la connexion : Chrome est refermé
        owa.browser_start(headless=False, url=owa.OWA_URL)
        click.echo("Chrome est ouvert : connectez-vous à Outlook (MFA compris), "
                   "puis attendez l'affichage de la boîte de réception…")
        try:
            with OwaSession(autostart=False, token_timeout=600, interactive=True) as session:
                account = session.account()
        finally:
            owa.browser_stop()
            owa.stop_on_exit(False)
        click.echo(f"Connecté : {account}. Vérification du redémarrage sans fenêtre…")
        try:
            with OwaSession(token_timeout=90) as session:
                session.account()
        except OwaError as exc:
            raise click.ClickException(
                f"La session ne survit pas à un redémarrage de Chrome : {exc}")
    click.echo(f"OK : la session est enregistrée dans le profil dédié ({owa.profile_dir()}).")


@browser.command("start")
@click.option("--headed", is_flag=True, help="Avec fenêtre (par défaut : sans interface).")
@owa_guard
def browser_start(headed):
    """Démarre le Chrome dédié et le laisse tourner (commandes plus rapides)."""
    with owa.exclusive():
        started = owa.browser_start(headless=not headed,
                                    url=owa.OWA_URL if headed else "about:blank")
        if not started:
            # déjà lancé (éventuellement par une commande interrompue) : on le garde
            found = owa.own_browser()
            if found:
                owa._pid_file().write_text(f"{found[0]} manual")
    click.echo("Chrome démarré." if started else "Chrome tournait déjà.")
    click.echo(f"Port de debug : 127.0.0.1:{owa.cdp_port()} — pensez à "
               "« olm browser stop » quand vous avez fini.")


@browser.command("stop")
@owa_guard
def browser_stop():
    """Arrête le Chrome dédié (ferme le port de debug)."""
    with owa.exclusive():
        stopped = owa.browser_stop()
    click.echo("Chrome arrêté." if stopped else "Aucun Chrome lancé par olm à arrêter.")


@browser.command("status")
def browser_status():
    """Indique si le Chrome dédié tourne."""
    found = owa.own_browser()
    if found and owa.cdp_alive():
        click.echo(f"actif (port de debug 127.0.0.1:{owa.cdp_port()})")
    elif owa.cdp_alive():
        click.echo(f"arrêté — mais le port {owa.cdp_port()} est occupé par un autre programme")
    else:
        click.echo("arrêté")


# --- Boîtes et dossiers ---


@cli.command()
@json_option
@owa_guard
def stores(as_json):
    """Liste les boîtes aux lettres accessibles (la boîte principale via OWA)."""
    with OwaSession() as session:
        data = [{"name": session.account(), "default": True}]
    if as_json:
        emit_json(data)
        return
    for store in data:
        click.echo(f"- {store['name']}  (défaut)")


@cli.command()
@click.argument("path", required=False)
@store_option
@click.option("--depth", type=int, default=None, help="Profondeur maximale de l'arborescence.")
@json_option
@owa_guard
def folders(path, store_name, depth, as_json):
    """Affiche l'arborescence des dossiers (toute la boîte, ou depuis PATH)."""
    with session_for(store_name) as session:
        tree = session.folder_tree(session.resolve_folder(path) if path else None, depth)
    if as_json:
        emit_json(tree)
        return

    def walk(node, indent=0):
        unread = f", {node['unread']} non lus" if node["unread"] else ""
        click.echo(f"{'  ' * indent}{node['name']} ({node['items']} éléments{unread})")
        for child in node["children"]:
            walk(child, indent + 1)

    walk(tree)


@cli.command("mkdir")
@click.argument("names", nargs=-1, required=True)
@click.option("--in", "parent", metavar="DOSSIER", default=None,
              help="Dossier parent (alias ou chemin). Par défaut : la racine de la boîte.")
@click.option("--dry-run", is_flag=True, help="Vérifie le dossier parent sans rien créer.")
@store_option
@json_option
@owa_guard
def mkdir(names, parent, dry_run, store_name, as_json):
    """Crée un ou plusieurs dossiers.

    Chaque NOM est pris tel quel, « / » compris : le dossier parent se donne
    avec --in, pas dans le nom. Un dossier qui existe déjà est laissé en place.

    Exemples :

        olm mkdir "Projets 2026"

        olm mkdir "2026/03 Client - Audit" "2026/04 Client - Rejeu" --in "Projets 2026"
    """
    results, failed = [], 0
    with session_for(store_name) as session:
        target = session.find_folder(parent, with_name=True) if parent else {"id": "msgfolderroot", "name": ""}
        for name in names:
            row = {"name": name, "parent": target["name"], "created": False}
            if not dry_run:
                # un nom en échec n'empêche pas de créer les autres
                try:
                    row.update(session.create_folder(name, target["id"]))
                except OwaError as exc:
                    row["error"] = str(exc)
                    failed += 1
            results.append(row)
    if as_json:
        emit_json(results)
    else:
        where = f"« {target['name']} »" if target["name"] else "la racine"
        for row in results:
            if dry_run:
                click.echo(f"Serait créé dans {where} : « {row['name']} »")
            elif "error" in row:
                click.echo(f"Non créé « {row['name']} » : {row['error']}", err=True)
            elif row["created"]:
                click.echo(f"Créé dans {where} : « {row['name']} »")
            else:
                click.echo(f"Existe déjà dans {where} : « {row['name']} »")
    if failed:
        raise click.exceptions.Exit(1)


@cli.command("rmdir")
@click.argument("folders", nargs=-1, required=True)
@click.option("--dry-run", is_flag=True, help="Vérifie les dossiers sans rien retirer.")
@store_option
@json_option
@owa_guard
def rmdir(folders, dry_run, store_name, as_json):
    """Retire un ou plusieurs dossiers vides.

    Un dossier qui contient encore un mail ou un sous-dossier est refusé. Le
    dossier retiré va dans les éléments supprimés : rien n'est effacé.

    Exemple :

        olm rmdir "Projets 2026/2026/03 Client - Audit"
    """
    results, failed = [], 0
    with session_for(store_name) as session:
        for folder in folders:
            row = {"folder": folder, "removed": False}
            # un dossier en échec n'empêche pas de retirer les autres
            try:
                target = session.find_folder(folder, with_name=True)
                row["folder"] = target["name"]
                if not dry_run:
                    session.remove_empty_folder(target["id"])
                    row["removed"] = True
            except OwaError as exc:
                row["error"] = str(exc)
                failed += 1
            results.append(row)
    if as_json:
        emit_json(results)
    else:
        for row in results:
            if "error" in row:
                click.echo(f"Non retiré « {row['folder']} » : {row['error']}", err=True)
            elif dry_run:
                click.echo(f"Serait retiré s'il est vide : « {row['folder']} »")
            else:
                click.echo(f"Retiré (éléments supprimés) : « {row['folder']} »")
    if failed:
        raise click.exceptions.Exit(1)


# --- Mails ---


@cli.group()
def mail():
    """Lister, lire, rechercher et transférer des mails."""


@mail.command("list")
@click.argument("folder", required=False, default="inbox")
@click.option("--limit", type=LIMIT, default=20, show_default=True, help="Nombre maximal de mails.")
@click.option("--unread", is_flag=True, help="Seulement les mails non lus.")
@store_option
@json_option
@owa_guard
def mail_list(folder, limit, unread, store_name, as_json):
    """Liste les mails d'un dossier (par défaut la boîte de réception).

    FOLDER accepte un alias (inbox, sent, drafts, spam, corbeille...) ou un
    chemin comme « Boîte de réception/Projets ».
    """
    with session_for(store_name) as session:
        mails = session.list_mails(session.resolve_folder(folder), limit, unread)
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
@click.option("--html", "as_html", is_flag=True, help="Afficher le corps HTML au lieu du texte brut.")
@click.option("--save-attachments", "attachments_dir", metavar="DOSSIER",
              help="Enregistre les pièces jointes dans ce dossier local.")
@json_option
@owa_guard
def mail_read(entry_id, as_html, attachments_dir, as_json):
    """Affiche un mail complet à partir de son identifiant (voir « olm mail list »)."""
    with OwaSession() as session:
        data, saved = session.read_mail(entry_id, as_html, attachments_dir)
    errors = data.pop("attachment_errors", [])
    if attachments_dir:
        data["saved_attachments"] = saved
        data["attachment_errors"] = errors
    for error in errors:
        click.echo(f"Pièce jointe non enregistrée — {error}", err=True)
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
@click.option("--subject-only", "-s", is_flag=True, help="Rechercher uniquement dans le titre (objet) des mails.")
@click.option("--sender", metavar="TEXTE", help="Filtrer par expéditeur (nom ou adresse).")
@click.option("--since", metavar="DATE", help="Mails reçus depuis cette date.")
@click.option("--until", metavar="DATE", help="Mails reçus jusqu'à cette date.")
@click.option("--has-attachments", is_flag=True, help="Seulement les mails avec pièce(s) jointe(s).")
@click.option("--attachment-name", metavar="TEXTE",
              help="Filtrer sur le nom des pièces jointes (implique --has-attachments).")
@click.option("--folder", default="inbox", show_default=True, help="Dossier dans lequel chercher.")
@click.option("--limit", type=LIMIT, default=50, show_default=True)
@store_option
@json_option
@owa_guard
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
    if not query and not sender and not since and not until and not has_attachments:
        raise click.UsageError(
            "Indiquez un texte à chercher ou au moins un filtre "
            "(--sender, --since, --until, --has-attachments, --attachment-name).")
    since_dt = parse_date(since) if since else None
    until_dt = parse_date(until, end_of_day=True) if until else None
    with session_for(store_name) as session:
        mails = session.search_mails(
            session.resolve_folder(folder), query, subject_only, sender,
            since_dt, until_dt, has_attachments, attachment_name, limit)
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
              help="Destinataire : adresse, ou nom résolu dans l'annuaire "
                   "(répéter l'option pour plusieurs).")
@click.option("--message", default=None, help="Note ajoutée en tête du mail transféré.")
@click.option("--send", is_flag=True,
              help="Envoyer immédiatement (sinon un brouillon est enregistré et ouvert dans le navigateur).")
@json_option
@owa_guard
def mail_forward(entry_id, recipients, message, send, as_json):
    """Transfère un mail identifié par son identifiant."""
    with OwaSession() as session:
        result = session.forward_mail(entry_id, recipients, message, send)
    if as_json:
        emit_json(result)
        return
    click.echo(f"Transfert « {result['subject']} » → {', '.join(result['to'])} : "
               f"{result['action']}.")


@mail.command("move")
@click.argument("entry_ids", nargs=-1, required=True)
@click.option("--to", "destination", required=True, metavar="DOSSIER",
              help="Dossier de destination : alias (archive, sent, corbeille...) "
                   "ou chemin comme « Boîte de réception/Projets ».")
@click.option("--dry-run", is_flag=True, help="Vérifie le dossier sans rien déplacer.")
@store_option
@json_option
@owa_guard
def mail_move(entry_ids, destination, dry_run, store_name, as_json):
    """Déplace un ou plusieurs mails (identifiants de « olm mail list ») vers un dossier.

    Le dossier doit exister. Son nom peut être abrégé s'il n'y a pas
    d'ambiguïté (« Projets 2025 » pour « Projets 2025 🚀 »). Rien n'est
    supprimé : déplacer vers « corbeille » met le mail dans Éléments supprimés,
    d'où il se récupère. L'identifiant du mail ne change pas.

    Exemples :

        olm mail move ID1 ID2 --to "Projets 2025/Client"

        olm mail move ID --to archive --dry-run
    """
    results, failed = [], 0
    with session_for(store_name) as session:
        target = session.find_folder(destination, with_name=True)
        for entry_id in entry_ids:
            row = {"entry_id": entry_id, "subject": "", "folder": target["name"], "moved": False}
            if not dry_run:
                # un identifiant en échec n'empêche pas de déplacer les autres
                try:
                    row.update(session.move_mail(entry_id, target["id"]))
                    row["moved"] = True
                except OwaError as exc:
                    row["error"] = str(exc)
                    failed += 1
            results.append(row)
    if as_json:
        emit_json(results)
    elif dry_run:
        click.echo(f"Dossier « {target['name']} » trouvé : "
                   f"{len(entry_ids)} mail(s) seraient déplacés.")
    else:
        for row in results:
            label = row["subject"] or row["entry_id"][:20]
            if row["moved"]:
                click.echo(f"Déplacé « {label} » → {row['folder']}")
            else:
                click.echo(f"Non déplacé « {label} » : {row['error']}", err=True)
    if failed:
        raise click.exceptions.Exit(1)


# --- Contacts ---


@cli.group()
def contacts():
    """Lister et rechercher les contacts, résoudre un nom dans l'annuaire."""


@contacts.command("list")
@click.argument("folder", required=False, default="contacts")
@click.option("--limit", type=LIMIT, default=50, show_default=True)
@store_option
@json_option
@owa_guard
def contacts_list(folder, limit, store_name, as_json):
    """Liste les contacts personnels."""
    if norm(folder) != "contacts":
        raise click.ClickException("Seul le dossier Contacts principal est géré via OWA.")
    with session_for(store_name) as session:
        results = session.list_contacts(limit)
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
              help="Chercher dans l'annuaire d'entreprise et les contacts fréquents.")
@click.option("--folder", default="contacts", show_default=True,
              help="Dossier de contacts (sans --gal ; seul « contacts » est géré).")
@click.option("--limit", type=LIMIT, default=50, show_default=True)
@store_option
@json_option
@owa_guard
def contacts_search(query, use_gal, folder, limit, store_name, as_json):
    """Recherche dans les contacts (nom, adresses email, société).

    Avec --gal, la recherche interroge l'annuaire d'entreprise (et les
    correspondants fréquents, repérés par « contacts fréquents » dans le
    champ gal du JSON).

    Exemples :

        olm contacts search dupont

        olm contacts search marie --gal
    """
    with session_for(store_name) as session:
        if use_gal:
            results = session.search_directory(query, limit)
        else:
            if norm(folder) != "contacts":
                raise click.ClickException("Seul le dossier Contacts principal est géré via OWA.")
            results = session.search_contacts(query, limit)
    if as_json:
        emit_json(results)
        return
    if not results:
        click.echo("Aucune correspondance dans l'annuaire." if use_gal else "Aucun contact trouvé.")
        return
    printer = print_gal_entry if use_gal else print_contact
    for index, entry in enumerate(results, 1):
        printer(index, entry)


@contacts.command("resolve")
@click.argument("name")
@json_option
@owa_guard
def contacts_resolve(name, as_json):
    """Résout un nom dans l'annuaire (une seule personne : SMTP, service, téléphones).

    Exemple : olm contacts resolve "jean dupont"
    """
    with OwaSession() as session:
        data = session.resolve_recipient(name)
    if as_json:
        emit_json(data)
        return
    click.echo(f"Nom     : {data['name']}")
    if data.get("smtp"):
        click.echo(f"Email   : {data['smtp']}")
    for label, key in (("Société", "company"), ("Fonction", "job_title"),
                       ("Service", "department"), ("Tél", "phone"), ("Mobile", "mobile")):
        if data.get(key):
            click.echo(f"{label:<8}: {data[key]}")


# --- Invitations de réunion ---


@cli.command()
@click.argument("folder", required=False, default="inbox")
@click.option("--teams/--non-teams", "teams", default=None,
              help="Ne garder que les invitations Teams, ou que les autres.")
@click.option("--limit", type=LIMIT, default=50, show_default=True)
@store_option
@cache_option
@json_option
@owa_guard
def invitations(folder, teams, limit, store_name, cache_ttl, as_json):
    """Liste les invitations de réunion (demandes, annulations, réponses)."""
    ttl = cache_ttl if cache_ttl is not None else cache.default_ttl()
    key = ("invitations", store_name or "", folder, teams, limit)
    results = cache.get(key, ttl, ("received", "start", "end"))
    if results is None:
        with session_for(store_name) as session:
            results = session.list_invitations(session.resolve_folder(folder), teams, limit)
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
@click.option("--from", "date_from", metavar="DATE", help="Début de la plage (défaut : aujourd'hui).")
@click.option("--to", "date_to", metavar="DATE", help="Fin de la plage (défaut : dans 7 jours).")
@click.option("--teams/--non-teams", "teams", default=None,
              help="Ne garder que les réunions Teams, ou que les autres.")
@store_option
@cache_option
@json_option
@owa_guard
def calendar_list(date_from, date_to, teams, store_name, cache_ttl, as_json):
    """Liste les rendez-vous dans une plage de dates (récurrences développées).

    Exemple : olm calendar list --from 2026-08-19 --to 2026-08-31
    """
    start = parse_date(date_from) if date_from else \
        dt.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    end = parse_date(date_to, end_of_day=True) if date_to else \
        start + dt.timedelta(days=7, hours=23, minutes=59)
    if end <= start:
        raise click.UsageError("--to doit être postérieur à --from.")
    ttl = cache_ttl if cache_ttl is not None else cache.default_ttl()
    key = ("calendar", store_name or "", start.isoformat(), end.isoformat(), teams)
    appointments = cache.get(key, ttl, ("start", "end"))
    if appointments is None:
        with session_for(store_name) as session:
            appointments = session.appointments_between(start, end)
        if teams is not None:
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
              help="Destinataire : adresse, ou nom résolu dans l'annuaire "
                   "(répéter l'option pour plusieurs).")
@click.option("--message", default=None, help="Note ajoutée au transfert.")
@click.option("--send", is_flag=True,
              help="Envoyer (obligatoire via OWA : pas de brouillon pour un rendez-vous).")
@json_option
@owa_guard
def calendar_forward(entry_id, recipients, message, send, as_json):
    """Transfère un rendez-vous (ou une invitation) identifié par son identifiant."""
    with OwaSession() as session:
        result = session.forward_event(entry_id, recipients, message, send)
    if as_json:
        emit_json(result)
        return
    click.echo(f"Transfert « {result['subject']} » → {', '.join(result['to'])} : "
               f"{result['action']}.")


def main():
    # Interruption : arrêter le Chrome lancé pour la commande, puis sortir.
    for signum in (signal.SIGTERM, signal.SIGINT, signal.SIGHUP):
        signal.signal(signum, owa.emergency_exit)
    if sys.stdout and hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(errors="replace")
        except Exception:
            pass
    cli()


if __name__ == "__main__":
    main()
