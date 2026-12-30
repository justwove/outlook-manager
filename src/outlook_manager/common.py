"""Aides partagées par les CLI (COM Windows et OWA Linux) : options, dates, affichage."""

from __future__ import annotations

import datetime as dt
import json
import re
import unicodedata

import click

DATE_FORMATS = ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%d/%m/%Y %H:%M", "%d/%m/%Y")

# Invitation Teams : lien de réunion, ou texte standard (français ou anglais) du corps.
TEAMS_RE = re.compile(
    r"teams\.microsoft\.com/l/meetup-join"
    r"|teams\.live\.com/meet"
    r"|r[ée]union\s+microsoft\s+teams"
    r"|microsoft\s+teams\s+meeting",
    re.IGNORECASE,
)


def norm(text: str) -> str:
    """Minuscules, sans accents, espaces réduits (comparaison de noms)."""
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    return " ".join(text.lower().split())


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


def parse_duration(value):
    """« 90 », « 45m », « 2h », « 1h30 » -> durée (les nombres seuls sont des minutes)."""
    text = (value or "").strip().lower().replace(" ", "")
    match = re.fullmatch(r"(?:(\d+)h)?(?:(\d+)(?:m|min)?)?", text)
    minutes = int(match.group(1) or 0) * 60 + int(match.group(2) or 0) if match and text else 0
    if minutes <= 0:
        raise click.BadParameter(
            f"Durée invalide « {value} » (exemples : 90, 45m, 2h, 1h30).")
    return dt.timedelta(minutes=minutes)


def emit_json(data):
    def default(value):
        if isinstance(value, dt.datetime):
            return value.isoformat(sep=" ", timespec="minutes")
        if isinstance(value, dt.date):
            return value.isoformat()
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
