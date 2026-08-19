"""Recherche dans les listes d'adresses globales (GAL) via MAPI étendu.

Reproduit la résolution de noms d'Outlook (ANR, « Ambiguous Name
Resolution ») : « marie » renvoie toutes les personnes dont le nom,
le prénom ou l'alias commence par « marie », comme la saisie
semi-automatique du champ À.
"""

from __future__ import annotations

import pythoncom

from .outlook import OutlookError, norm

# Propriétés MAPI (PT_UNICODE = 0x001F, PT_LONG = 0x0003, PT_BINARY = 0x0102)
PR_ANR_W = 0x360C001F
PR_ENTRYID = 0x0FFF0102
PR_DISPLAY_NAME_W = 0x3001001F
PR_ADDRTYPE_W = 0x3002001F
PR_EMAIL_ADDRESS_W = 0x3003001F
PR_SMTP_ADDRESS_W = 0x39FE001F
PR_COMPANY_NAME_W = 0x3A16001F
PR_TITLE_W = 0x3A17001F
PR_DEPARTMENT_NAME_W = 0x3A18001F
PR_BUSINESS_TELEPHONE_NUMBER_W = 0x3A08001F
PR_DISPLAY_TYPE = 0x39000003
PT_ERROR = 0x000A

DT_GLOBAL = 0x00020000  # conteneur « liste d'adresses globale »

DISPLAY_TYPES = {
    0: "personne",
    1: "liste de distribution",
    5: "liste personnelle",
    6: "contact externe",
    7: "salle",
    8: "équipement",
    9: "groupe de sécurité",
}

COLUMNS = (
    PR_DISPLAY_NAME_W,
    PR_SMTP_ADDRESS_W,
    PR_EMAIL_ADDRESS_W,
    PR_ADDRTYPE_W,
    PR_COMPANY_NAME_W,
    PR_TITLE_W,
    PR_DEPARTMENT_NAME_W,
    PR_BUSINESS_TELEPHONE_NUMBER_W,
    PR_DISPLAY_TYPE,
)


def _val(cell):
    tag, value = cell
    if tag & 0xFFFF == PT_ERROR:
        return None
    return value


def _open_address_book():
    try:
        from win32com.mapi import mapi
    except ImportError as exc:
        raise OutlookError(
            "Les modules MAPI de pywin32 sont indisponibles ; réinstallez "
            "pywin32."
        ) from exc
    try:
        mapi.MAPIInitialize(None)
        session = mapi.MAPILogonEx(
            0, "", None, mapi.MAPI_EXTENDED | mapi.MAPI_USE_DEFAULT
        )
        return mapi, session.OpenAddressBook(0, None, 0)
    except pythoncom.com_error as exc:
        raise OutlookError(
            "Connexion MAPI impossible. Vérifiez qu'Outlook classique est "
            "configuré et que Python et Outlook sont de même architecture "
            f"(32/64 bits). Détail : {exc}"
        ) from exc


def _gal_containers(mapi, address_book):
    """Ouvre tous les conteneurs « liste d'adresses globale » de l'annuaire
    (un par compte Exchange)."""
    containers = []
    try:
        root = address_book.OpenEntry(None, None, 0)
        hierarchy = root.GetHierarchyTable(mapi.CONVENIENT_DEPTH | mapi.MAPI_UNICODE)
        hierarchy.SetColumns((PR_DISPLAY_NAME_W, PR_ENTRYID, PR_DISPLAY_TYPE), 0)
        for row in hierarchy.QueryRows(200, 0):
            name, entry_id, display_type = (_val(c) for c in row)
            if display_type != DT_GLOBAL or entry_id is None:
                continue
            try:
                container = address_book.OpenEntry(entry_id, None, 0)
                containers.append((name or "GAL", container))
            except pythoncom.com_error:
                continue
    except pythoncom.com_error:
        pass
    if not containers:
        # Repli : le répertoire par défaut du profil (en général la GAL
        # du compte principal).
        try:
            entry_id = address_book.GetDefaultDir()
            container = address_book.OpenEntry(entry_id, None, 0)
            containers.append(("GAL", container))
        except (AttributeError, pythoncom.com_error) as exc:
            raise OutlookError(
                f"Aucune liste d'adresses globale trouvée dans le profil. "
                f"Détail : {exc}"
            ) from exc
    return containers


def search_gal(query, limit=50):
    """Recherche ANR dans toutes les GAL du profil ; renvoie une liste de
    dicts (name, smtp, company, job_title, department, phone, type, gal)."""
    mapi, address_book = _open_address_book()
    results = []
    seen = set()
    for gal_name, container in _gal_containers(mapi, address_book):
        try:
            table = container.GetContentsTable(mapi.MAPI_UNICODE)
            table.SetColumns(COLUMNS, 0)
            restriction = (
                mapi.RES_PROPERTY,
                (mapi.RELOP_EQ, PR_ANR_W, (PR_ANR_W, query)),
            )
            table.Restrict(restriction, 0)
            rows = table.QueryRows(limit, 0)
        except pythoncom.com_error:
            continue
        for row in rows:
            (name, smtp, email, addr_type, company, title,
             department, phone, display_type) = (_val(c) for c in row)
            if not smtp and (addr_type or "").upper() == "SMTP":
                smtp = email
            key = (norm(name or ""), (smtp or "").lower())
            if key in seen:
                continue
            seen.add(key)
            results.append({
                "name": name or "(sans nom)",
                "smtp": smtp or "",
                "company": company or "",
                "job_title": title or "",
                "department": department or "",
                "phone": phone or "",
                "type": DISPLAY_TYPES.get(display_type, "autre"),
                "gal": gal_name,
            })
    results.sort(key=lambda r: norm(r["name"]))
    return results[:limit]
