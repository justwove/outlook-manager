"""Cache local à durée de vie (TTL) pour les listings coûteux.

Actif par défaut (300 s) : l'option --cache SECONDES d'une commande, ou la
variable d'environnement OLM_CACHE_TTL, règle la durée ; 0 le désactive. Les
résultats sont stockés par requête (commande + paramètres) dans
%LOCALAPPDATA%\\outlook-manager\\cache sous Windows, sinon dans
$XDG_CACHE_HOME (à défaut ~/.cache) puis outlook-manager/cache, et réutilisés
tant qu'ils sont plus récents que le TTL demandé.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import time

MAX_AGE_PRUNE = 7 * 24 * 3600  # purge opportuniste des fichiers de plus de 7 j


DEFAULT_TTL = 300


def default_ttl():
    """TTL par défaut (secondes) : OLM_CACHE_TTL si définie, sinon 300.
    0 = désactivé."""
    try:
        return max(0, int(os.environ.get("OLM_CACHE_TTL", DEFAULT_TTL)))
    except ValueError:
        return DEFAULT_TTL


def _cache_dir():
    base = os.environ.get("LOCALAPPDATA")
    if not base:  # Linux : XDG, sinon ~/.cache
        base = os.environ.get("XDG_CACHE_HOME") or os.path.join(
            os.path.expanduser("~"), ".cache")
    return os.path.join(base, "outlook-manager", "cache")


def _path(key_parts):
    digest = hashlib.sha256(
        "\x1f".join(str(part) for part in key_parts).encode("utf-8")
    ).hexdigest()[:32]
    return os.path.join(_cache_dir(), f"{digest}.json")


def get(key_parts, ttl, date_fields=()):
    """Renvoie les lignes en cache si plus récentes que `ttl` secondes,
    sinon None. Les champs `date_fields` sont reconvertis en datetime."""
    if ttl <= 0:
        return None
    try:
        with open(_path(key_parts), encoding="utf-8") as handle:
            payload = json.load(handle)
    except (OSError, ValueError):
        return None
    if time.time() - payload.get("created", 0) > ttl:
        return None
    rows = payload.get("rows")
    if not isinstance(rows, list):
        return None
    for row in rows:
        for field in date_fields:
            value = row.get(field)
            if isinstance(value, str):
                try:
                    row[field] = dt.datetime.fromisoformat(value)
                except ValueError:
                    row[field] = None
    return rows


def put(key_parts, rows, date_fields=()):
    """Enregistre les lignes (les datetime des `date_fields` sont
    sérialisés en ISO). Toute erreur d'écriture est silencieuse : le cache
    ne doit jamais faire échouer la commande."""
    serializable = []
    for row in rows:
        copy = dict(row)
        for field in date_fields:
            value = copy.get(field)
            if isinstance(value, dt.datetime):
                copy[field] = value.isoformat()
        serializable.append(copy)
    directory = _cache_dir()
    path = _path(key_parts)
    try:
        # Le dossier contient des objets de rendez-vous : lisible par soi seul.
        os.makedirs(directory, mode=0o700, exist_ok=True)
        if os.name != "nt":
            os.chmod(directory, 0o700)
        temporary = path + ".tmp"
        with open(temporary, "w", encoding="utf-8") as handle:
            json.dump({"created": time.time(), "rows": serializable}, handle,
                      ensure_ascii=False)
        os.replace(temporary, path)
        _prune(directory)
    except OSError:
        pass


def clear():
    """Vide le cache : à appeler après une écriture qui périme les listings."""
    directory = _cache_dir()
    try:
        names = os.listdir(directory)
    except OSError:
        return
    for name in names:
        if name.endswith(".json"):
            try:
                os.remove(os.path.join(directory, name))
            except OSError:
                continue


def _prune(directory):
    """Supprime les entrées de cache manifestement périmées."""
    horizon = time.time() - MAX_AGE_PRUNE
    try:
        for name in os.listdir(directory):
            if not name.endswith(".json"):
                continue
            full = os.path.join(directory, name)
            try:
                if os.path.getmtime(full) < horizon:
                    os.remove(full)
            except OSError:
                continue
    except OSError:
        pass
