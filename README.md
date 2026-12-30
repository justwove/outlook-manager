# outlook-manager

`olm` pilote Outlook depuis un terminal ou un script : lister, lire et
chercher des mails, consulter le calendrier et les invitations de réunion,
interroger les contacts et l'annuaire, transférer un mail ou un rendez-vous.

Deux backends, choisis automatiquement selon le système :

- **Windows** : Outlook classique, par COM (Outlook Object Model).
- **Linux** : Outlook sur le web (Microsoft 365), piloté dans un Chrome dédié.
  Utile quand ni Outlook classique ni l'API Microsoft Graph ne sont
  disponibles.

Toutes les commandes acceptent `--json`. `olm` ne supprime aucun mail et
n'envoie rien sans l'option `--send`.

## Commandes

| Commande | Rôle | Windows | Linux |
|---|---|:-:|:-:|
| `olm stores` | boîtes aux lettres accessibles | ✓ | ✓ (une seule) |
| `olm folders` | arborescence des dossiers | ✓ | ✓ |
| `olm mail list` / `read` / `search` | lister, lire, chercher des mails | ✓ | ✓ |
| `olm mail forward` | transférer un mail (brouillon par défaut) | ✓ | ✓ |
| `olm mail move` | déplacer des mails dans un dossier | | ✓ |
| `olm mkdir` / `rmdir` | créer un dossier, retirer un dossier vide | | ✓ |
| `olm invitations` | demandes et réponses de réunion, Teams ou non | ✓ | ✓ |
| `olm calendar list` | rendez-vous d'une plage de dates | ✓ | ✓ |
| `olm calendar create` | créer un rendez-vous sans participant | | ✓ |
| `olm calendar forward` | transférer un rendez-vous | ✓ | ✓ |
| `olm contacts list` / `search` / `resolve` | contacts personnels et annuaire | ✓ | ✓ |
| `olm browser login` / `start` / `stop` / `status` | session du Chrome dédié | | ✓ |

Les commandes communes ont les mêmes options et les mêmes sorties sur les deux
systèmes ; les écarts sont listés dans [usage.md](usage.md#linux-owa).

## Installation

```bash
pipx install .
olm --help
```

Sous Linux, une connexion est à faire une fois : `olm browser login`.
Prérequis et détails par système : [install.md](install.md).

## Documentation

- [install.md](install.md) : prérequis, installation, dépannage, fonctionnement
  et limites du backend Linux.
- [usage.md](usage.md) : toutes les commandes, avec exemples.
- [CHANGELOG.md](CHANGELOG.md) : ce qui a changé à chaque version.

Sur un autre système (macOS compris), `olm` refuse de démarrer.

## Développement

```bash
python3 -m unittest discover -s tests
```

Les tests n'ouvrent ni Outlook ni navigateur : ils simulent les réponses
d'Outlook sur le web. Le backend Windows n'a pas de tests automatisés.

Organisation du code (`src/outlook_manager/`) :

| Fichier | Contenu |
|---|---|
| `entry.py` | point d'entrée : choisit le backend selon le système |
| `common.py`, `cache.py` | options, dates, affichage et cache partagés |
| `cli.py`, `outlook.py`, `gal.py` | Windows : commandes, accès COM, annuaire |
| `cli_linux.py`, `owa*.py` | Linux : commandes, navigateur dédié, API d'Outlook sur le web |

## Licence

[MIT](LICENSE).
