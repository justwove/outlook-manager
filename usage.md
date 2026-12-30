# Utilisation

La commande s'appelle **`olm`**. Chaque commande accepte `-h` / `--help` pour
afficher son aide détaillée.

## Concepts de base

- **EntryID** : identifiant unique d'un mail ou d'un rendez-vous. Toutes les
  commandes de liste l'affichent (ligne `id ...`) ; copiez-le pour `mail read`,
  `mail forward` ou `calendar forward`.
- **Dossiers** : acceptent un **alias** (`inbox`, `sent`, `drafts`, `spam`,
  `corbeille`, `calendrier`...) ou un **chemin** avec `/`, par exemple
  `"Boîte de réception/Projets"`. La casse et les accents sont ignorés.
- **`--store NOM`** : cible une autre boîte (compte secondaire, boîte partagée,
  PST). Sans cette option, la boîte par défaut est utilisée. La liste des
  boîtes s'obtient avec `olm stores`.
- **`--json`** : disponible sur toutes les commandes, produit une sortie JSON
  pour vos scripts.
- **Dates** : formats acceptés `AAAA-MM-JJ`, `JJ/MM/AAAA`, avec heure
  optionnelle (`2026-08-19 14:00`).

## Boîtes et dossiers

```powershell
olm stores                          # liste les boîtes aux lettres
olm folders                         # arborescence complète de la boîte par défaut
olm folders inbox --depth 2         # sous-dossiers de la boîte de réception
olm folders --store "partagée"      # arborescence d'une autre boîte
```

## Lister des mails

```powershell
olm mail list                                # 20 derniers mails de la réception
olm mail list --limit 50 --unread            # 50 derniers non lus
olm mail list "Boîte de réception/Projets"   # un sous-dossier
olm mail list sent --json                    # éléments envoyés, en JSON
```

Exemple d'exploitation JSON en PowerShell :

```powershell
olm mail list --json | ConvertFrom-Json | Where-Object unread | Select-Object subject, sender
```

## Lire un mail

```powershell
olm mail read <ENTRY_ID>                          # en-têtes + corps texte
olm mail read <ENTRY_ID> --html                   # corps HTML
olm mail read <ENTRY_ID> --save-attachments .\pj  # enregistre les pièces jointes
```

## Rechercher des mails

Recherche dans l'objet, le corps et l'expéditeur (ou **titre seul** avec
`--subject-only` / `-s`) :

```powershell
olm mail search "facture"                                  # partout
olm mail search "réunion budget" --subject-only            # titre uniquement
olm mail search "rapport" --sender dupont --since 2026-08-01
olm mail search --sender "jean.dupont@exemple.com" --folder sent
olm mail search "devis" --until 31/07/2026 --limit 100 --json
```

### Recherche par pièces jointes

```powershell
olm mail search --has-attachments --since 2026-08-01   # mails avec PJ
olm mail search --attachment-name .pdf                 # PJ dont le nom contient « .pdf »
olm mail search "devis" --attachment-name devis        # texte + nom de PJ
```

Les noms des pièces jointes sont affichés dans les résultats (ligne `pj : ...`,
champ `attachments` en JSON). Les images incrustées dans le corps du mail
(signatures, logos) ne comptent pas comme pièces jointes.

Notes :
- la recherche porte sur **un dossier** (par défaut la boîte de réception,
  changez avec `--folder`) ;
- la recherche dans le corps peut être lente sur de très gros dossiers.

## Contacts

```powershell
olm contacts list                        # contacts du dossier Contacts
olm contacts search dupont               # par nom, email ou société
olm contacts search "@exemple.com"       # tous les contacts d'un domaine
olm contacts search "Exemple SA" --limit 10 --json
```

Sans option, la recherche porte sur vos **contacts personnels** (dossier
Contacts). Avec `--gal`, elle interroge l'**annuaire d'entreprise** (liste
d'adresses globale Exchange) et renvoie **toutes les correspondances**, comme
la saisie semi-automatique du champ « À » d'Outlook :

```powershell
olm contacts search marie --gal                  # toutes les Marie de l'annuaire
olm contacts search "dupont j" --gal --limit 10  # nom + initiale du prénom
olm contacts search durand --gal --json
```

La correspondance `--gal` suit la règle d'Outlook (ANR) : elle s'applique au
**début** du nom, du prénom ou de l'alias. Si le profil contient plusieurs
comptes Exchange, tous les annuaires sont interrogés (champ `gal` en JSON).

Pour résoudre un nom **unique** avec ses détails complets (service,
téléphones) :

```powershell
olm contacts resolve "jean dupont"       # nom complet ou adresse
```

`resolve` renvoie l'adresse SMTP, la société, la fonction et les téléphones si
l'annuaire les fournit ; le nom doit correspondre à une seule personne.

## Invitations de réunion (Teams / non Teams)

Liste les demandes de réunion, annulations et réponses reçues :

```powershell
olm invitations                     # toutes les invitations de la réception
olm invitations --teams             # seulement les réunions Teams
olm invitations --non-teams         # seulement les réunions hors Teams
olm invitations --limit 100 --json
```

La détection Teams repose sur le lien de connexion (`teams.microsoft.com`)
ou la mention « Réunion Microsoft Teams » dans le lieu ou le corps.

## Calendrier : rendez-vous dans une plage de dates

Les rendez-vous récurrents sont développés en occurrences individuelles.

```powershell
olm calendar list                                   # 7 prochains jours
olm calendar list --from 2026-08-19 --to 2026-08-31
olm calendar list --from 01/09/2026 --to 30/09/2026 --teams
olm calendar list --store "partagée" --json
```

> Note sur le champ `teams` : en listing simple, la détection est une
> **heuristique fondée sur le lieu** de la réunion (rapide, aucune lecture du
> corps). Avec `--teams` / `--non-teams`, le corps des éléments indécis est lu
> pour une détection complète — plus lent mais exact. Même logique pour
> `olm invitations`.

### Cache local (--cache)

Sur de grandes plages, l'interrogation d'Outlook prend plusieurs secondes.
`olm calendar list` et `olm invitations` utilisent donc un cache local : si un
résultat pour la **même requête** (mêmes dates, boîte et filtre) date de moins
de **5 minutes** (défaut), il est réutilisé sans interroger Outlook — l'appel
devient quasi instantané.

```powershell
olm calendar list --from 2026-08-01 --to 2027-02-01   # cache 300 s par défaut
olm calendar list --cache 0                            # force l'interrogation
olm invitations --limit 100 --cache 3600               # cache d'une heure
```

- Pour changer le défaut globalement : définissez la variable d'environnement
  `OLM_CACHE_TTL` (en secondes, `0` pour désactiver partout) ; l'option
  `--cache` reste prioritaire sur la variable.
- Contrepartie : les données peuvent dater de SECONDES au plus (un rendez-vous
  créé entre-temps n'apparaît pas avant l'expiration).
- Le cache est propre à votre compte (`%LOCALAPPDATA%\outlook-manager\cache`
  sous Windows, `~/.cache/outlook-manager/cache` sous Linux) et se purge tout
  seul.

## Transférer

Par défaut, un **brouillon s'ouvre dans Outlook** pour relecture ; ajoutez
`--send` pour envoyer immédiatement.

> Note : si une fenêtre de réunion est déjà ouverte dans Outlook, celui-ci ne
> peut pas afficher un nouveau brouillon (limitation d'Outlook). Dans ce cas
> le brouillon est **enregistré dans le dossier Brouillons** au lieu d'être
> ouvert, et le champ `action` du résultat l'indique.

```powershell
# Transférer un mail
olm mail forward <ENTRY_ID> --to alice@exemple.com
olm mail forward <ENTRY_ID> --to alice@exemple.com --to bob@exemple.com `
    --message "Pour info" --send

# Transférer un rendez-vous (EntryID depuis « olm calendar list »
# ou « olm invitations »)
olm calendar forward <ENTRY_ID> --to alice@exemple.com --send
```

## Exemple de scénario complet

```powershell
# 1. Trouver les invitations Teams de la semaine
olm invitations --teams

# 2. Lire le détail d'une invitation via son id
olm mail read 000000001A44...

# 3. La transférer à un collègue
olm calendar forward 000000001A44... --to collegue@exemple.com --send
```

---

## Linux (OWA)

Les commandes, options et formats de sortie sont les mêmes que ci-dessus, avec
ces différences :

| Sujet | Comportement sous Linux |
|---|---|
| Connexion | `olm browser login` (une fois), `olm browser start/stop/status` |
| Boîtes | une seule : celle du compte connecté (`olm stores`) ; `--store` vérifie seulement qu'elle correspond |
| Identifiants | identifiants immuables d'OWA (« id … », 68 caractères) : ils ne changent pas quand le mail est déplacé |
| Dossiers | alias (`inbox`, `sent`, `drafts`, `spam`, `corbeille`, `archive`) ou chemin `A/B` ; un nom peut être abrégé s'il reste unique (« projets 2025 » pour « Projets 2025 🚀 »), et un nom qui contient lui-même « / » est reconnu ; en cas d'ambiguïté, erreur avec les candidats |
| Recherche mail | recherche KQL d'OWA dans un seul dossier, comme sous COM ; `--since` / `--until` respectent l'heure locale |
| `mail read` | corps converti du HTML en texte, liens conservés entre chevrons ; `--save-attachments` n'enregistre que les pièces visibles (pas les images de signature), sans jamais écraser un fichier ; une pièce illisible est signalée sans empêcher la lecture |
| `mail move` | **Linux seulement** : `olm mail move ID… --to DOSSIER [--dry-run]` ; ne supprime rien, le dossier doit exister ; un identifiant en échec n'empêche pas de déplacer les autres (code de retour 1) |
| `mkdir` | **Linux seulement** : `olm mkdir NOM… [--in DOSSIER] [--dry-run]` ; chaque nom est pris tel quel (« / » compris), le parent se donne avec `--in` ; un dossier qui existe déjà est laissé en place |
| `rmdir` | **Linux seulement** : `olm rmdir DOSSIER… [--dry-run]` ; ne retire qu'un dossier vide (ni mail ni sous-dossier) et le met dans les éléments supprimés, rien n'est effacé |
| `mail forward` | `--to` accepte une adresse ou un nom résolu dans l'annuaire ; sans `--send` : brouillon enregistré dans Brouillons et ouvert dans le navigateur |
| `calendar forward` | `--send` obligatoire |
| `calendar create` | **Linux seulement** : `olm calendar create OBJET --start "AAAA-MM-JJ HH:MM" [--duration 1h30 \| --end DATE] [--show-as free\|tentative\|busy\|oof\|elsewhere] [--body TEXTE \| --body-file FICHIER] [--html] [--dry-run]` ; crée un rendez-vous **sans participant** (rien n'est envoyé à personne), 30 minutes par défaut ; `--show-as free` réserve le créneau en laissant la personne « disponible » ; `--body-file -` lit le contenu sur l'entrée standard ; un rendez-vous de même objet aux mêmes heures n'est pas créé deux fois |
| `contacts search --gal` | annuaire + correspondants fréquents (`gal` : `annuaire` ou `contacts fréquents`) |
| `contacts list` / `search` | seul le dossier Contacts principal est géré (`--folder` autre : erreur) |
| Détection Teams | fondée sur les métadonnées de la réunion (lien, fournisseur, lieu), sans lecture du corps |
| Sorties JSON | `type` d'un mail vaut `mail` ou `réunion` ; clés en plus : `attachment_errors` (`mail read`), `draft_id` et `link` (`mail forward`), `show_as` et `created` (`calendar create`) |
| Plafonds | une recherche parcourt au plus 5 000 mails, `invitations` 2 000, `calendar list` rend au plus 5 000 rendez-vous |
| Cache | `calendar create` vide le cache : le rendez-vous créé apparaît tout de suite dans `calendar list` |
| Écritures | un déplacement, une création ou un transfert n'est jamais rejoué si OWA n'a pas répondu : le message d'erreur demande de vérifier avant de relancer |
| Variables | `OLM_CHROME`, `OLM_CHROME_ARGS`, `OLM_CDP_PORT`, `OLM_PASSWORD_STORE` (défaut `gnome-libsecret`), `OLM_API_VERSION`, `OLM_CACHE_TTL`, `OLM_LOCK_TIMEOUT` (défaut 300 s), `OLM_OPEN_DRAFT` |

### Créer un rendez-vous (Linux)

```bash
olm calendar create "Rédaction du rapport" --start "2026-08-19 14:00" --duration 2h --show-as free
olm calendar create "Point projet" --start "19/08/2026 09:00" --end "19/08/2026 09:45" --dry-run
printf 'Objectif\n\n- plan\n- relecture\n' | olm calendar create "Rapport" \
    --start "2026-08-20 10:00" --duration 1h30 --body-file -
```

- Le rendez-vous n'a aucun participant : il n'apparaît que dans votre agenda
  et rien n'est envoyé. `olm` ne crée pas de réunion.
- `--show-as` règle la disponibilité vue par les autres : `busy` (occupé, par
  défaut), `free` (disponible), `tentative` (provisoire), `oof` (absent),
  `elsewhere` (travaille ailleurs). Avec `free`, le créneau est réservé dans
  votre agenda sans vous rendre indisponible.
- Durée : `90` (minutes), `45m`, `2h`, `1h30` ; 30 minutes si ni `--duration`
  ni `--end` ne sont donnés.
- Contenu : `--body "texte"` ou `--body-file FICHIER` (`-` pour l'entrée
  standard) ; `--html` si le contenu est du HTML.
- Relancer la même commande ne crée pas de doublon : un rendez-vous de même
  objet aux mêmes heures est signalé « Existe déjà ».
