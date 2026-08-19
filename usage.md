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

## Transférer

Par défaut, un **brouillon s'ouvre dans Outlook** pour relecture ; ajoutez
`--send` pour envoyer immédiatement.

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
