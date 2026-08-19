# outlook-manager

CLI Python (`olm`) pour piloter **Outlook classique** sous Windows via COM
(Outlook Object Model) : lister les dossiers et les mails, lire, rechercher
(corps, titre seul ou pièces jointes), identifier les invitations de réunion
Teams / non Teams, lister les rendez-vous d'une plage de dates, transférer
mails et rendez-vous, et rechercher les contacts (personnels ou annuaire
Exchange).

```powershell
pipx install .
olm --help
```

- 📦 Installation : [install.md](install.md)
- 📖 Utilisation : [usage.md](usage.md)

> ⚠️ Nécessite **Outlook classique** — le « nouveau Outlook » ne prend pas en
> charge COM.
