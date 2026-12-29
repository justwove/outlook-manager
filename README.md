# outlook-manager

CLI Python (`olm`) pour piloter Outlook : **sous Windows via COM** (Outlook
classique), **sous Linux via Outlook sur le web (OWA)** dans un Chrome dédié.
Mêmes commandes dans les deux cas. Sous Windows, COM (Outlook Object Model) : lister les dossiers et les mails, lire, rechercher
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

> ⚠️ Windows : nécessite **Outlook classique** — le « nouveau Outlook » ne prend
> pas en charge COM. Linux : voir la section « Linux (OWA) » de
> [install.md](install.md) et de [usage.md](usage.md).
