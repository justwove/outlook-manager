# Journal des versions

## 0.8.0

- Linux : `olm calendar create` crée un rendez-vous sans participant, avec
  durée, disponibilité affichée (`--show-as`) et contenu.
- Linux : `mkdir --dry-run` et `rmdir --dry-run` vérifient réellement l'état
  du dossier.
- `olm` refuse de démarrer hors de Windows et de Linux (macOS n'est pas géré
  pour le moment).
- Projet placé sous licence MIT.
- Le dossier du cache est créé avec des droits restreints.
- Code du backend Linux réparti en trois modules, documentation revue.

## 0.7.0

- Linux : `olm rmdir` retire un dossier vide (il va dans les éléments
  supprimés).

## 0.6.0

- Linux : `olm mkdir` crée des dossiers.

## 0.5.0

- Backend Linux : `olm` pilote Outlook sur le web dans un Chrome dédié.
  Mêmes commandes que sous Windows, plus `olm browser` et `olm mail move`.

## 0.4.0

- Cache local sur `calendar list` et `invitations` (`--cache`,
  `OLM_CACHE_TTL`).

## 0.3.0

- `calendar list` et `invitations` plus rapides sur les grandes plages.

## 0.2.1

- Correction du transfert des rendez-vous.

## 0.2.0 et avant

- Recherche de contacts et dans l'annuaire, recherche de mails par pièces
  jointes, première version (dossiers, mails, invitations, calendrier,
  transferts).
