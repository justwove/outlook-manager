# Installation

## Prérequis

- **Windows 10 ou 11**
- **Outlook classique** installé et configuré avec au moins un compte.
  > ⚠️ Le « **nouveau Outlook** » (l'application redessinée avec l'interrupteur
  > « Essayer le nouvel Outlook ») **ne prend pas en charge COM** : si vous
  > l'utilisez, désactivez l'interrupteur en haut à droite d'Outlook pour
  > revenir à Outlook classique.
- **Python 3.9 ou plus récent** : [python.org/downloads](https://www.python.org/downloads/)
  (cochez « Add python.exe to PATH » pendant l'installation).
- **pipx** (voir ci-dessous).

## 1. Installer pipx (une seule fois)

Dans un terminal (PowerShell) :

```powershell
py -m pip install --user pipx
py -m pipx ensurepath
```

Fermez puis rouvrez le terminal pour que le `PATH` soit pris en compte.

## 2. Installer outlook-manager

Depuis le dossier du projet (celui qui contient `pyproject.toml`) :

```powershell
cd C:\chemin\vers\outlook-manager
pipx install .
```

pipx crée un environnement isolé et rend la commande **`olm`** disponible
partout.

## 3. Vérifier l'installation

```powershell
olm --version
olm stores
```

`olm stores` doit afficher vos boîtes aux lettres. Si Outlook n'était pas
ouvert, la première commande peut prendre quelques secondes (Outlook démarre en
arrière-plan).

## Mettre à jour

Après une modification du code :

```powershell
pipx install --force .
```

## Désinstaller

```powershell
pipx uninstall outlook-manager
```

## Dépannage

| Problème | Solution |
|---|---|
| `Impossible de se connecter à Outlook via COM` | Vérifiez qu'Outlook **classique** est installé et qu'un profil est configuré. Désactivez le « nouveau Outlook ». |
| `olm` n'est pas reconnu | Rouvrez le terminal, ou relancez `py -m pipx ensurepath`. |
| Fenêtre « Un programme tente d'envoyer un message électronique... » lors d'un `--send` | C'est la protection anti-programme d'Outlook. Elle apparaît surtout quand l'antivirus est désactivé ou obsolète ; autorisez ponctuellement, ou préférez le mode brouillon (sans `--send`). |
| Accents mal affichés dans le terminal | Utilisez Windows Terminal, ou exécutez `chcp 65001` avant `olm`. |

---

# Linux (OWA)

Sous Linux, `olm` n'utilise pas COM : il pilote **Outlook sur le web** dans un
Chrome dédié (profil séparé du vôtre) et appelle l'API REST d'OWA *depuis la
page*. Utile quand l'API Microsoft Graph n'est pas utilisable dans votre
organisation. Le jeton OAuth reste dans la page : il n'est ni affiché, ni stocké.

## Prérequis

- Google Chrome ou Chromium (`OLM_CHROME` pour indiquer un autre binaire).
- Python 3.9+, `pipx`, un trousseau de clés actif (GNOME Keyring / libsecret).

## Installation

```bash
cd outlook-manager
pipx install .            # installe aussi playwright
olm browser login         # une fois : se connecter à OWA dans la fenêtre Chrome
```

`olm browser login` ouvre Chrome, attend la connexion (MFA compris), puis
vérifie qu'un redémarrage sans fenêtre retrouve la session. Le profil est dans
`~/.local/share/outlook-manager/chrome-profile` (droits 0700).

## Fonctionnement

- Chaque commande lance Chrome sans fenêtre, puis l'arrête : environ 1,5 s.
  `olm browser start` le laisse tourner si vous préférez ; pensez alors à
  `olm browser stop` : tant qu'il tourne, un port de debug écoute sur
  `127.0.0.1:9223` (`OLM_CDP_PORT`).
- Une seule commande pilote le navigateur à la fois : les autres attendent
  leur tour (verrou `~/.local/share/outlook-manager/olm.lock`).
- Une commande interrompue (Ctrl-C, `kill`) arrête son Chrome avant de sortir.
  Après un `kill -9`, la commande suivante retrouve le Chrome resté ouvert,
  s'en sert et l'arrête.
- Si la session expire : `olm browser login`.

## Mise à jour

L'installation est une copie du dépôt : après une modification du code,

```bash
pipx install --force .
```

## Limites par rapport à COM

- Microsoft 365 uniquement (`outlook.cloud.microsoft`) : l'Outlook sur le web
  d'un serveur Exchange hébergé en interne n'est pas géré.
- Linux uniquement : le backend s'appuie sur `/proc`, `flock` et `xdg-open`.
  macOS n'est pas pris en charge pour le moment : `olm` y refuse de démarrer.
- `olm browser login` ouvre une fenêtre : il faut une session graphique. Les
  autres commandes tournent sans fenêtre.
- Une seule boîte (celle du compte connecté) : pas d'archive en ligne ni de
  dossiers publics.
- `calendar forward` exige `--send` (pas de brouillon de rendez-vous sur OWA).
- `calendar create` crée un rendez-vous personnel : pas de participants, pas
  de modification ni de suppression d'un rendez-vous existant.
- `mail forward` sans `--send` enregistre un brouillon et l'ouvre dans le
  navigateur (`OLM_OPEN_DRAFT=0` pour ne pas l'ouvrir).
- `contacts search --gal` interroge l'API People : annuaire d'entreprise et
  correspondants fréquents (champ `gal`).
- L'API REST Outlook v2.0 n'est plus documentée par Microsoft ; OWA s'en sert
  encore. Si elle casse : `OLM_API_VERSION=beta`.
- Les identifiants (`id …`) ne sont pas interchangeables avec ceux du backend COM.
- Tout processus local de votre compte peut piloter le Chrome dédié pendant
  qu'il tourne (port de debug) : c'est le même niveau d'accès que la lecture
  du profil sur disque.
