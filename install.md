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
