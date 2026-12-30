"""Point d'entrée « olm » : COM sous Windows, Outlook sur le web sous Linux."""

import sys

UNSUPPORTED = ("olm : système non pris en charge ({platform}). olm fonctionne sous Windows "
               "(Outlook classique) et sous Linux (Outlook sur le web) ; macOS n'est pas géré "
               "pour le moment.")


def main():
    if sys.platform == "win32":
        from .cli import main as run
    elif sys.platform.startswith("linux"):
        from .cli_linux import main as run
    else:
        # le backend Linux s'appuie sur /proc, flock et xdg-open : ailleurs il
        # échouerait en cours de route, autant le dire tout de suite
        sys.exit(UNSUPPORTED.format(platform=sys.platform))
    run()


if __name__ == "__main__":
    main()
