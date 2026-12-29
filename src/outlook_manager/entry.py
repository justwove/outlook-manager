"""Point d'entrée « olm » : COM sous Windows, OWA ailleurs."""

import sys


def main():
    if sys.platform == "win32":
        from .cli import main as run
    else:
        from .cli_linux import main as run
    run()


if __name__ == "__main__":
    main()
