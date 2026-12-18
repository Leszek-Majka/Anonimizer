"""Punkt wejścia aplikacji „Anonimizator transkryptów”."""

from __future__ import annotations

import sys


def _enable_dpi_awareness() -> None:
    """Ostre czcionki na monitorach z ustawionym skalowaniem Windows."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


def main() -> None:
    _enable_dpi_awareness()
    from gui import run

    run()


if __name__ == "__main__":
    main()
