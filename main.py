"""Punto di ingresso per DocComparator."""

from __future__ import annotations

import sys

from doc_comparator.gui import run_gui


def main() -> int:
    initial_files = [arg for arg in sys.argv[1:] if not arg.startswith("-")]
    return run_gui(initial_files=initial_files[:2])


if __name__ == "__main__":
    raise SystemExit(main())
