"""Unified entry point: launches GUI by default, or CLI when arguments are passed."""

from __future__ import annotations

import sys


def main() -> int:
    args = sys.argv[1:]
    if not args or args == ["--gui"]:
        from gui import run_gui

        run_gui()
        return 0

    from cli import main as cli_main

    return cli_main(args)


if __name__ == "__main__":
    raise SystemExit(main())
