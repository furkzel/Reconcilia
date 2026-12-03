"""Module execution entry point (`python -m reconcilia_studio`)."""
from __future__ import annotations

import sys


def main() -> int:
    cli_cmds = {"inspect", "preflight", "transfer", "rollback", "analyze", "audit-verify", "profile", "--help", "-h"}
    args = sys.argv[1:]
    if any(a in cli_cmds for a in args):
        from .cli import main as cli_main
        return cli_main(args)
    from .ui.app import main as gui_main
    gui_args = [a for a in args if a != "gui"]
    return gui_main(gui_args)


if __name__ == "__main__":
    raise SystemExit(main())
