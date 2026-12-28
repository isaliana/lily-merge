"""PyInstaller entry point.

Dispatches to the CLI when arguments are supplied. That keeps the frozen binary
testable end-to-end — CI can run a real merge through the packaged executable rather
than only checking that the window opens — and lets the app be scripted if it ever
needs to be. With no arguments it opens the GUI, which is what the shortcut does.
"""

import sys


def main() -> int:
    if len(sys.argv) > 1:
        from sijia_merge.cli import main as cli_main
        return cli_main()
    from sijia_merge.app import main as gui_main
    return gui_main()


sys.exit(main())
