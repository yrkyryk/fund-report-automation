"""PyInstaller entry point."""
import sys

from cashbook.cli import main as cli_main
from cashbook.gui import main as gui_main

if __name__ == "__main__":
    if len(sys.argv) > 1:
        sys.exit(cli_main())
    gui_main()
