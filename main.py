"""
  main.py - Entry point
  python main.py              -> GUI
  python main.py cli ...      -> CLI
"""

import sys
import os

# Add src subdirectory to the Python module search path
sys.path.append(os.path.join(os.path.dirname(__file__), "src"))


def main():
    if len(sys.argv) == 1:
        print("\n  Launching GUI...\n")
        try:
            from src.gui import run_gui
            run_gui()
        except ImportError as e:
            print(f"  GUI unavailable ({e}), starting CLI help:\n")
            from src.cli import main as cli_main
            sys.argv = [sys.argv[0], "--help"]
            sys.exit(cli_main())
    elif sys.argv[1].lower() == "cli":
        from src.cli import main as cli_main
        sys.argv = [sys.argv[0]] + sys.argv[2:]
        sys.exit(cli_main())
    elif sys.argv[1] in ("-h", "--help"):
        print(__doc__)
    else:
        from src.cli import main as cli_main
        sys.exit(cli_main())


if __name__ == "__main__":
    main()
