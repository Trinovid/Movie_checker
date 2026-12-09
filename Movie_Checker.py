"""Backwards-compatible entry point: `python Movie_Checker.py [folder]`.

Equivalent to `python -m movie_checker run [folder]`. See README.md for all options.
"""

import sys

from movie_checker.cli import main

if __name__ == "__main__":
    sys.exit(main())
