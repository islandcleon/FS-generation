#!/usr/bin/env python3
"""Convenience entry point -- see ``fs_generator/cli.py`` for the full
implementation. Run ``python main.py --help`` for usage."""

import sys

from fs_generator.cli import main

if __name__ == "__main__":
    sys.exit(main())
