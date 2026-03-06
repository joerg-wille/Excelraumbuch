#!/usr/bin/env python3
"""CLI-Einstiegspunkt für excelraumbuch."""

import sys

from excelraumbuch.raumbuch import extract_raumbuch, first_existing_excel_arg, ask_for_path


def main():
    """Haupteinstiegspunkt – wird von pyproject.toml [project.scripts] aufgerufen."""
    excel_arg = first_existing_excel_arg()
    if excel_arg:
        excel_path = excel_arg
    else:
        excel_path = ask_for_path()
    extract_raumbuch(excel_path)


if __name__ == "__main__":
    main()
