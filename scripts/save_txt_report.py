#!/usr/bin/env python3
"""Write a TXT report with Windows-friendly defaults."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path


def normalize_newlines(text: str, newline: str) -> str:
    text = re.sub(r"\r\n?|\n", "\n", text)
    if newline == "windows":
        return text.replace("\n", "\r\n")
    if newline == "unix":
        return text
    return text.replace("\n", "\r\n" if sys.platform.startswith("win") else "\n")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Write a plain-text report to a .txt file with predictable encoding.",
    )
    parser.add_argument("output", help="Destination .txt path.")
    parser.add_argument("--input", help="Optional path to an existing text file.")
    parser.add_argument(
        "--encoding",
        default="utf-8-sig",
        help="Output encoding. Default: utf-8-sig for Windows-friendly TXT files.",
    )
    parser.add_argument(
        "--newline",
        choices=("windows", "unix", "native"),
        default="windows",
        help="Line ending style. Default: windows.",
    )
    return parser


def main() -> int:
    args = build_parser().parse_args()
    output_path = Path(args.output).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    if args.input:
        input_path = Path(args.input).expanduser().resolve()
        text = input_path.read_text(encoding="utf-8")
    else:
        text = sys.stdin.read()

    if not text.strip():
        raise SystemExit("The report content is empty. Provide --input or pipe text via stdin.")

    final_text = normalize_newlines(text, args.newline)
    with output_path.open("w", encoding=args.encoding, newline="") as handle:
        handle.write(final_text)

    sys.stdout.write(f"Saved TXT report: {output_path}\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
