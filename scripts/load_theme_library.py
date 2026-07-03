#!/usr/bin/env python3
"""Load the bundled theme_library.json and look up a theme.

This script does not access the source Excel. The library is a frozen
artifact produced from `Sheet1!A1:G83` of
`【江苏康彩模板】固定主题-维度-分析表.xlsx`.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

THEME_LIBRARY_PATH = Path(__file__).resolve().parent.parent / "data" / "theme_library.json"

ZERO_WIDTH = ("\u200b", "\u200c", "\u200d", "\ufeff")


def normalize_theme(value: Any) -> str:
    if value is None:
        return ""
    s = str(value)
    for z in ZERO_WIDTH:
        s = s.replace(z, "")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def load_library(path: Path = THEME_LIBRARY_PATH) -> dict:
    if not path.exists():
        raise FileNotFoundError(f"theme_library.json missing at {path}")
    return json.loads(path.read_text(encoding="utf-8"))


def list_themes(library: dict) -> list[str]:
    return [t["theme"] for t in library["themes"]]


def _closest(name: str, candidates: list[str], top: int = 5) -> list[str]:
    """Cheap suggestion: rank by shared character count then length diff."""
    name_chars = set(name)

    def score(c: str) -> tuple:
        return (-len(name_chars & set(c)), abs(len(c) - len(name)))

    return sorted(candidates, key=score)[:top]


def find_theme(library: dict, raw_name: str) -> dict:
    name = normalize_theme(raw_name)
    if not name:
        raise ValueError("theme name is empty after normalization")
    for theme in library["themes"]:
        if theme["theme"] == name:
            return theme
    candidates = list_themes(library)
    suggestions = _closest(name, candidates, top=5)
    raise KeyError(
        "theme not found: "
        + name
        + "\nclosest known themes:\n  - "
        + "\n  - ".join(suggestions)
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect the theme library.")
    parser.add_argument("--list", action="store_true", help="list every theme name")
    parser.add_argument("--theme", help="show one theme detail")
    args = parser.parse_args()

    lib = load_library()
    if args.list:
        for name in list_themes(lib):
            print(name)
        return 0
    if args.theme:
        try:
            theme = find_theme(lib, args.theme)
        except KeyError as exc:
            print(str(exc), file=sys.stderr)
            return 2
        print(json.dumps(theme, ensure_ascii=False, indent=2))
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
