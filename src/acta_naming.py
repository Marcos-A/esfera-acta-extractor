"""
Build a human-readable workbook name from an acta's first-page header.

Esfer@ identifies a group with codes such as ``CFPM AG11201``, which few teachers can
read at a glance, so exported workbooks are named like
``AG11 – Gestió Administrativa (àmbit jurídic) – 2n curs – grup 201 – 2026-27``.
"""

from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path

_HEADER_PATTERN = re.compile(
    # "CFPM AG11 [cycle name] 2 CFPM AG11201": cycle code, optional cycle name (only
    # printed by the 2026-27 layout), level, and the group code repeating the cycle code.
    r"\b(?P<family>CF[A-Z]{2})\s+(?P<cycle>[A-Z0-9]{4})\b(?P<name>[^\n]*?)\s*"
    r"\b(?P<level>\d)\s+(?P=family)\s+(?P=cycle)(?P<group>\d+)\b"
)
_YEAR_PATTERN = re.compile(r"Curs acadèmic\s+(?P<start>\d{4})\s*[/-]\s*\d{2}(?P<end>\d{2})")
_LEVEL_ORDINALS = {"1": "1r", "2": "2n", "3": "3r", "4": "4t"}


@lru_cache(maxsize=1)
def _load_cycle_names() -> dict[str, str]:
    """Load the bundled cycle-code to cycle-name mapping used for older actas."""
    mapping_path = Path(__file__).resolve().parent / "data" / "cycle_names.json"
    return json.loads(mapping_path.read_text(encoding="utf-8"))


def build_acta_display_name(first_page_text: str) -> str | None:
    """
    Return a readable name for the acta, or None when the header cannot be parsed.

    The cycle name printed in the acta wins over the bundled table; an unknown cycle
    simply leaves the name out. The school year keeps actas of the same group from
    different years apart.
    """
    header = _HEADER_PATTERN.search(first_page_text or "")
    if not header:
        return None

    cycle = header.group("cycle")
    level = header.group("level")
    cycle_name = " ".join(header.group("name").split()) or _load_cycle_names().get(cycle)

    parts = [cycle]
    if cycle_name:
        parts.append(cycle_name)
    parts.append(f"{_LEVEL_ORDINALS.get(level, level + 'è')} curs")
    parts.append(f"grup {header.group('group')}")

    year = _YEAR_PATTERN.search(first_page_text)
    if year:
        parts.append(f"{year.group('start')}-{year.group('end')}")
    return " – ".join(parts)
