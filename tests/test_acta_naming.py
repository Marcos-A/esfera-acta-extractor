from __future__ import annotations

from src.acta_naming import build_acta_display_name
from src.conversion_service import _workbook_name

CARD_HEADER = """R/N: Y0373/Y508
Acta d'avaluació final 2 Curs acadèmic 2026-2027
Dades de l'ensenyament
Codi i nom Nivell Codi del grup
CFPM AG11 Gestió Administrativa (àmbit jurídic) 2 CFPM AG11201
"""

CLASSIC_HEADER = """R/N: Y0373/Y508
Acta d'avaluació final Curs acadèmic 2024/2025
Dades de l'ensenyament
Codi i nom Nivell Codi del grup
CFPM IC10 1 CFPM IC10104
"""


def test_card_layout_uses_the_cycle_name_printed_in_the_acta() -> None:
    assert build_acta_display_name(CARD_HEADER) == (
        "AG11 – Gestió Administrativa (àmbit jurídic) – 2n curs – grup 201 – 2026-27"
    )


def test_classic_layout_looks_the_cycle_name_up() -> None:
    assert build_acta_display_name(CLASSIC_HEADER) == (
        "IC10 – Sistemes Microinformàtics i Xarxes – 1r curs – grup 104 – 2024-25"
    )


def test_unknown_cycle_keeps_the_codes_and_unreadable_header_gives_none() -> None:
    unknown = CLASSIC_HEADER.replace("IC10", "ZZ99")
    assert build_acta_display_name(unknown) == "ZZ99 – 1r curs – grup 104 – 2024-25"
    assert build_acta_display_name("no header here") is None


def test_workbook_names_stay_unique_within_a_batch() -> None:
    reserved: set[str] = set()
    assert _workbook_name("AGB0 – grup 101", reserved) == "AGB0 – grup 101.xlsx"
    assert _workbook_name("agb0 – GRUP 101", reserved) == "agb0 – GRUP 101-1.xlsx"
    assert _workbook_name("AGB0 – grup 101", None) == "AGB0 – grup 101.xlsx"
