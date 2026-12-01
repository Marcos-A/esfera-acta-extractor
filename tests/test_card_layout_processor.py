from __future__ import annotations

from src.card_layout_processor import (
    extract_card_layout_records,
    extract_cycle_code,
    is_card_layout,
)
from src.pdf_processor import _extract_group_code_from_text

# Shaped like the text and tables pdfplumber returns for a 2026-2027 card-layout acta.
CARD_FIRST_PAGE_TEXT = """R/N: X0000/X000
Acta d'avaluació final 2 Curs acadèmic 2026-2027
Dades de l'ensenyament
Codi i nom Nivell Codi del grup
CFPM AG11 Gestió Administrativa (àmbit jurídic) 2 CFPM AG11201
Núm. - Identificador de l'alumne/a Cognoms i nom de l'alumne/a QF
Codi - [Hores] - Qprov* - Qual (Conv) MC
"""

HEADER_TABLE = [["Núm. - Identificador de l'alumne/a", "Cognoms i nom de l'alumne/a", "QF", "", ""]]


def _student_table(number: int, name: str, *card_rows: list[str]) -> list[list[str | None]]:
    return [[f"{number}- 1234567890", None, name, None, "", "", ""], *card_rows]


def _records_by_code(records, student: str) -> dict:
    rows = records[records["estudiant"] == student]
    return dict(zip(rows["code"], rows["grade"]))


def test_is_card_layout_detects_the_new_header() -> None:
    assert is_card_layout(CARD_FIRST_PAGE_TEXT)
    assert not is_card_layout("Núm. Identificador Codi (Conv) - Qual MC H")


def test_extract_cycle_code_reads_the_ensenyament_block() -> None:
    assert extract_cycle_code(CARD_FIRST_PAGE_TEXT) == "AG11"


def test_group_code_drops_the_cycle_name_in_both_layouts() -> None:
    assert _extract_group_code_from_text(CARD_FIRST_PAGE_TEXT) == "CFPM_AG11_2_CFPM_AG11201"
    classic = "Codi i nom Nivell Codi del grup\nCFPM AG11 1 CFPM AG11101\n"
    assert _extract_group_code_from_text(classic) == "CFPM_AG11_1_CFPM_AG11101"


def test_card_records_rebuild_classic_codes_and_grades() -> None:
    table = _student_table(
        1,
        "Exemple Prova, Alumne",
        [
            "0437 - [165] - 6* - PQ (2)\n01EM [66]\n01RA - A9\n02RA - A) A7\n03RA",
            "0441 - [132] - 7* - A6 (2)\n01EM [66] - A) A10\n01RA - NA",
            "1710 - [66]\n01RA - PDT\n02RA - RN",
        ],
        ["C004 - [66] - 8 (1)\n01RA - A) A8", "", ""],
    )

    records = extract_card_layout_records([[HEADER_TABLE, table]], "AG11")
    grades = _records_by_code(records, "Exemple Prova, Alumne")

    assert grades == {
        "0437_AG11": "PQ",
        "0437_AG11_01EM": "",
        "0437_AG11_01RA": 9,
        "0437_AG11_02RA": 7,
        "0437_AG11_03RA": "",
        "0441_AG11": 6,
        "0441_AG11_01EM": 10,
        "0441_AG11_01RA": "NA",
        "1710_AG11": "",
        "1710_AG11_01RA": "PDT",
        "1710_AG11_02RA": "RN",
        "C004_AG11": 8,
        "C004_AG11_01RA": 8,
    }


def test_card_records_follow_students_and_cards_across_page_breaks() -> None:
    first_page = [HEADER_TABLE, _student_table(1, "Primer, Alumne", ["0156 - [66] - 7 (1)\n01RA - A7\n02RA"])]
    # The card continues at the top of the next page without its MP header.
    continuation = [[["03RA - A5\n04RA", "0437 - [165] - PQ (1)\n01RA - A6"]]]
    second_student = [HEADER_TABLE, _student_table(2, "Segon, Alumne", ["0156 - [66] - 5 (1)\n01RA - A5"])]

    records = extract_card_layout_records([first_page, continuation, second_student], "AG11")

    assert _records_by_code(records, "Primer, Alumne") == {
        "0156_AG11": 7,
        "0156_AG11_01RA": 7,
        "0156_AG11_02RA": "",
        "0156_AG11_03RA": 5,
        "0156_AG11_04RA": "",
        "0437_AG11": "PQ",
        "0437_AG11_01RA": 6,
    }
    assert _records_by_code(records, "Segon, Alumne") == {"0156_AG11": 5, "0156_AG11_01RA": 5}
