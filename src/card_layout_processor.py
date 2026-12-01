"""
Parser for the "card" acta layout that Esfer@ introduced in 2026-2027.

The classic layout prints one row per student with long codes such as
``0437_AG11_01RA (1) - A7``. The card layout instead prints one student per page and a
grid of MP cards below the student header, using short codes inside each card:

    1- 1234567890 | Exemple Prova, Alumne
    0437 - [165] - 6* - PQ (2)      <- MP code - [hours] - provisional* - grade (conv)
    01EM [66]                       <- company stay (EM) with its hours, optionally "- grade"
    01RA - A9                       <- RA grade
    02RA - A) A7                    <- "A)" marks a grade assessed in an earlier session
    03RA                            <- not graded yet

The cycle code (``AG11``) only appears in the page header, so this parser rebuilds the
long classic codes (``0437_AG11``, ``0437_AG11_01RA``, ``0437_AG11_01EM``). That keeps
the rest of the pipeline (pivoting, workbook layout, summaries) shared by both layouts.
"""

from __future__ import annotations

import re

import pandas as pd

from .grade_processor import normalize_grade

# Header printed above the card grid on every student page.
CARD_LAYOUT_MARKER = re.compile(r"Codi\s*-\s*\[Hores\]\s*-\s*Qprov", re.IGNORECASE)

# "1- 1234567890" (row number and student identifier) in the first cell of a student row.
_STUDENT_ID_CELL = re.compile(r"^\s*\d+\s*-\s*\d+\s*$")

# "0437 - [165] - 6* - PQ (2)", "1710 - [66]" or "C004 - []". The provisional grade
# (Qprov*) is informative only; the final grade (Qual) is what the workbook shows.
_MP_HEADER = re.compile(
    r"""
    ^(?P<mp>[A-Z0-9]{3,5})
    \s*-\s*\[\s*\d*\s*\]
    (?:\s*-\s*(?P<qprov>[A-Z]?\d{1,2}(?:[.,]\d+)?)\*)?
    (?:\s*-\s*(?P<grade>[A-Z]{1,4}\d{0,2}|\d{1,2})\s*\(\d+\))?
    \s*$
    """,
    re.VERBOSE,
)

# "01RA", "01RA - A9", "01RA - A) A7", "01EM [66]", "01EM [66] - A) A10", "01EM".
_ITEM_LINE = re.compile(
    r"""
    ^(?P<num>\d{1,2})\s*(?P<kind>RA|EM)
    (?:\s*\[\s*\d*\s*\])?
    (?:\s*-\s*(?:A\)\s*)?(?P<grade>[A-Z]{1,4}\d{0,2}|\d{1,2}))?
    \s*$
    """,
    re.VERBOSE,
)


def is_card_layout(first_page_text: str) -> bool:
    """Return True when the first page uses the card layout."""
    return bool(CARD_LAYOUT_MARKER.search(first_page_text or ""))


def extract_cycle_code(first_page_text: str) -> str | None:
    """
    Return the cycle code (e.g. 'AG11') from the 'Dades de l'ensenyament' block.

    The value follows the family prefix ('CFPM', 'CFPS', ...) and is the suffix used by
    every MP code in the classic layout (``0437_AG11``).
    """
    match = re.search(r"\bCF[A-Z]{2}\s+([A-Z0-9]{4})\b", first_page_text or "")
    return match.group(1) if match else None


def extract_card_layout_records(
    pages_tables: list[list[list[list[str | None]]]],
    cycle_code: str,
) -> pd.DataFrame:
    """
    Turn the card-layout tables of every page into long-form grade records.

    ``pages_tables`` holds, per page, the tables pdfplumber found. The result has the
    same ``estudiant``/``code``/``grade`` columns as the classic regex extraction, with
    an empty-string grade for items not graded yet so their columns still appear.
    """
    records: list[dict] = []
    student: str | None = None
    current_mp: str | None = None

    for tables in pages_tables:
        for table in tables:
            for row in table:
                cells = [cell for cell in row if cell is not None]
                if not cells:
                    continue

                if _STUDENT_ID_CELL.match(cells[0]):
                    student = _student_name(cells)
                    current_mp = None
                    continue
                if student is None:
                    # Header tables ("Núm. - Identificador ...") and anything before the
                    # first student carry no grades.
                    continue

                for cell in cells:
                    current_mp = _parse_card(cell, student, cycle_code, current_mp, records)

    return pd.DataFrame(records, columns=["estudiant", "code", "grade"])


def _student_name(cells: list[str]) -> str:
    """Return the student name: the first non-empty cell after the identifier cell."""
    for cell in cells[1:]:
        name = re.sub(r"\s+", " ", cell).strip()
        if name:
            return name
    return cells[0].strip()


def _parse_card(
    cell: str,
    student: str,
    cycle_code: str,
    current_mp: str | None,
    records: list[dict],
) -> str | None:
    """
    Append the records found in one MP card and return the MP the card ends in.

    A card cut by a page break continues at the top of the next page without its MP
    header, so lines before any header are attributed to ``current_mp``.
    """
    for raw_line in cell.split("\n"):
        line = raw_line.strip()
        if not line:
            continue

        header = _MP_HEADER.match(line)
        if header:
            current_mp = header.group("mp")
            records.append({
                "estudiant": student,
                "code": f"{current_mp}_{cycle_code}",
                "grade": normalize_grade(header.group("grade") or ""),
            })
            continue

        item = _ITEM_LINE.match(line)
        if item and current_mp:
            records.append({
                "estudiant": student,
                "code": f"{current_mp}_{cycle_code}_{int(item.group('num')):02d}{item.group('kind')}",
                "grade": normalize_grade(item.group("grade") or ""),
            })
    return current_mp
