"""
PDF processing module for extracting and processing tables from Esfer@ grade reports.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

import pdfplumber
import pandas as pd

from .acta_naming import build_acta_display_name
from .card_layout_processor import (
    extract_card_layout_records,
    extract_cycle_code,
    is_card_layout,
)

CLASSIC_LAYOUT = "classic"
CARD_LAYOUT = "card"

_DEFAULT_TABLE_OPTS = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 3,
}


@dataclass
class ActaContents:
    """
    Everything the conversion pipeline needs from one acta PDF.

    Classic actas yield one DataFrame per page in ``tables``; card-layout actas are
    parsed straight into long-form ``records`` (estudiant, code, grade).
    """
    group_code: str
    layout: str
    # Readable name for the exported workbook; None when the header cannot be parsed.
    display_name: str | None = None
    tables: list[pd.DataFrame] = field(default_factory=list)
    records: pd.DataFrame | None = None


def extract_tables(pdf_path: str, table_opts: dict = None) -> list[pd.DataFrame]:
    """
    Extract all tables from a PDF, one DataFrame per table found.

    The default pdfplumber settings are tuned for Esfer@ reports, which use visible
    table lines and benefit from a small snap tolerance.
    """
    _group_code, tables = extract_group_code_and_tables(pdf_path, table_opts)
    return tables


def extract_group_code(pdf_path: str) -> str:
    """
    Extract the group code that appears under 'Codi del grup' in the first page.
    Returns the code with underscores instead of spaces.
    """
    group_code, _tables = extract_group_code_and_tables(pdf_path)
    return group_code


def extract_group_code_and_tables(
    pdf_path: str,
    table_opts: dict | None = None,
) -> tuple[str, list[pd.DataFrame]]:
    """
    Extract the group code and all classic-layout tables in one PDF pass.
    """
    contents = extract_acta(pdf_path, table_opts)
    return contents.group_code, contents.tables


def extract_acta(pdf_path: str, table_opts: dict | None = None) -> ActaContents:
    """
    Open the PDF once, detect its layout and extract what the pipeline needs.

    The conversion pipeline needs both the first-page metadata and the page tables, so
    opening the PDF only once avoids duplicate parsing work.
    """
    if table_opts is None:
        table_opts = _DEFAULT_TABLE_OPTS

    with pdfplumber.open(pdf_path) as pdf:
        first_page_text = (pdf.pages[0].extract_text() or "") if pdf.pages else ""
        group_code = _extract_group_code_from_text(first_page_text)
        display_name = build_acta_display_name(first_page_text)

        if is_card_layout(first_page_text):
            cycle_code = extract_cycle_code(first_page_text)
            if not cycle_code:
                raise ValueError("No s'ha trobat el codi del cicle a la capçalera de l'acta.")
            # Each student page holds a small header table and the card grid, so all
            # tables are kept; the card parser ignores the ones without grades.
            pages_tables = [page.extract_tables(table_opts) for page in pdf.pages]
            records = extract_card_layout_records(pages_tables, cycle_code)
            return ActaContents(
                group_code=group_code,
                layout=CARD_LAYOUT,
                records=records,
                display_name=display_name,
            )

        tables: list[pd.DataFrame] = []
        for page in pdf.pages:
            # The classic pipeline expects the main student table from each page. Pages
            # without a detectable table are simply skipped.
            raw = page.extract_table(table_opts)
            if not raw:
                continue
            headers, *rows = raw
            tables.append(pd.DataFrame(rows, columns=headers))

    return ActaContents(
        group_code=group_code,
        layout=CLASSIC_LAYOUT,
        tables=tables,
        display_name=display_name,
    )


def _extract_group_code_from_text(text: str) -> str:
    """
    Extract the group code from the first-page text block.

    The result looks like 'CFPM_AG11_1_CFPM_AG11101' (cycle, level, group). Newer actas
    also print the cycle name between the cycle code and the level, which is dropped so
    both layouts produce the same file names.
    """
    structured = re.search(
        r"\b(?P<family>CF[A-Z]{2})\s+(?P<cycle>[A-Z0-9]{4})\b.*?"
        r"\b(?P<level>\d)\s+(?P=family)\s+(?P=cycle)(?P<suffix>\d+)\b",
        text,
        flags=re.DOTALL,
    )
    if structured:
        family, cycle = structured.group("family"), structured.group("cycle")
        level, suffix = structured.group("level"), structured.group("suffix")
        return f"{family}_{cycle}_{level}_{family}_{cycle}{suffix}"

    lines = text.split('\n')
    for index, line in enumerate(lines):
        # Esfer@ prints the label on one line and the actual value on the next line.
        if 'Codi del grup' in line and index + 1 < len(lines):
            group_code = lines[index + 1].strip()
            return group_code.replace(' ', '_')
    return 'unknown_group'
