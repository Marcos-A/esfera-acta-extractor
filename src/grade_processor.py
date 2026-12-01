"""
Grade processing module for handling RA and EM records.
"""

import re
import unicodedata

import pandas as pd


def extract_records(
    melted: pd.DataFrame,
    name_col: str,
    entry_pattern: re.Pattern
) -> pd.DataFrame:
    """
    Extract RA, EM or MP code & grade pairs from each entry via regex.
    Transforms grades:
    - ‘A#’ grades (e.g. 'A7') are converted to the integer 7
    - Purely numeric grades (e.g. '8') are converted to the integer 8
    - Other grades (PDT, EP, NA, etc.) are kept as strings
    """
    rows = []
    name_col_index = melted.columns.get_loc(name_col)
    entry_index = melted.columns.get_loc('entry')

    for row in melted.itertuples(index=False, name=None):
        student_name = row[name_col_index]
        entry_value = row[entry_index]
        # One text cell can contain multiple code/grade pairs, so regex extraction
        # yields zero, one, or many output rows for the same input record.
        for code, grade in entry_pattern.findall(entry_value):
            # Normalize whitespace in code
            code = re.sub(r"\s+", "", code)
            rows.append({
                'estudiant': student_name,
                'code': code,
                'grade': normalize_grade(grade)
            })
    df = pd.DataFrame(rows)
    return df


def normalize_grade(grade: str) -> int | str:
    """
    Convert an Esfer@ grade token into the value written to Excel.

    Numeric grades stay numeric so Excel formulas and sorting behave naturally:
    'A7' -> 7 and '8' -> 8. Status markers ('PDT', 'EP', 'NA', 'PQ', 'RN', ...) and
    missing grades ('') are kept as strings.
    """
    if grade.startswith('A') and grade[1:].isdigit():
        return int(grade[1:])
    if grade.isdigit():
        return int(grade)
    return grade


def extract_mp_codes(records: pd.DataFrame) -> list[str]:
    """
    Extract unique MP codes from RA codes.

    RA records are the most reliable place to discover the MP structure because every
    detailed assessment line includes its parent MP prefix.
    """
    mp_pattern = re.compile(r'^([A-Za-z0-9]+)_')
    mp_codes = records['code'].str.extract(mp_pattern, expand=False)
    return sorted(mp_codes.unique().tolist())


def find_mp_codes_with_em(melted: pd.DataFrame, mp_codes: list[str]) -> list[str]:
    """
    Find which MP codes have associated EM entries
    (stops searching once all MP codes have been checked).
    """
    em_entry_pattern = re.compile(
        r"""
        (?P<code>[A-Za-z0-9]{3,5}               # MP code format
        _               
        [A-Za-z0-9 ]{4,5}                       # CF code format (allow spaces)
        _                       
        \d(?:\s*\d)EM)                          # EM
        \s\(\d\)                                # round (convocatòria)
        """,
        flags=re.IGNORECASE | re.VERBOSE
    )
    
    mp_with_em = set()
    mp_code_set = set(mp_codes)
    mp_pattern = re.compile(r'^([A-Za-z0-9]+)_')
    
    # Stop early once every known MP has been matched. This keeps large ZIP batches fast.
    for entry in melted['entry']:
        # Check if entry contains any EM pattern
        if 'EM' not in str(entry):
            continue
            
        # Extract MP codes from EM entries
        for code in em_entry_pattern.findall(str(entry)):
            code_no_space = re.sub(r"\s+", "", code)
            mp_match = mp_pattern.match(code_no_space)
            if mp_match:
                mp_code = mp_match.group(1)
                if mp_code in mp_code_set:
                    mp_with_em.add(mp_code)
                    
        # If we've found EM entries for all MP codes, we can stop
        if len(mp_with_em) == len(mp_codes):
            break
            
    return sorted(list(mp_with_em))


def sort_records(df: pd.DataFrame) -> pd.DataFrame:
    """
    Clean student names and sort records in a predictable order.
    """
    def _student_sort_key(series: pd.Series) -> pd.Series:
        """
        Build a Spanish-friendly key that ignores accents but keeps n/ñ ordering.
        """
        normalized = (
            series.fillna("")
            .str.casefold()
            .str.replace("ñ", "nz", regex=False)
        )
        return normalized.map(
            lambda value: "".join(
                char
                for char in unicodedata.normalize("NFD", value)
                if unicodedata.category(char) != "Mn"
            )
        )

    # Normalizing embedded line breaks here keeps later pivoting deterministic even if
    # the PDF extractor preserved the original wrapped text layout.
    df['estudiant'] = df['estudiant'].str.replace(r"\s*\n\s*", ' ', regex=True).str.strip()
    df = df.sort_values(
        by=['estudiant', 'code'],
        key=lambda c: _student_sort_key(c) if c.name == 'estudiant' else c.str.casefold()
    ).reset_index(drop=True)
    return df
