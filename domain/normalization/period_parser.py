"""
Normalization utility for BPS Period labels and dates.
Converts Indonesian month labels like 'Juli 2026' into standard '2026-07' and vice versa.
"""

import re
from typing import Tuple, Optional

INDONESIAN_MONTHS = {
    "januari": "01", "jan": "01",
    "februari": "02", "feb": "02",
    "maret": "03", "mar": "03",
    "april": "04", "apr": "04",
    "mei": "05",
    "juni": "06", "jun": "06",
    "juli": "07", "jul": "07",
    "agustus": "08", "agu": "08", "agt": "08",
    "september": "09", "sep": "09",
    "oktober": "10", "okt": "10",
    "november": "11", "nov": "11",
    "desember": "12", "des": "12",
}

MONTH_NUMBER_TO_NAME = {
    "01": "Januari", "02": "Februari", "03": "Maret", "04": "April",
    "05": "Mei", "06": "Juni", "07": "Juli", "08": "Agustus",
    "09": "September", "10": "Oktober", "11": "November", "12": "Desember"
}


def parse_period_string(raw_text: str) -> Optional[Tuple[str, str]]:
    """
    Parses a string like 'Juli 2026', 'juli  2026', '2026-07', '2026-07-01'.
    Filters out comparison/difference headers like 'Mei 2026-April 2026' or 'Juli-Juni'.
    Returns (period_code, period_label), e.g. ('2026-07', 'Juli 2026').
    """
    if not raw_text:
        return None
    s = str(raw_text).strip().lower()

    # Reject comparison headers with two months, two years, or hyphenated expressions
    # e.g., 'mei 2026-mei 2025', 'mei 2026-april 2026', 'juli 2025-juli 2024', 'perubahan', 'selisih'
    if "perubahan" in s or "selisih" in s or "diff" in s:
        return None

    # Reject if contains more than one 4-digit year (e.g. '2026' and '2025')
    if len(re.findall(r'\b(20\d{2})\b', s)) > 1:
        return None

    # Reject if contains a hyphen between words or dates (except standard ISO YYYY-MM)
    if '-' in s and not re.match(r'^\d{4}-\d{2}', s):
        return None

    # Count total month occurrences across the entire string (not just distinct month keys)
    total_month_mentions = sum(len(re.findall(r'\b' + m + r'\b', s)) for m in INDONESIAN_MONTHS)
    if total_month_mentions > 1:
        return None

    # Check ISO format YYYY-MM or YYYY-MM-DD
    iso_match = re.match(r"^(\d{4})[-/](\d{1,2})(?:[-/]\d{1,2})?", s)
    if iso_match:
        year, month = iso_match.groups()
        month_str = f"{int(month):02d}"
        month_name = MONTH_NUMBER_TO_NAME.get(month_str, month_str)
        return f"{year}-{month_str}", f"{month_name} {year}"

    # Check Indonesian text e.g. "Juli 2026" or "Juli  2026"
    for m_name, m_num in INDONESIAN_MONTHS.items():
        if re.search(r'\b' + m_name + r'\b', s):
            year_match = re.search(r"\b(20\d{2})\b", s)
            if year_match:
                year = year_match.group(1)
                proper_name = MONTH_NUMBER_TO_NAME[m_num]
                return f"{year}-{m_num}", f"{proper_name} {year}"

    return None


def get_previous_month(period_code: str) -> str:
    """Returns T-1 period code, e.g. '2026-07' -> '2026-06'"""
    parts = period_code.split("-")
    year = int(parts[0])
    month = int(parts[1])
    if month == 1:
        return f"{year - 1}-12"
    else:
        return f"{year}-{month - 1:02d}"


def get_previous_year(period_code: str) -> str:
    """Returns T-12 period code, e.g. '2026-07' -> '2025-07'"""
    parts = period_code.split("-")
    year = int(parts[0])
    month = parts[1]
    return f"{year - 1}-{month}"


def get_period_label(period_code: str) -> str:
    """Converts '2026-07' -> 'Juli 2026'"""
    parts = period_code.split("-")
    year = parts[0]
    month = parts[1]
    m_name = MONTH_NUMBER_TO_NAME.get(month, month)
    return f"{m_name} {year}"
