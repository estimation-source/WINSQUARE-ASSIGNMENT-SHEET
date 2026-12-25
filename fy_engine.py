from datetime import date, datetime
import re

FY_LABEL_RE = re.compile(r"^(\d{2})-(\d{2})$")


def get_indian_fy(ref_date: date | None = None) -> tuple[str, date, date]:
    """Predict Indian Financial Year (April-March) for a given or current date."""
    d = ref_date or datetime.now().date()
    start_year = d.year if d.month >= 4 else d.year - 1
    end_year = start_year + 1
    label = f"{start_year % 100:02d}-{end_year % 100:02d}"
    return label, date(start_year, 4, 1), date(end_year, 3, 31)


def get_future_fy_options(count: int = 5, ref_date: date | None = None) -> list[str]:
    """Generate current FY plus upcoming FY labels dynamically."""
    d = ref_date or datetime.now().date()
    base_start = d.year if d.month >= 4 else d.year - 1
    return [
        f"{(base_start + i) % 100:02d}-{(base_start + i + 1) % 100:02d}"
        for i in range(count)
    ]


def fy_to_date_range(fy_label: str, ref_date: date | None = None) -> tuple[date, date]:
    """Convert FY label like '27-28' to (2027-04-01, 2028-03-31)."""
    match = FY_LABEL_RE.match((fy_label or "").strip())
    if match:
        start_year = 2000 + int(match.group(1))
        end_year = 2000 + int(match.group(2))
        return date(start_year, 4, 1), date(end_year, 3, 31)
    _, start_d, end_d = get_indian_fy(ref_date)
    return start_d, end_d


def build_assignment_filename(fy_label: str, prefix: str = "ASSIGNMENT SHEET") -> str:
    return f"{prefix} (FY {fy_label}).xlsx"
