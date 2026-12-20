"""Read prefectural billing counts from Japan's NDB Open Data."""
import csv
import math
import re
from pathlib import Path

from openpyxl import load_workbook

PREFECTURES = """北海道 青森県 岩手県 宮城県 秋田県 山形県 福島県 茨城県 栃木県 群馬県
埼玉県 千葉県 東京都 神奈川県 新潟県 富山県 石川県 福井県 山梨県 長野県 岐阜県 静岡県
愛知県 三重県 滋賀県 京都府 大阪府 兵庫県 奈良県 和歌山県 鳥取県 島根県 岡山県 広島県
山口県 徳島県 香川県 愛媛県 高知県 福岡県 佐賀県 長崎県 熊本県 大分県 宮崎県 鹿児島県 沖縄県""".split()


def _cell(value):
    if value is None or isinstance(value, float) and math.isnan(value):
        return None, "missing"
    text = str(value).strip()
    if not text:
        return None, "missing"
    if text in {"-", "‐", "－", "―", "*"}:
        return None, "suppressed"
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    if not re.fullmatch(r"[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+", text):
        raise ValueError(f"Unrecognized count {value!r}")
    n = int(text.replace(",", ""))
    return n, "numeric" if n else "zero"


def _calendar_year(token):
    if token.startswith("H"):
        return 1988 + int(token[1:])
    if token.startswith("R"):
        return 2018 + int(token[1:])
    return int(token)


def _layout(rows, year):
    headers = []
    for number, row in enumerate(rows, 1):
        cells = ["".join(str(x or "").split()) for x in row]
        period = re.search(
            r"診療年月[：:]([HR][0-9]{1,2}|[0-9]{4})年0?4月[～〜~]"
            r"([HR][0-9]{1,2}|[0-9]{4})年0?3月", cells[0]
        )
        if period:
            first, last = map(_calendar_year, period.groups())
            if last != first + 1:
                raise ValueError(f"Expected one fiscal year, found {period.group()}")
            if year is not None and first != year:
                raise ValueError(f"Workbook period {period.group()} conflicts with FY{year}")
            year = first
        if "北海道" in cells:
            start = cells.index("北海道")
            if cells[start:start+47] != PREFECTURES or sum(x in PREFECTURES for x in cells) != 47:
                raise ValueError("Expected all 47 prefectures in standard order")
            if not headers or any("患者数" in x for x in headers):
                raise ValueError("Expected billing counts (算定回数)")
            codes = [i for i, x in enumerate(headers) if x == "診療行為コード"]
            totals = [i for i, x in enumerate(headers) if x.startswith("総計")]
            if len(codes) == len(totals) == 1:
                if year is None:
                    raise ValueError("Cannot determine the fiscal year. Specify fiscal_year.")
                return number, codes[0], totals[0], start, headers, year
            break
        headers = cells
        if number >= 12:
            break
    raise ValueError("Unsupported prefectural table layout")


def _extract(sheet, source, year, wanted):
    rows = sheet.values
    offset, code_col, total_col, start, headers, year = _layout(rows, year)
    name_col = headers.index("診療行為") if "診療行為" in headers else None
    class_col = headers.index("分類コード") if "分類コード" in headers else None
    # Add-on sheets sometimes leave the two classification headings blank.
    if headers[:4] == ["加算", "", "", "診療行為コード"]:
        class_col = 1
    classification = None
    for number, row in enumerate(rows, offset + 1):
        code = str(row[code_col]).strip()
        # Read group headings before filtering for the requested procedures.
        if not re.fullmatch(r"[0-9]{9}", code):
            classification = None
            continue
        label = str(row[class_col] or "").strip() if class_col is not None else ""
        # A new section or classification name ends the preceding group.
        if class_col is not None and any(
            str(row[i] or "").strip() for i in range(code_col) if i != class_col
        ):
            classification = None
        if label:
            classification = label
        if code not in wanted:
            continue
        try:
            total, national_status = _cell(row[total_col])
            cells = [_cell(x) for x in row[start:start+47]]
            subtotal = sum(n or 0 for n, _ in cells)
            # A dash can cover zero, even when the national total is published.
            complete = all(n is not None for n, _ in cells)
            if total is not None and (subtotal > total or (complete and subtotal != total)):
                raise ValueError("Inconsistent national total")
        except ValueError as error:
            raise ValueError(f"row {number}, code {code}: {error}") from error
        for i, (count, status) in enumerate(cells):
            yield dict(fiscal_year=year, procedure_code=code,
                       procedure_name=row[name_col] if name_col is not None else None,
                       classification_code=classification,
                       classification_inherited=bool(classification and not label),
                       sheet=sheet.title,
                       prefecture_code=f"{i+1:02}", prefecture=PREFECTURES[i],
                       count=count, status=status, national_total=total,
                       national_status=national_status,
                       source=source, source_row=number)


def read_counts(path, *, codes, fiscal_year=None, sheets=None):
    """Return one dictionary per matched workbook row and prefecture."""
    if fiscal_year is not None and (type(fiscal_year) is not int or not 1900 <= fiscal_year <= 2100):
        raise ValueError("Specify a four-digit fiscal year")
    try:
        wanted = {codes} if isinstance(codes, str) else set(codes)
    except TypeError as error:
        raise ValueError("Provide nine-digit procedure codes as strings") from error
    if not wanted or any(not isinstance(c, str) or not re.fullmatch(r"[0-9]{9}", c)
                         for c in wanted):
        raise ValueError("Provide nine-digit procedure codes as strings")
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        names = book.sheetnames if sheets is None else (
            [sheets] if isinstance(sheets, str) else list(sheets))
        if not names or len(names) != len(set(names)):
            raise ValueError("Select distinct sheets")
        unknown = set(names) - set(book.sheetnames)
        if unknown:
            raise ValueError(f"Unknown sheets {unknown}. Available sheets: {book.sheetnames}")
        records = []
        for name in names:
            try:
                records.extend(_extract(book[name], Path(path).name, fiscal_year, wanted))
            except ValueError as error:
                raise ValueError(f"{path} [{name}]: {error}") from error
        if len({r["fiscal_year"] for r in records}) > 1:
            raise ValueError("Matched sheets cover different fiscal years")
        absent = wanted - {r["procedure_code"] for r in records}
        if absent:
            raise ValueError(f"{path}: no rows for {sorted(absent)}")
        return records
    finally:
        book.close()


def combine_counts(records):
    """Sum explicitly selected, disjoint components for one prefecture and year."""
    rows = list(records)
    if len({(r["fiscal_year"], r["prefecture_code"]) for r in rows}) != 1:
        raise ValueError("Expected one year and prefecture")
    if len({(r["source"], r["sheet"], r["source_row"]) for r in rows}) != len(rows):
        raise ValueError("Duplicate source row")
    known = [r["count"] for r in rows if r["count"] is not None]
    hidden = sum(r["status"] == "suppressed" for r in rows)
    missing = sum(r["status"] == "missing" for r in rows)
    return dict(count=None if hidden or missing else sum(known),
                published_subtotal=sum(known) if known else None,
                n_suppressed=hidden, n_missing=missing)


def write_csv(records, path):
    """Write UTF-8 CSV. Unobserved counts are empty fields."""
    rows = iter(records)
    first = next(rows, None)
    if first is None:
        raise ValueError("No records")
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(first))
        writer.writeheader()
        writer.writerow(first)
        writer.writerows(rows)


def to_dataframe(records):
    """Convert counts to a pandas DataFrame with nullable integers."""
    import pandas as pd
    return pd.DataFrame.from_records(records).astype(
        {"count": "Int64", "national_total": "Int64"})
