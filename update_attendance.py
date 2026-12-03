"""Restore fair-time Majors and School_Year without removing attendance rows.

Every original visit is retained, including repeated visits on the same day.
Supports .xlsx and .csv.

Edit SETTINGS below, then run: python update_attendance.py
Excel support requires: python -m pip install openpyxl
"""

from collections import Counter, defaultdict
from pathlib import Path
import csv
import math
import posixpath
import re
import shutil
import sys
from xml.etree import ElementTree
from xml.parsers import expat
from xml.sax.saxutils import escape
from zipfile import ZipFile


# ------------ CHANGE THESE SETTINGS FOR EACH SESSION ------------
OLD_FILE = "Career Fair Attendance_2.xlsx"
NEW_FILE = "Fixed_Fall-2023/Fall_2023_Day-4.csv"
OUTPUT_FILE = "Career Fair Attendance_1.xlsx"
YEAR = 2023
SEASON = "Fall"  # For example: Fall, Spring, Summer
DAY = "Day 4"  # Day 1, Day 2, Day 3, Day 4; use None to update all days.

# None uses the first worksheet. CSV files ignore these settings.
OLD_SHEET = None
NEW_SHEET = None
HEADER_ROW = 1  # Excel row number; headers must be row 1 for CSV.
# ---------------------------------------------------------------

# Headers are used instead of fixed letters, so reordered columns also work.
# Change a value below if the header in your file is different.
OLD_COLUMNS = {
    "season": "Season",
    "year": "Year",
    "day": "Day",  # C; used to select visits, never changed
    "username": "Username",  # K in your old file
    "first": "First Name",  # E
    "last": "Last Name",  # F
    "major": "Majors",  # N
    "school": "School_Year",  # O
}
NEW_COLUMNS = {
    "username": "Username",  # H in the new file (not Attendee ID in A)
    "first": "First Name",  # B
    "last": "Last Name",  # C
    "school": "School Year",  # K; old file uses School_Year
    "major": "Majors",  # J
}

REPORT_FIELDS = [
    "old_row", "season", "year", "day", "username", "first_name", "last_name",
    "source_rows", "status", "details", "previous_school_year",
    "result_school_year", "previous_major", "result_major",
]


def normalize(value):
    """Ignore capitalization and leading/trailing/repeated whitespace."""
    return " ".join(str(value).split()).casefold() if value is not None else ""


def normalize_year(value):
    # Excel may store 2024 as a number, including 2024.0.
    text = normalize(value)
    return text[:-2] if text.endswith(".0") else text


def normalize_day(value):
    """Match Day 1 / Day1 / 1 / 1.0; also allow exact weekday or date labels."""
    text = normalize(value)
    number = re.fullmatch(r"(?:day\s*)?([0-9]+)(?:\.0+)?", text)
    return f"day {int(number.group(1))}" if number else text


def column_indexes(headers, mapping, optional_fields=()):
    positions = defaultdict(list)
    for index, header in enumerate(headers):
        positions[normalize(header)].append(index)
    result = {}
    for field, header in mapping.items():
        matches = positions[normalize(header)]
        if not matches and field in optional_fields:
            continue
        if len(matches) != 1:
            raise ValueError(
                f"Expected exactly one column named {header!r}; found {len(matches)}. "
                "Check the header row and column settings."
            )
        result[field] = matches[0]
    return result


def excel_column(number):
    letters = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def cell_xml(address, value, opening_tag=None, prefix=b""):
    """Encode one value while retaining the existing cell's style attributes."""
    if opening_tag is None:
        tag = b"<" + prefix + b'c r="' + address.encode("ascii") + b'"'
    else:
        tag = opening_tag.rstrip()[:-1].rstrip().removesuffix(b"/").rstrip()
        tag = re.sub(rb"\s+t\s*=\s*(?:\"[^\"]*\"|'[^']*')", b"", tag)
    qualified_name = re.match(rb"<([^\s/>]+)", tag).group(1)
    prefix = qualified_name.rsplit(b":", 1)[0] + b":" if b":" in qualified_name else b""
    if isinstance(value, str):
        if len(value) > 32767 or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", value):
            raise ValueError(f"Invalid or overlong Excel text at {address}.")
        text = escape(value).replace("\r", "&#13;").encode("utf-8")
        body = (b' t="inlineStr"><' + prefix + b'is><' + prefix +
                b't xml:space="preserve">' + text + b'</' + prefix + b't></' + prefix + b'is>')
    elif isinstance(value, bool):
        body = b' t="b"><' + prefix + b'v>' + (b"1" if value else b"0") + b'</' + prefix + b'v>'
    elif isinstance(value, (int, float)) and math.isfinite(value):
        body = b' t="n"><' + prefix + b'v>' + str(value).encode("ascii") + b'</' + prefix + b'v>'
    else:
        raise ValueError(f"Unsupported school-year/major value at {address}: {type(value).__name__}")
    return tag + body + b'</' + qualified_name + b'>'


def patch_worksheet(xml, changes, header_row):
    """Replace only selected cell bytes; keep every other cell and cached result.

    Parsing locates the byte spans. The surrounding XML is copied verbatim,
    including namespace declarations, formulas, cached values, and extensions.
    """
    wanted = defaultdict(dict)
    for row_index, column_index, value in changes:
        row_number = header_row + row_index + 1
        column_number = column_index + 1
        wanted[row_number][column_number] = (f"{excel_column(column_number)}{row_number}", value)
    if not wanted:
        return xml
    namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    parser = expat.ParserCreate(namespace_separator="}")
    edits, seen = [], set()
    pending, capture, row_prefix = None, None, b""
    tag_pattern = re.compile(rb"<(?:[^\"'>]|\"[^\"]*\"|'[^']*')*>")

    def opening_at(start):
        # A quoted attribute can contain '>', so finding the next '>' is unsafe.
        match = tag_pattern.match(xml, start)
        if match is None:
            raise ValueError("Could not read an Excel cell or row opening tag.")
        return match.group(0)

    def start_element(name, attributes):
        nonlocal pending, capture, row_prefix
        offset = parser.CurrentByteIndex
        if name == namespace + "row":
            row_number = int(attributes.get("r", "0"))
            pending = dict(wanted[row_number]) if row_number in wanted else None
            if pending is not None:
                seen.add(row_number)
                qname = re.match(rb"<([^\s/>]+)", opening_at(offset)).group(1)
                row_prefix = qname.rsplit(b":", 1)[0] + b":" if b":" in qname else b""
        elif name == namespace + "c" and pending is not None:
            address = attributes.get("r", "")
            coordinate = re.fullmatch(r"([A-Z]+)([1-9][0-9]*)", address)
            if coordinate is None:
                raise ValueError("An Excel cell is missing a valid address.")
            column_number = 0
            for letter in coordinate.group(1):
                column_number = column_number * 26 + ord(letter) - 64
            for column in sorted(column for column in pending if column < column_number):
                missing_address, value = pending.pop(column)
                edits.append((offset, offset, cell_xml(missing_address, value, prefix=row_prefix)))
            if column_number in pending:
                target_address, value = pending.pop(column_number)
                if address != target_address:
                    raise ValueError("Excel row and cell addresses disagree.")
                capture = (offset, opening_at(offset), address, value)
        elif name == namespace + "f" and capture is not None:
            raise ValueError(
                f"Target cell {capture[2]} contains a formula. Convert Majors/School_Year "
                "to values before updating; helper formulas can remain formulas."
            )

    def end_element(name):
        nonlocal pending, capture
        if name == namespace + "c" and capture is not None:
            start, opening, address, value = capture
            end = (start + len(opening) if opening.rstrip().endswith(b"/>")
                   else xml.index(b">", parser.CurrentByteIndex) + 1)
            edits.append((start, end, cell_xml(address, value, opening)))
            capture = None
        elif name == namespace + "row" and pending is not None:
            for column in sorted(pending):
                address, value = pending[column]
                offset = parser.CurrentByteIndex
                edits.append((offset, offset, cell_xml(address, value, prefix=row_prefix)))
            pending = None

    parser.StartElementHandler = start_element
    parser.EndElementHandler = end_element
    parser.Parse(xml, True)
    if seen != set(wanted):
        raise ValueError("Could not locate all original attendance rows in the workbook.")
    chunks, cursor = [], 0
    for start, end, replacement in sorted(edits, key=lambda edit: (edit[0], edit[1])):
        if start < cursor:
            raise ValueError("Overlapping Excel cell changes detected.")
        chunks.extend((xml[cursor:start], replacement))
        cursor = end
    chunks.append(xml[cursor:])
    return b"".join(chunks)


def save_xlsx_cells(source, output, sheet_name, changes, header_row):
    """Copy the original workbook package and patch just the requested cells.

    Do not use openpyxl.save(): it clears cached results that prepare_data.py
    reads from helper formulas, even if the formula text itself is unchanged.
    """
    if not changes:
        with source.open("rb") as reader, output.open("xb") as writer:
            shutil.copyfileobj(reader, writer)
        return
    with ZipFile(source) as original:
        workbook = ElementTree.fromstring(original.read("xl/workbook.xml"))
        sheets = [element for element in workbook.iter()
                  if element.tag.rsplit("}", 1)[-1] == "sheet" and element.get("name") == sheet_name]
        if len(sheets) != 1:
            raise ValueError(f"Cannot locate original worksheet {sheet_name!r}.")
        relationship_id = sheets[0].get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        relationships = ElementTree.fromstring(original.read("xl/_rels/workbook.xml.rels"))
        relation = next((element for element in relationships if element.get("Id") == relationship_id), None)
        if relation is None or relation.get("TargetMode") == "External":
            raise ValueError("Cannot locate the worksheet inside the Excel file.")
        target = relation.get("Target", "")
        member = (target.lstrip("/") if target.startswith("/")
                  else posixpath.normpath(posixpath.join("xl", target)))
        patched = patch_worksheet(original.read(member), changes, header_row)
        with output.open("xb") as stream, ZipFile(stream, "w") as updated:
            updated.comment = original.comment
            for item in original.infolist():
                updated.writestr(item, patched if item.filename == member else original.read(item.filename))


def read_file(path, sheet_name, header_row, *, preserve_formulas=False):
    """Return headers, rows, and a saver that edits only requested Excel cells."""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        if header_row != 1:
            raise ValueError("CSV files require HEADER_ROW = 1.")
        with path.open("r", encoding="utf-8-sig", newline="") as stream:
            sample = stream.read(8192)
            stream.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            except csv.Error:
                dialect = csv.excel
            all_rows = list(csv.reader(stream, dialect=dialect))
        if not all_rows:
            raise ValueError(f"File is empty: {path}")
        headers, rows = all_rows[0], all_rows[1:]
        for row in rows:
            if row and len(row) != len(headers):
                raise ValueError(f"CSV row has {len(row)} fields; expected {len(headers)}.")

        def save(output, changes):
            with output.open("x", encoding="utf-8-sig", newline="") as stream:
                writer = csv.writer(stream, dialect=dialect)
                writer.writerow(headers)
                writer.writerows(rows)

        return headers, rows, save

    if suffix != ".xlsx":
        raise ValueError(f"Unsupported format: {suffix}. Use .xlsx or .csv.")
    try:
        from openpyxl import load_workbook
    except ImportError as error:
        raise RuntimeError("Install Excel support: python -m pip install openpyxl") from error
    book = load_workbook(path, data_only=not preserve_formulas, read_only=True)
    try:
        if sheet_name is not None and sheet_name not in book.sheetnames:
            raise ValueError(f"Worksheet {sheet_name!r} not found. Available: {book.sheetnames}")
        sheet = book[sheet_name] if sheet_name is not None else book.worksheets[0]
        if header_row < 1 or header_row > sheet.max_row:
            raise ValueError("HEADER_ROW must identify an existing row.")
        selected_name = sheet.title
        headers = [cell.value for cell in sheet[header_row]]
        rows = [list(row) for row in sheet.iter_rows(min_row=header_row + 1, values_only=True)]
    finally:
        book.close()

    def save(output, changes):
        save_xlsx_cells(path, output, selected_name, changes, header_row)

    return headers, rows, save


def update_rows(old_rows, new_rows, old_cols, new_cols, year, season, header_row=1, *, day=None):
    """Edit each visit independently; report all rows without filtering the output."""
    if day is not None:
        if not normalize_day(day):
            raise ValueError("DAY cannot be blank. Use None for all days, or a label such as 'Day 1'.")
        if "day" not in old_cols:
            raise ValueError("The old file needs a Day column when DAY is selected.")
    by_username = defaultdict(list)
    for number, row in enumerate(new_rows, header_row + 1):
        if not row:
            continue
        username = normalize(row[new_cols["username"]])
        if username:
            by_username[username].append((number, row))

    changes, report = [], []
    for index, row in enumerate(old_rows):
        entry = dict.fromkeys(REPORT_FIELDS, "")
        entry["old_row"] = index + header_row + 1
        report.append(entry)
        if not row:
            entry["status"] = "blank_original_row"
            continue
        username, first, last = [row[old_cols[key]] for key in ("username", "first", "last")]
        entry.update({
            "season": row[old_cols["season"]],
            "year": row[old_cols["year"]],
            "day": row[old_cols["day"]] if "day" in old_cols else "",
            "username": username,
            "first_name": first,
            "last_name": last,
            "source_rows": "",
            "status": "",
            "details": "",
            "previous_school_year": row[old_cols["school"]],
            "result_school_year": row[old_cols["school"]],
            "previous_major": row[old_cols["major"]],
            "result_major": row[old_cols["major"]],
        })
        if (normalize_year(row[old_cols["year"]]) != normalize_year(year)
                or normalize(row[old_cols["season"]]) != normalize(season)):
            entry["status"] = "outside_session"
            continue
        if day is not None and normalize_day(entry["day"]) != normalize_day(day):
            entry["status"] = "outside_day"
            continue
        if not all(normalize(value) for value in (username, first, last)):
            entry["status"] = "missing_identity"
            continue
        candidates = by_username.get(normalize(username), [])
        if not candidates:
            entry["status"] = "username_not_found"
            continue
        matches = [(number, candidate) for number, candidate in candidates
                   if normalize(candidate[new_cols["first"]]) == normalize(first)
                   and normalize(candidate[new_cols["last"]]) == normalize(last)]
        if not matches:
            entry["status"] = "name_mismatch"
            entry["source_rows"] = "; ".join(str(number) for number, _ in candidates)
            continue
        entry["source_rows"] = "; ".join(str(number) for number, _ in matches)
        # Repeated source entries are normal. Resolve each historical field from
        # all matching entries; blanks and formatting differences are not conflicts.
        changed, missing, conflicts = [], [], []
        for field in ("school", "major"):
            label = "school_year" if field == "school" else "major"
            populated = {}
            for _, candidate in matches:
                value = candidate[new_cols[field]]
                if normalize(value):
                    populated.setdefault(normalize(value), value)
            if not populated:
                missing.append(label)
                continue
            if len(populated) > 1:
                conflicts.append(label)
                continue
            new_value = next(iter(populated.values()))
            column = old_cols[field]
            if row[column] != new_value:
                row[column] = new_value
                changes.append((index, column, new_value))
                changed.append(label)
            entry[f"result_{label}"] = row[column]
        entry["status"] = "updated" if changed else "unchanged"
        if conflicts:
            entry["status"] = "updated_with_source_conflict" if changed else "source_value_conflict"
        if changed:
            entry["details"] = "Updated: " + ", ".join(changed) + ". "
        if missing:
            entry["details"] += "Kept existing values because source is blank: " + ", ".join(missing) + ". "
        if conflicts:
            entry["details"] += "Kept existing values because source values disagree: " + ", ".join(conflicts) + "."
    return changes, report


def verify_preserved_records(original_rows, updated_rows, changes, old_cols):
    """Fail before saving if a row or any unrelated cell was changed."""
    if len(original_rows) != len(updated_rows):
        raise ValueError("Record preservation check failed: the row count changed.")
    permitted = {old_cols["school"], old_cols["major"]}
    recorded = {(row, column): value for row, column, value in changes}
    if any(column not in permitted for _, column in recorded):
        raise ValueError("Record preservation check failed: an unrelated column changed.")
    for row_index, (before, after) in enumerate(zip(original_rows, updated_rows)):
        if len(before) != len(after):
            raise ValueError("Record preservation check failed: a row's column count changed.")
        for column, (old_value, new_value) in enumerate(zip(before, after)):
            if old_value != new_value:
                address = (row_index, column)
                if address not in recorded or recorded[address] != new_value:
                    raise ValueError("Record preservation check failed: an unrecorded cell changed.")


def main():
    old_path, new_path, output = map(Path, (OLD_FILE, NEW_FILE, OUTPUT_FILE))
    report_path = output.with_name(output.stem + "_report.csv")
    if not str(SEASON).strip() or not normalize_year(YEAR):
        raise ValueError("YEAR and SEASON cannot be blank.")
    if DAY is not None and not normalize_day(DAY):
        raise ValueError("DAY cannot be blank. Use None for all days, or a label such as 'Day 1'.")
    for path in (old_path, new_path):
        if not path.is_file():
            raise FileNotFoundError(f"Input file not found: {path.resolve()}")
    if output.suffix.lower() != old_path.suffix.lower():
        raise ValueError("OUTPUT_FILE must use the same extension as OLD_FILE.")
    for destination in (output, report_path):
        if destination.resolve() in (old_path.resolve(), new_path.resolve()):
            raise ValueError("Output and report paths must differ from both input files.")
        if destination.exists():
            raise FileExistsError(f"Already exists: {destination}. Choose a different OUTPUT_FILE.")
        if not destination.parent.is_dir():
            raise FileNotFoundError(f"Output folder does not exist: {destination.parent}")
    old_headers, old_rows, save = read_file(
        old_path, OLD_SHEET, HEADER_ROW, preserve_formulas=True)
    new_headers, new_rows, _ = read_file(new_path, NEW_SHEET, HEADER_ROW)
    old_cols = column_indexes(old_headers, OLD_COLUMNS, optional_fields=("day",) if DAY is None else ())
    new_cols = column_indexes(new_headers, NEW_COLUMNS)
    original_rows = [tuple(row) for row in old_rows]
    changes, report = update_rows(old_rows, new_rows, old_cols, new_cols, YEAR, SEASON, HEADER_ROW, day=DAY)
    verify_preserved_records(original_rows, old_rows, changes, old_cols)
    save(output, changes)
    with report_path.open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=REPORT_FIELDS)
        writer.writeheader()
        writer.writerows(report)
    print(f"Session: {SEASON} {YEAR}")
    print(f"Day filter: {'All days' if DAY is None else DAY}")
    print(f"Original rows: {len(original_rows)} | Output rows: {len(old_rows)}")
    print(f"Cells changed (school year / major only): {len(changes)}")
    if not any(entry["status"] not in ("outside_session", "outside_day", "blank_original_row") for entry in report):
        print("No rows matched the selected year, season, and day filter. All original records were copied unchanged.")
    for status, count in Counter(entry["status"] for entry in report).items():
        print(f"  {status}: {count}")
    print(f"Updated file: {output.resolve()}")
    print(f"Review report: {report_path.resolve()}")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError, RuntimeError) as error:
        print(f"Error: {error}", file=sys.stderr)
        sys.exit(1)
