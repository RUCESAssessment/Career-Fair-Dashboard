#!/usr/bin/env python3
"""One-time CIC update. Requires: python3 -m pip install openpyxl

python3 update_cic.py attendance.xlsx mapping.xlsx --out attendance_with_CIC.xlsx
Use --sheet NAME if the attendance data is not on the first worksheet.
The original workbook is preserved. The output must not already exist.
"""
import argparse
import re
import unicodedata
from collections import defaultdict
from copy import copy
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook


COMMUNITIES = [
    "Arts, Media, and Communications",
    "Business and Human Resources",
    "Education, Law, Government, and Social Impact",
    "Food, Agriculture, Animals, and the Environment",
    "Healthcare and Life Sciences",
    "Engineering, Technology, and Applied Science",
]
CODE = re.compile(r"\(\s*([A-Z0-9]+)\s*\)")


def text(value):
    return re.sub(r"\s+", " ", str(value)).strip() if value is not None else ""


def key(value):
    value = unicodedata.normalize("NFKC", text(value)).casefold().replace("&", " and ")
    return " ".join(re.findall(r"\w+", value))


def code_key(value):
    value = text(value)
    if re.fullmatch(r"\d+(?:\.0+)?", value):
        return str(int(float(value))).zfill(3)
    return value.upper()


def marked(value):
    return text(value).casefold() in {"true", "1", "1.0", "yes", "y", "x", "✓"}


def columns(sheet, header_row):
    result = {}
    for cell in sheet[header_row]:
        if text(cell.value):
            normalized = key(cell.value)
            if normalized in result:
                raise ValueError(f"Duplicate header: {cell.value}")
            result[normalized] = cell.column
    return result


def read_mapping(path, sheet_name, header_row):
    book = load_workbook(path, read_only=True, data_only=True)
    sheet = book[sheet_name] if sheet_name else book.worksheets[0]
    headers = columns(sheet, header_row)
    required = ["Major Code", "Description"] + COMMUNITIES
    missing = [h for h in required if key(h) not in headers]
    if missing:
        raise ValueError("Missing mapping columns: " + ", ".join(missing))
    by_code, by_name = {}, defaultdict(set)
    for values in sheet.iter_rows(min_row=header_row + 1, values_only=True):
        get = lambda h: values[headers[key(h)] - 1]
        code, name = code_key(get("Major Code")), text(get("Description"))
        if not name and not code:
            continue
        assigned = frozenset(c for c in COMMUNITIES if marked(get(c)))
        if code in by_code and by_code[code] != assigned:
            raise ValueError(f"Conflicting CIC assignments for major code {code}")
        if code:
            by_code[code] = assigned
        if name:
            by_name[key(name)].add(assigned)
    book.close()
    return by_code, by_name


def make_mapper(by_code, by_name):
    def exact_name(name):
        choices = by_name.get(key(name), set())
        if len(choices) == 1:
            return set(next(iter(choices)))
        return None

    @lru_cache(maxsize=None)
    def names_only(value):
        # Try the complete name first: commas and 'and' can belong to one major.
        match = exact_name(value)
        if match is not None:
            return frozenset(match), () if match else (value,)
        # Split only at commas where every resulting name matches the reference.
        parts = value.split(",")

        @lru_cache(maxsize=None)
        def segment(start):
            if start == len(parts):
                return frozenset()
            for stop in range(len(parts), start, -1):
                candidate = exact_name(",".join(parts[start:stop]).strip())
                if candidate:
                    rest = segment(stop)
                    if rest is not None:
                        return frozenset(candidate) | rest
            return None

        matched = segment(0)
        return (matched, ()) if matched is not None else (frozenset(), (value,))

    @lru_cache(maxsize=None)
    def map_cell(value):
        found, unresolved = set(), []
        if not value:
            return "Not given", ("Blank major",)
        for section in re.split(r"[;|]", value):
            section = section.strip()
            if not section:
                continue
            codes = list(CODE.finditer(section))
            if not codes:
                groups, misses = names_only(section)
                found.update(groups)
                unresolved.extend(misses)
                continue
            start = 0
            for token in codes:
                name = section[start:token.start()].strip(" ,")
                code = code_key(token.group(1))
                groups = by_code.get(code)
                # For unlisted codes use only a complete, unambiguous name match.
                if groups is None:
                    groups = exact_name(name)
                if groups:
                    found.update(groups)
                else:
                    unresolved.append(f"{name} ({token.group(1)})")
                start = token.end()
            tail = section[start:].strip(" ,")
            if tail:
                groups, misses = names_only(tail)
                found.update(groups)
                unresolved.extend(misses)
        result = "; ".join(c for c in COMMUNITIES if c in found) or "Not given"
        return result, tuple(unresolved)

    return map_cell


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("attendance", type=Path)
    parser.add_argument("mapping", type=Path)
    parser.add_argument("--out", type=Path)
    parser.add_argument("--sheet", help="Attendance sheet name; default: first sheet")
    parser.add_argument("--mapping-sheet", help="Mapping sheet name; default: first sheet")
    parser.add_argument("--header-row", type=int, default=1)
    parser.add_argument("--mapping-header-row", type=int, default=1)
    parser.add_argument("--major-column", default="Majors", help="Major column header")
    parser.add_argument("--cic-column", default="Career Interest Group", help="CIC column header")
    args = parser.parse_args()
    output = args.out or args.attendance.with_name(args.attendance.stem + "_with_CIC" + args.attendance.suffix)
    if args.attendance.suffix.lower() not in {".xlsx", ".xlsm"}:
        parser.error("Save the attendance workbook as .xlsx or .xlsm first.")
    if output.suffix.lower() != args.attendance.suffix.lower():
        parser.error("Output extension must match the attendance workbook extension.")
    if output.resolve() in {args.attendance.resolve(), args.mapping.resolve()} or output.exists():
        parser.error("Choose a new output filename; input and existing files are not overwritten.")
    if min(args.header_row, args.mapping_header_row) < 1:
        parser.error("Header rows must be at least 1.")
    by_code, by_name = read_mapping(args.mapping, args.mapping_sheet, args.mapping_header_row)
    mapper = make_mapper(by_code, by_name)
    book = load_workbook(args.attendance, keep_vba=args.attendance.suffix.lower() == ".xlsm")
    sheet = book[args.sheet] if args.sheet else book.worksheets[0]
    headers = columns(sheet, args.header_row)
    major_col = headers.get(key(args.major_column))
    if major_col is None:
        raise ValueError(f"Cannot find major column {args.major_column!r} in {sheet.title!r}")
    cic_col = headers.get(key(args.cic_column))
    if cic_col is None:
        aliases = {key(h) for h in ["CIC", "Career Interest Community", "Career Interest Communities", "Career Interest Groups"]}
        existing = [col for h, col in headers.items() if h in aliases]
        if len(existing) > 1:
            raise ValueError("Multiple CIC columns found. Select one with --cic-column.")
        cic_col = existing[0] if existing else sheet.max_column + 1
    header = sheet.cell(args.header_row, cic_col)
    header.value = args.cic_column
    header._style = copy(sheet.cell(args.header_row, major_col)._style)
    issues, updated, matched = [], 0, 0
    original_width = sheet.max_column
    for row_num in range(args.header_row + 1, sheet.max_row + 1):
        if not any(sheet.cell(row_num, c).value is not None for c in range(1, original_width + 1) if c != cic_col):
            continue
        raw = sheet.cell(row_num, major_col)
        if raw.data_type == "f":
            raise ValueError(f"Majors cell {raw.coordinate} contains a formula. Convert that column to values first.")
        value = text(raw.value)
        result, misses = mapper(value)
        sheet.cell(row_num, cic_col, result)
        updated += 1
        matched += result != "Not given"
        if misses:
            issues.append([row_num, value, result, "; ".join(misses)])
    if issues:
        review = book.create_sheet("CIC Review")
        review.append(["Source Excel row", "Original Majors", "Assigned CICs", "Unmatched or ambiguous majors"])
        for issue in issues:
            review.append(issue)
        review.freeze_panes = "A2"
        for col, width in [("A", 20), ("B", 65), ("C", 65), ("D", 65)]:
            review.column_dimensions[col].width = width
    book.save(output)
    book.close()
    print(f"Saved: {output}")
    print(f"Updated {updated:,} rows; {matched:,} have at least one mapped CIC.")
    print(f"Rows requiring review: {len(issues):,}. See the CIC Review sheet if present.")


if __name__ == "__main__":
    main()
