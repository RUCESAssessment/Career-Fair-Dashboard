#!/usr/bin/env python3
"""
Career fair attendance: Excel  ->  dashboard JSON.

Run this whenever the registration export is refreshed. It reads the raw
spreadsheet, strips every piece of personal information, and writes a small
coded JSON file that the dashboard loads.

    python3 prepare_data.py career-fair.xlsx

    python3 prepare_data.py career-fair.xlsx --out web/data/attendance.json

Names, emails, usernames and attendee IDs never reach the output file. Each
person becomes an anonymous integer so the dashboard can still count people
once when they attend more than one day.

Needs: pandas, openpyxl
    pip install pandas openpyxl
"""

import argparse
import json
import re
import sys
from collections import OrderedDict
from datetime import datetime, date

import pandas as pd


# ----------------------------------------------------------------------
# CONFIG
# ----------------------------------------------------------------------

# Which spreadsheet column feeds which part of the dashboard.
# Several names are listed per role; the first one present in the sheet wins,
# matched case-insensitively and ignoring spaces/underscores. Add your own
# variants here if the export ever changes.
COLUMNS = {
    "season":      ["Season"],
    "year":        ["Year"],
    "day":         ["Day"],
    # Username is the stable Rutgers student identifier across fair days.
    # Values are matched exactly after surrounding whitespace is removed;
    # non-nine-digit usernames are valid and are deduplicated only when their
    # complete text, including capitalization, matches another row.
    "person":      ["Username", "Email Address", "Attendee ID"],
    "major":       ["Majors", "Major"],
    "school_year": ["School_Year", "School Year", "Helper_Matriculation"],
    "campus":      ["Campus"],
    "career_group": ["Career Interest Group", "Career Interest Groups", "Career Interest Community", "Career Interest Communities", "CIC"],
    "registered":  ["Registered", "Helper_Pre-Registered"],
    # This is the authoritative attendance field. Only the exact status
    # "Attended the Fair" counts as attendance.
    "checked_in":  ["Helper_Attended_Event"],
}

# A "Majors" cell may hold more than one major.
#   "all"   - count the person under each of their majors. Somebody doing
#             Computer Science and Economics is counted in both. Totals per
#             major then add up to more than the headcount, which the
#             dashboard says on the chart.
#   "first" - count them under their first listed major only.
MULTI_MAJOR = "all"

# What separates two majors inside one cell.
#   Semicolons and pipes always separate. Commas, slashes, "and" and "&" are
#   ambiguous: "Computer Science, Economics" is two majors, but a major can
#   genuinely be called "Language, Literature and Culture".
#   "auto"  - decide cell by cell, by checking whether the pieces are majors
#             that other students list on their own (recommended)
#   True    - always split on the ambiguous separators
#   False   - never split on them; only semicolons and pipes separate
COMMA_SPLIT = "auto"

HARD_SPLIT = re.compile(r"\s*[;|]\s*")
SOFT_SPLIT = re.compile(r"(\s*,\s*|\s*/\s*|\s+&\s+|\s+and\s+)", re.I)

# Display order. Anything not listed is appended alphabetically at the end.
SEASON_ORDER = ["Fall", "Winter", "Spring", "Summer"]
SCHOOL_YEAR_ORDER = [
    "First-year", "Sophomore", "Junior", "Senior",
    "Graduate", "Doctoral", "Alumni", "Other",
]

# Values that mean "yes" in the Registered / Checked In columns. Anything
# that looks like a date or a number above zero also counts as yes.
TRUE_WORDS = {
    "y", "yes", "true", "t", "1", "x", "checked in", "checkedin",
    "attended", "present", "complete", "completed",
}

# Tidy up how a school year is written so "1st Year", "Freshman" and
# "First Year" don't show up as three separate groups.
SCHOOL_YEAR_ALIASES = [
    (r"^(fresh(man|men)?|1st|first|year\s*1|fy)\b", "First-year"),
    (r"^(soph(omore)?|2nd|second|year\s*2)\b",      "Sophomore"),
    (r"^(jr|junior|3rd|third|year\s*3)\b",          "Junior"),
    (r"^(sr|senior|4th|fourth|year\s*4)\b",         "Senior"),
    (r"^(grad(uate)?|master|ms|ma|mba|5th)\b",      "Graduate"),
    (r"^(phd|doctoral|doctorate)\b",                "Doctoral"),
    (r"^(alum(ni|nus)?)\b",                         "Alumni"),
]

UNKNOWN = "Not given"


# ----------------------------------------------------------------------
# helpers
# ----------------------------------------------------------------------

def norm_header(h):
    return re.sub(r"[\s_\-]+", "", str(h)).strip().lower()


def find_columns(df):
    """Map each role to a real column in the sheet."""
    lookup = {norm_header(c): c for c in df.columns}
    found, missing = {}, []
    for role, candidates in COLUMNS.items():
        for cand in candidates:
            hit = lookup.get(norm_header(cand))
            if hit is not None:
                found[role] = hit
                break
        else:
            missing.append(role)
    return found, missing


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    if pd.isna(v):
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


def parse_career_groups(v):
    """Semicolons separate CICs; commas and 'and' belong to CIC names.

    Remove duplicate memberships and missing-value markers. Missing data is
    retained as Not given only when no named community is available.
    """
    groups = {}
    for part in clean(v).split(";"):
        name = clean(part)
        key = name.casefold()
        if key not in {"", "unknown", "not given", "none", "nan", "n/a", "na", "-"}:
            groups.setdefault(key, name)
    return list(groups.values()) or [UNKNOWN]


def truthy(v):
    """Is this cell a yes?"""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v > 0
    if isinstance(v, (datetime, date, pd.Timestamp)):
        return True
    s = clean(v).lower()
    if not s or s in {"n", "no", "false", "f", "0", "-", "na", "n/a"}:
        return False
    if s in TRUE_WORDS:
        return True
    try:
        return float(s) > 0
    except ValueError:
        pass
    return True          # a date string, "Checked in 9:04am", etc.


def attended_fair(v):
    """Match the Helper_Attended_Event status used by the Excel report."""
    return clean(v).casefold() == "attended the fair"


def norm_season(v):
    s = clean(v)
    if not s:
        return UNKNOWN
    low = s.lower()
    for name in SEASON_ORDER:
        if low.startswith(name.lower()):
            return name
    return s.title()


def norm_year(v):
    s = clean(v)
    m = re.search(r"(19|20)\d{2}", s)
    if m:
        return int(m.group(0))
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return None


def norm_day(v):
    """Turn 1 / '1' / 'Day 1' / a date into a consistent label."""
    if isinstance(v, (datetime, date, pd.Timestamp)):
        return v.strftime("%-d %b") if hasattr(v, "strftime") else clean(v)
    s = clean(v)
    if not s:
        return "Day 1"
    if re.fullmatch(r"\d+(\.0)?", s):
        return "Day %d" % int(float(s))
    m = re.fullmatch(r"day\s*0*(\d+)", s, re.I)
    if m:
        return "Day %d" % int(m.group(1))
    return s


def day_sort_key(label):
    m = re.search(r"\d+", label)
    return (0, int(m.group(0))) if m else (1, label.lower())


def norm_school_year(v):
    s = clean(v)
    if not s:
        return UNKNOWN
    low = s.lower()
    for pattern, canonical in SCHOOL_YEAR_ALIASES:
        if re.match(pattern, low):
            return canonical
    return s.title()


SMALL_WORDS = {"and", "or", "of", "the", "in", "for", "to", "with", "a", "an", "on"}

# Major exports append program/course codes in parentheses.  Codes are not part
# of the display name and can change while the written major stays the same
# (for example, "Business and Science (137)" and "Business and Science (196)").
# Remove numeric and short all-caps code tokens, but keep meaningful qualifiers
# such as "Unspecified (Non Matriculating)".
MAJOR_BRACKETS = re.compile(r"\s*\(([^()]*)\)")


def strip_major_codes(s):
    def replace(match):
        value = clean(match.group(1))
        compact = re.sub(r"[^A-Za-z0-9]", "", value)
        is_code = (
            any(ch.isdigit() for ch in value)
            or (compact == value and value.isupper() and 2 <= len(value) <= 8)
        )
        return "" if is_code else match.group(0)

    previous = None
    result = clean(s)
    while result != previous:
        previous = result
        result = MAJOR_BRACKETS.sub(replace, result)
    return clean(result)


def tidy_major(s):
    s = strip_major_codes(s).strip(" .,")
    if not s:
        return ""
    if s.isupper():
        return s
    words = s.title().split(" ")
    out = [words[0]] + [w.lower() if w.lower() in SMALL_WORDS else w for w in words[1:]]
    return " ".join(out)


def major_key(s):
    """Compare major names ignoring case, spacing and punctuation."""
    return re.sub(r"[^a-z0-9]+", "", str(s).lower())


class MajorParser:
    """Reads a Majors cell and returns the list of majors in it.

    Learns the vocabulary from the column as a whole. Anything a student ever
    lists on its own is a real major, so "Computer Science, Economics" comes
    apart into two. A name that cannot be built out of majors seen elsewhere,
    like "Language, Literature and Culture", is left in one piece — including
    when it sits next to a second major in the same cell.
    """

    def __init__(self, cells):
        chunks = []
        for c in cells:
            for ch in HARD_SPLIT.split(c):
                ch = tidy_major(ch)
                if ch:
                    chunks.append(ch)

        self.display = {}                      # key -> how to print it
        self.split_examples, self.kept_examples = [], []

        def learn(name):
            k = major_key(name)
            if k and k not in self.display:
                self.display[k] = name

        # step 1: anything with no ambiguous separator is certainly a major
        pending = []
        for ch in chunks:
            frags, seps = self._parts(ch)
            if len(frags) == 1:
                learn(ch)
            else:
                pending.append((len(frags), ch, frags, seps))

        # step 2: shortest first, so "Language, Literature and Culture" is
        # known before "Language, Literature and Culture, Economics" is judged
        pending.sort(key=lambda t: t[0])
        seen = set()
        for _, ch, frags, seps in pending:
            if ch in seen:
                continue
            seen.add(ch)
            if self._segment(frags, seps):
                if len(self.split_examples) < 4:
                    self.split_examples.append(ch)
            else:
                learn(ch)
                if len(self.kept_examples) < 4:
                    self.kept_examples.append(ch)

    @staticmethod
    def _parts(chunk):
        bits = SOFT_SPLIT.split(chunk)
        frags = [tidy_major(b) for b in bits[0::2]]
        seps = bits[1::2]
        keep_f, keep_s = [], []
        for i, f in enumerate(frags):
            if f:
                keep_f.append(f)
                if i < len(seps):
                    keep_s.append(seps[i])
        return keep_f, keep_s[:max(len(keep_f)-1, 0)]

    def _segment(self, frags, seps):
        """Split the fragments into known majors, taking the longest first."""
        n = len(frags)

        def walk(i):
            if i == n:
                return []
            for j in range(n, i, -1):
                name = frags[i]
                for k in range(i + 1, j):
                    name += (seps[k-1] if k-1 < len(seps) else " ") + frags[k]
                hit = self.display.get(major_key(name))
                if hit is not None:
                    rest = walk(j)
                    if rest is not None:
                        return [hit] + rest
            return None

        return walk(0)

    def parse(self, v):
        s = clean(v)
        if not s:
            return [UNKNOWN]
        if s.lower() in {"undecided", "undeclared", "n/a", "na", "none"}:
            return ["Undeclared"]

        out = []
        for chunk in HARD_SPLIT.split(s):
            chunk = tidy_major(chunk)
            if not chunk:
                continue
            frags, seps = self._parts(chunk)
            if COMMA_SPLIT is False or len(frags) <= 1:
                out.append(self.display.get(major_key(chunk), chunk))
            elif COMMA_SPLIT is True:
                out.extend(frags)
            else:
                out.extend(self._segment(frags, seps) or [chunk])

        if not out:
            return [UNKNOWN]
        seen, uniq = set(), []
        for p in out:                                   # "Biology; Biology" is one major
            k = major_key(p)
            if k not in seen:
                seen.add(k)
                uniq.append(p)
        return uniq if MULTI_MAJOR == "all" else uniq[:1]


def ordered(values, preferred):
    """Preferred order first, then whatever else turned up, alphabetically."""
    seen = set(values)
    head = [v for v in preferred if v in seen]
    tail = sorted(v for v in seen if v not in preferred and v != UNKNOWN)
    return head + tail + ([UNKNOWN] if UNKNOWN in seen else [])


class Coder:
    """Turns repeated strings into small integers."""
    def __init__(self):
        self.items = OrderedDict()

    def code(self, value):
        if value not in self.items:
            self.items[value] = len(self.items)
        return self.items[value]

    def values(self):
        return list(self.items.keys())


# ----------------------------------------------------------------------
# main
# ----------------------------------------------------------------------

def build(path, sheet, out_path):
    print("Reading %s ..." % path)
    df = pd.read_excel(path, sheet_name=sheet or 0, dtype=object)
    print("  %s rows, %s columns" % (f"{len(df):,}", len(df.columns)))

    cols, missing = find_columns(df)
    missing = [role for role in missing if role != "career_group"]
    print("\nColumns matched")
    for role in COLUMNS:
        if role == "career_group" and role not in cols:
            continue  # CIC is optional; no warning while the source has no CIC data.
        print("  %-12s %s" % (role, cols.get(role, "-- not found --")))
    if missing:
        print("\n  Missing: %s" % ", ".join(missing))
        for role in ("season", "day", "major", "school_year"):
            if role in missing:
                print("  '%s' is needed for the dashboard. Add the column name to "
                      "COLUMNS at the top of this script." % role)
    print()

    # ---- learn how this sheet writes multiple majors ----------------
    parser = None
    if "major" in cols:
        cells = [c for c in (clean(v) for v in df[cols["major"]].tolist()) if c]
        parser = MajorParser(cells)
        ambiguous = sum(1 for c in cells if SOFT_SPLIT.search(c))
        print("Multi-major cells")
        print("  %d of %d cells contain a comma, slash or 'and'" % (ambiguous, len(cells)))
        if COMMA_SPLIT == "auto" and ambiguous:
            print("  read as two majors:")
            for e in parser.split_examples or ["    (none)"]:
                print("    %s" % e)
            if parser.kept_examples:
                print("  read as one major whose name contains one:")
                for e in parser.kept_examples:
                    print("    %s" % e)
            print("  Check those two lists. If either is wrong, set COMMA_SPLIT to")
            print("  True or False at the top of this script.")
        elif COMMA_SPLIT != "auto":
            print("  Splitting on them: %s (set manually)" % ("yes" if COMMA_SPLIT else "no"))
        print()

    people, seasons, days, majors, school_years, campuses = (Coder() for _ in range(6))
    career_groups = Coder()
    career_group_names = {}  # Consistent labels for case/whitespace variants.
    years = set()
    # Include the source-row number so every attended spreadsheet row remains
    # available for the non-unique attendance count. A multi-major source row
    # can still produce several records, all sharing the same source-row ID.
    records = {}          # (..., source_row) -> [registered, checked_in]
    skipped = 0
    warn_no_year = 0

    for _, row in df.iterrows():
        season = norm_season(row.get(cols["season"])) if "season" in cols else UNKNOWN
        year = norm_year(row.get(cols["year"])) if "year" in cols else None
        day = norm_day(row.get(cols["day"])) if "day" in cols else "Day 1"
        if season == "Spring":
            day = "Day 1"
        sch = norm_school_year(row.get(cols["school_year"])) if "school_year" in cols else UNKNOWN
        camp = clean(row.get(cols["campus"])) if "campus" in cols else ""
        camp = camp or "All campuses"
        group_value = row.get(cols["career_group"]) if "career_group" in cols else None
        group_codes = []
        for group in parse_career_groups(group_value):
            label = career_group_names.setdefault(group.casefold(), group)
            group_codes.append(career_groups.code(label))

        if year is None:
            warn_no_year += 1
            year = 0

        # identify the person without keeping anything identifying
        pid = clean(row.get(cols["person"])) if "person" in cols else ""
        # A missing/Unknown username does not identify a person. Give each such
        # source row its own anonymous key so separate attendees are never
        # accidentally merged under the shared value "Unknown".
        if not pid or pid.casefold() == "unknown":
            skipped += 1
            pid = "__row%d" % _

        reg = truthy(row.get(cols["registered"])) if "registered" in cols else True
        chk = attended_fair(row.get(cols["checked_in"])) if "checked_in" in cols else False

        p = people.code(pid)
        s = seasons.code(season)
        d = days.code(day)
        y = school_years.code(sch)
        c = campuses.code(camp)
        years.add(year)

        for maj in (parser.parse(row.get(cols["major"])) if parser else [UNKNOWN]):
            m = majors.code(maj)
            # One record per major and CIC membership, using the same person
            # and source-row IDs. The existing dashboard deduplicates people
            # and visits using these IDs, including when a CIC filter is active.
            # A CIC selection describes attendees; it retains all their majors
            # from this source row, not an inferred major-to-CIC pairing.
            for g in group_codes:
                key = (p, s, year, d, m, y, c, g, int(_))
                slot = records.get(key)
                if slot is None:
                    records[key] = [int(reg), int(chk)]
                else:
                    slot[0] = max(slot[0], int(reg))
                    slot[1] = max(slot[1], int(chk))

    # ---- put the dimensions in a sensible display order -------------
    season_list = ordered(seasons.values(), SEASON_ORDER)
    school_list = ordered(school_years.values(), SCHOOL_YEAR_ORDER)
    day_list = sorted(days.values(), key=day_sort_key)
    major_list = sorted(majors.values(), key=lambda m: (m == UNKNOWN, m.lower()))
    campus_list = sorted(campuses.values())
    year_list = sorted(years)

    # remap the codes to the display order
    season_ix = {v: i for i, v in enumerate(season_list)}
    day_ix = {v: i for i, v in enumerate(day_list)}
    major_ix = {v: i for i, v in enumerate(major_list)}
    school_ix = {v: i for i, v in enumerate(school_list)}
    campus_ix = {v: i for i, v in enumerate(campus_list)}
    year_ix = {v: i for i, v in enumerate(year_list)}

    old_seasons = seasons.values()
    old_days = days.values()
    old_majors = majors.values()
    old_schools = school_years.values()
    old_campuses = campuses.values()

    rows_out = []
    for (p, s, yr, d, m, y, c, g, source_row), (reg, chk) in records.items():
        rows_out.append([
            p,
            season_ix[old_seasons[s]],
            year_ix[yr],
            day_ix[old_days[d]],
            major_ix[old_majors[m]],
            school_ix[old_schools[y]],
            campus_ix[old_campuses[c]],
            reg,
            chk,
            g,
            source_row,
        ])
    rows_out.sort()

    # Compact Sankey links mirror the dashboard's grouped day chart: selected
    # years are combined, while Fall/Winter/Spring remain separate per day.
    # A person is counted once per fair year/day/CIC (not once per major row).
    sankey_people = {}
    for record in rows_out:
        person, season, year, day = record[:4]
        group = record[9]
        if record[8] and career_groups.values()[group] != UNKNOWN:
            sankey_people.setdefault((season, day, group), set()).add((person, year))
    sankey_links = [list(key) + [len(ids)] for key, ids in sorted(sankey_people.items())]

    payload = {
        "sankey": {
            "fields": ["season", "day", "careerInterestGroup", "fairVisits"],
            "counting": "distinct_people_per_fair_year_day_and_community_grouped_across_years",
            "links": sankey_links,
        },
        "generated": datetime.now().isoformat(timespec="seconds"),
        "source": str(path),
        "multiMajor": MULTI_MAJOR,
        "fields": ["person", "season", "year", "day", "major", "schoolYear",
                   "campus", "registered", "checkedIn", "careerInterestGroup",
                   "sourceRow"],
        "dims": {
            "seasons": season_list,
            "years": year_list,
            "days": day_list,
            "majors": major_list,
            "schoolYears": school_list,
            "campuses": campus_list,
            "careerInterestGroups": career_groups.values(),
        },
        "rows": rows_out,
    }

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, separators=(",", ":"))

    # ---- report -----------------------------------------------------
    checked = len({r[0] for r in rows_out if r[8]})
    regd = len({r[0] for r in rows_out if r[7]})
    print("Wrote %s" % out_path)
    print("  %s attendance records, %s people" % (f"{len(rows_out):,}", f"{len(people.items):,}"))
    print("  %s checked in, %s registered" % (f"{checked:,}", f"{regd:,}"))
    print("  seasons: %s" % ", ".join(season_list))
    print("  years:   %s" % ", ".join(str(y) for y in year_list))
    print("  days:    %s" % ", ".join(day_list))
    print("  majors:  %d    school years: %s" % (len(major_list), ", ".join(school_list)))

    # how many people carry more than one major
    per_person = {}
    for r in rows_out:
        per_person.setdefault(r[0], set()).add(r[4])
    multi = sum(1 for v in per_person.values() if len(v) > 1)
    if multi:
        mentions = sum(len(v) for v in per_person.values())
        print("\n  %d of %d people list more than one major (%.2f majors each on average)."
              % (multi, len(per_person), mentions / max(len(per_person), 1)))
        print("  Each of them counts towards every one of their majors, so the by-major")
        print("  figures add up to more than the headcount. The dashboard says so on the chart.")

    if skipped:
        print("\n  %d rows had a blank/Unknown username and were counted as separate people." % skipped)
    if warn_no_year:
        print("  %d rows had no usable year." % warn_no_year)
    if UNKNOWN in major_list:
        blanks = sum(1 for r in rows_out if r[4] == major_ix[UNKNOWN])
        print("  %d records have no major recorded." % blanks)
    unusual = [s for s in school_list if s not in SCHOOL_YEAR_ORDER]
    if unusual:
        print("  School year values not in the standard list: %s" % ", ".join(unusual))
        print("  Add them to SCHOOL_YEAR_ALIASES if they are spellings of the usual ones.")
    print("\nNo names, emails, usernames or attendee IDs are in the output file.")


def main():
    ap = argparse.ArgumentParser(description="Build the career fair dashboard data file.")
    ap.add_argument("excel", help="the registration export (.xlsx)")
    ap.add_argument("--sheet", default=None, help="sheet name (default: the first one)")
    ap.add_argument("--out", default="attendance.json", help="where to write the JSON")
    args = ap.parse_args()
    try:
        build(args.excel, args.sheet, args.out)
    except FileNotFoundError:
        sys.exit("Could not find %s" % args.excel)


if __name__ == "__main__":
    main()
