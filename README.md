# Career fair attendance dashboard

A web page showing attendance across the Fall, Winter and Spring career fairs,
broken down by major, by day, by season and by school year — with a separate
breakdown for every individual fair day.

Visitors do not upload anything. You run one script against the registration
export, it produces a data file, and the page reads it.

## Files

| File | What it is |
|---|---|
| `prepare_data.py` | Run this. Turns the Excel export into `attendance.json`. |
| `dashboard.html` | The page. Never needs editing. |
| `attendance.json` | Produced by the script. Goes next to the HTML. |
| `attendance.sample.json` | Made-up data, for looking at the page before you have real data. |

---

## First time only

Install the two libraries the script needs:

```bash
pip install pandas openpyxl
```

If `pip` isn't found, try `pip3`. If `python3` isn't found, try `python`.

---

## Every time the export refreshes

### Step 1 — run the script

From the folder holding `prepare_data.py` and your export:

```bash
python3 prepare_data.py "Career fair attendance.xlsx" --out attendance.json
```

Quote the filename if it has spaces. `.xls` and `.xlsx` both work.

### Step 2 — read what it printed

The script reports what it found. Three parts are worth your attention:

**Columns matched.** Nine roles, each with a column name beside it. If any says
`-- not found --`, the export uses a heading the script doesn't know. Add it to
`COLUMNS` at the top of the script.

```
Columns matched
  season       Season
  year         Year
  day          Day
  person       Attendee ID
  major        Majors
  ...
```

**Multi-major cells.** Two lists: what it read as two majors, and what it read
as one major whose name contains a comma. This is the easiest thing to get
silently wrong, so read both lists.

```
Multi-major cells
  592 of 2276 cells contain a comma, slash or 'and'
  read as two majors:
    Computer Science, Business Administration
  read as one major whose name contains one:
    Language, Literature and Culture
```

If either list is wrong, set `COMMA_SPLIT = True` (always split) or `False`
(never split) at the top of the script and run it again.

**The summary at the bottom.** Seasons, days, majors, school years, headcounts.
Check it against the fair you remember. If Fall shows two days and you ran
three, something is wrong in the Day column — fix it before going further.

### Step 3 — check the output file

```bash
ls -lh attendance.json
head -c 400 attendance.json
```

Category names and numbers only. No names, no email addresses. Worth seeing
once with your own eyes, because this file goes on the public web server.

### Step 4 — test it locally

Put `dashboard.html` and `attendance.json` in the same folder. From that folder:

```bash
python3 -m http.server 8000
```

Open `http://localhost:8000/dashboard.html`. Press Ctrl+C to stop the server
when you're done.

Do not double-click the HTML file instead. Opening it straight from disk makes
the browser block the data request, and you'll see "no data file yet" even
though the file is sitting right there.

Check that the day-wise section has a block for every fair day, and that the
headline numbers look like what your team reported after the fairs. A wrong
column mapping produces charts that look fine but count the wrong thing, and
this is the step that catches it.

### Step 5 — publish

Upload both files to the same folder on the web server:

```
your-site/careerfair/
    dashboard.html
    attendance.json
```

Open the live URL to confirm. After the first time, only `attendance.json`
needs re-uploading.

**Keep the Excel export out of the published folder.** It holds names, email
addresses and attendee IDs. Anything in a web folder can be downloaded by
anyone who finds the URL.

---

## What the page shows

**Overall attendance** — a pie by major, a bar by fair day, a line by season, a
line by school year, and a written summary of all four.

**Day-wise split** — one block per day of every fair, each with a pie by major,
a bar by school year, and a description of that day. Fall's days appear
individually, Winter and Spring as single days. The days come from the data, so
a four-day Fall needs no code change.

Controls in the header: checked-in vs registered, academic year (shown when
there is more than one), campus (shown when there is more than one).

---

## How things are counted

**People, not rows.** Someone who attends Fall days 1 and 2 is one person in the
season and overall totals, and appears on both days in the day-wise blocks. So
the day figures add up to more than the fair total — each day is labelled as a
share of everyone who came to that fair, not a share that sums to 100%.

**Double majors count towards both.** A student studying Computer Science and
Economics is counted in each. The by-major figures therefore add up to more than
the headcount, and their percentages read as a share of attendees ("11% of
everyone who came studies Biology"), totalling over 100%. The pie slices show
relative size rather than a division of the crowd, and the page says so. Every
other chart counts each person exactly once and adds up exactly.

**Checked in vs registered.** Checked in is real attendance. Registered includes
no-shows. The header shows the gap between them as a turnout rate. Checked in is
the default.

**Academic years.** Fall 2025, Winter 2026 and Spring 2026 are one cycle, so
they're grouped as 2025–26 rather than split across calendar years. A Fall fair
opens the academic year; Winter and Spring close the one before.

---

## Settings

All at the top of `prepare_data.py`.

`COLUMNS` — which spreadsheet heading feeds which role. Matched ignoring case,
spaces and underscores. Currently:

| Role | Headings tried, in order |
|---|---|
| Season | Season |
| Year | Year |
| Day | Day |
| Person | Attendee ID → Username → Email Address |
| Major | Majors → Major |
| School year | School_Year → School Year → Helper_Matriculation |
| Campus | Campus |
| Registered | Registered → Helper_Pre-Registered |
| Checked in | Checked In → Helper_Attended_Event → Total Check-Ins |

`MULTI_MAJOR` — `"all"` counts a student under every major they list. `"first"`
counts only the first, which makes every chart add up to the headcount.

`COMMA_SPLIT` — `"auto"` decides cell by cell using the vocabulary of the whole
column. `True` always splits on commas, slashes, "and" and "&". `False` never
does; only semicolons and pipes separate.

`SCHOOL_YEAR_ALIASES` — folds "Freshman", "1st Year" and "First Year" into one
group. The script prints any value it didn't recognise; add a line for each.

`TRUE_WORDS` — what counts as a yes in Registered and Checked In. Dates and
numbers above zero already count.

`SEASON_ORDER`, `SCHOOL_YEAR_ORDER` — the order things appear in the charts.

---

## Problems

**"Could not find …"** — the filename you typed doesn't match the file. Check
the spelling and the extension, and quote it if it has spaces.

**"No data file yet" on the page** — either `attendance.json` isn't next to
`dashboard.html`, or you opened the HTML from disk instead of through a web
server. See step 4.

**A chart says "not found" or a group is missing** — the relevant column wasn't
matched. Check the Columns matched list from step 2.

**The same major appears twice under different spellings** — the script folds
case and punctuation, so "computer science" and "Computer Science" merge, but
"CS" and "Computer Science" don't. Fix the spellings in the export, or ask for
an alias table to be added.

**Blank page, no charts** — the browser can't reach the CDN that serves the
charting library. Download `chart.umd.min.js` from cdnjs, put it beside the
HTML, and change the `<script src>` on line 7 to point at it.

---

## Why there's a conversion step

The export holds first names, last names, email addresses, usernames and
attendee IDs. Anything the browser loads can be downloaded by anyone who visits
the page, so publishing the spreadsheet would publish the students.

`prepare_data.py` keeps only the counts. Each person becomes an anonymous
integer, which still lets the dashboard count somebody once when they attend
more than one day, but carries no identity. A 3,400-record export came to 74 KB
of JSON, so nothing is lost by doing it this way.
