# SI Semester Summary Report

A static, browser-local Excel report generator for Supplemental Instruction. No real records, example student data, API keys, macros, external libraries, server-side processing or network calls are bundled. The site uses the browser's native ZIP decompression and an OOXML reader/writer; use a current version of Edge or Chrome.

## Deployment

This module is part of the SI Program Workspace. Deploy the entire master repository, preserving the `report/` directory. See the root README.

## Use

- Enter a semester such as `SS26` or `FS27`.
- Upload ONE workbook containing both `<semester> CaRT+TC+Visits` and `<semester> Raw TC Data`. Extra worksheets are allowed. Both sheets are required. Enter custom exact sheet names in the two editable fields if necessary.
- Upload the corresponding roster. Its default worksheet name is `Courses, Sessions, Meetings`; edit the field if different.
- Choose optional teaching weeks, equivalent cancelled weeks, duplicate-outcome policy.
- Analyze, review data quality, adjust offered hours and the nominal event-duration proxy per course, then download the `.xlsx` report.
- Save formula-based input workbooks in Excel before importing, as cached cell values are read; the site does not execute formulas or macros in inputs. Upload only trusted workbooks.

## Required columns

Combined: `Term`, `UC ID`, `Subject Code`, `Catalog Number`, `Grade Code`, `Grade Points`, `PASS or DFW`, `User or Non User`, `Number of Visits`.

Raw: `Other ID`, `Subject/Course`, `Date, Time Started`, `Visit Time Hours`, `Reason`, `Work Visit`, `Center`.

Roster: `SIL`, `SI Course`, `SI Session Time`.

Column order can vary, and additional columns are allowed. Incorrect sheet names and missing headers are reported. Term validation checks combined rows, semester-prefixed roster filenames (when present), and recognizable raw date years/months. It cannot establish that an arbitrarily named roster is from the right semester. Raw date/start fields must be text in the source export format, e.g. `2026-01-20, 11:30am`, or ISO date plus time. Date-only values and numeric Excel date serials are rejected. Semester checks use the year and broad month ranges, not exact university semester dates. Duplicate raw visits with conflicting reasons/durations are rejected. No usable raw visits or no matching student/course identifiers stop generation.

## Report format and required calculations

The export uses the original SS26 institutional report as its format source. The template contains no historical student records or historical results. The original Excel style definitions and theme are copied verbatim, and sheet layouts, headers, merge ranges, widths, number formats and course-tab formulas are retained. Course and subtotal rows expand or contract to the roster. The summary print area is resized. The original 12.0 labels and DWF spelling are deliberately preserved. The workbook has only the Summary Report and course tabs; data quality and all proxy explanations are on the website.

The original course formulas calculate mean grade from numeric grades (withdrawals have blank numeric grade and W in Grade Points), DFW as numeric grade <= 1 plus W, and visit bands of 1–4, 5–9, and 10+. The summary uses all attendees and enrollment minus attendees as DFW denominators. It retains the original subtotal and grand-total formula structure, with cell references repaired (including Chemistry 1020, Chemistry 2040, Political Science totals and the missing Economics subtotal). Subtotal mean grade and visit-band count cells that were blank in the original remain blank. The original formula cells remain formulas. Prior manually entered values are regenerated from the uploaded data. The source grade scale is 0–4 even though the original report labels say 12.0.

Course-level anonymized records are always included because the course-tab formulas need them. Record labels replace UC IDs; source IDs, personal comments, macros and historical metadata are not carried into the generated .xlsx. Never publish generated reports.

### Proxies and data cleaning (also displayed in the website)

- Student Contact Hours: distinct course/start events × nominal duration (1.5 hours, POL 1 hour by default), adjustable by course. Event-hours proxy, not measured student attendance time.
- Attendance-weighted hours: sum of scheduled duration per student visit; shown on the website only, assumes full attendance duration.
- Session Hours Offered: original AC4/AC5/AC7 helper calculation: (teaching weeks − equivalent cancelled weeks) × 3 hours weekly per SIL, or 1 hour for POL and 1.5 hours for ECON, multiplied by number of roster assignments. Default 14 − 1. Course override permitted; check actual hours.
- Office-hour field: N/A on course and subject rows, as in original; grand total retains SUM.
- Enrollment: distinct student-course pairs. Duplicate groups retain enrollment; default excludes conflicting grade outcomes and leaves ambiguous visit counts unknown. First populated record is an optional alternative. Raw counts recover missing counts when consistent with participation flag. Positive visit counts count as attendance. Review unknown counts before reporting; the original non-SI denominator is enrollment minus attendees.
- Raw activity: non-work SI-center visits deduplicated by student/course/start; raw visits without matching enrollment contribute to event proxies, not academic outcomes. Missing raw course coverage leaves contact estimate blank.

## Validation

The supplied SS26 inputs were processed in Chromium. The export has 23 worksheets. Original styles and theme match byte for byte; all 22 course-tab formula sets match the original. Main report formulas were checked for correct references and structural integrity. The generated workbook is macro-free; historical notes, personal comments, printer-driver settings and VBA are intentionally omitted. Live Excel rendering and recalculation have not been tested. Review data quality on the website before downloading; a report with incomplete source data is not proof of complete outcomes.
