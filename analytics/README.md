# SI Program Analytics

Browser-based analytics for Supplemental Instruction program coordinators. No example or real semester records are bundled. No password, account, API key, or server is required.

## Deployment

Deploy the entire SI Program Workspace repository; preserve the `analytics/` folder. See the root README. Never commit actual trackers or reports.

## Analyze a semester

1. Choose the SI Accountability Tracker, Timekeeping Tracker, and master Courses, Sessions, & Meetings workbook for the same semester. Optionally upload the Observation Tracker to enable the Observations page. XLSX files only.
2. Click Analyze workbooks. If any filename lacks an FS/SS semester code, use the optional confirmation to enable roster cohort matching after verifying they belong to the same semester. Conflicting explicit semester codes are rejected.
3. Browse the 11 dashboard pages, filter by week, subject, course, faculty, coordinator, or SIL experience, and review counts and denominators.
4. Use Try another semester to import another set, or Clear data to remove the current session from the interface. Reloading also requires reimporting files.

Files are parsed locally in a current desktop Chrome or Edge browser. The site does not send workbook data over the network, use external libraries or store records in browser storage. The deployed site is not an authenticated private workspace; follow university policy and use trusted devices and a trusted version of the code.

## Interpretation

Blank/unrecorded cells are not infractions. No-show rates use recorded attendance and no-show outcomes, not student attendance headcounts. Cancellations are reported separately. Rankings use an adjustable minimum denominator. LC Addition and LC Transfer are separate experience categories, rather than assumed to be new or returning. Missing or ambiguous matches are reported. The dashboard reads stored Excel values and does not recalculate Excel formulas. The Ask page uses supported local analytical queries, not a generative AI service. These descriptive statistics support follow-up and should not be treated as stand-alone employee evaluations or measurements of student learning.

## Test status

Browser component tests with the supplied FS26 accountability, timekeeping and matching roster verified import, all 11 pages, cohort labels, question answering, mismatch rejection and clearing data. No real records or test fixtures are included. Live GitHub Pages deployment has not been tested.

## Local analytical assistant (V2)

Open **Ask the dashboard** after importing all three workbooks. The searchable question guide includes examples for individual profiles, named comparisons, rankings, subjects/courses/faculty/teams, new vs returning cohorts, week ranges, before/after trends, repeated issues, leadership summaries, coordinator workload and numeric AND filters. Click Use to place an example in the question field; replace name placeholders with full tracker names. The current dashboard filters always apply; a question can narrow them. The minimum denominator can be adjusted directly on the Ask page. Rankings default to rates unless the question explicitly asks for counts. “Highest” and “lowest” refer to numeric order; “top” and “bottom” without those words refer to favorable/unfavorable metric direction. Hours do not have a favorable direction. Example qualitative thresholds are disclosed in the answers and are not program rules. A question about “most attention” is a raw count of explicitly recorded issues across selected categories, not a risk score. Blanks are not infractions. Recurring issues require recorded occurrences in at least two distinct weeks. Pooled cohort rates and differences are descriptive, not significance tests. Weekly periods are bounded by the dashboard filters (including week 0 if selected). The assistant does not infer individual intent or underlying causes. It does not analyze free-text notes or feedback, infer student attendance headcounts, or recommend personnel decisions. It is not an unrestricted language model.

A follow-up such as “What about missing timecards?” can reuse the last successful question's named scope, grouping and week range. For a new subject, ask a complete question or clear the conversation. Changing filters or leaving the Ask page resets the conversation; the latest ten questions and responses are kept only while the page is open. Use Copy answer to copy a summary for authorized internal use. No files, questions, answers, or records are saved or sent by the site.

V2 browser regression tests with actual FS26 workbooks covered all eleven pages, 21 representative successful query patterns, five unsupported-query cases, follow-up context, question-guide search, conversation clearing, and dataset clearing. This package includes code only. Live GitHub Pages deployment is not yet verified.

## Optional observations

The additional Observations page appears only after a valid observation workbook is uploaded. It accepts the original coordinator and four numbered observation sheets (case-insensitive, ignoring extra spaces). Blank round values on numbered sheets are inferred from the sheet name and reported. Invalid identities and contradictory round values are excluded with warnings. The page shows completion by type/round, observer workload, unassigned slots, 0–2 rubric category points, 0–10 sums for fully scored completed SIL forms, points submission and follow-up details. Coordinator observation slots have no rubric. Use saved YES/NO; blank or error values are unknown. A NO does not establish lateness. Peer observer team is distinct from the observed person’s team. Global week filters do not apply to observations, which have their own round filter. The analytical assistant remains limited to accountability/timekeeping data. Refresh workbook links and save in Excel before upload.
