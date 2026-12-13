> This module is now part of the SI Program Workspace. Deploy the entire master repository, preserving the `transition/` directory. The standalone deployment instructions below are historical.

# SI Semester Resource Generator

One browser-based tool for creating the semester planning sheet submission folders, SI Accountability Tracker, Timekeeping Tracker, Observation Tracker and Observation Sign Up. No Python installation or server is required for users. The site runs Python locally in a Web Worker using the pinned Pyodide 0.27.7 runtime and lxml. It needs internet access to load the runtime and site files.

## One-time setup (repository maintainer)

**Do not upload any roster, generated tracker, or completed planning sheet to GitHub.** The `templates/` directory contains a de-identified accountability template, a synthetic timekeeping template, and the supplied blank planning template. The templates and source also contain internal SharePoint resource URLs, including stable sharing links. Review these and obtain institutional approval before publishing. A private GitHub repository does not automatically make its Pages website private. Use an approved restricted Pages deployment or an internal static host if the templates/URLs are not approved for public release. Never share a live roster via the website repository.

1. Create a GitHub repository, e.g. `SI-Semester-Generator`.
2. Upload the contents of this folder (not the enclosing folder) to the default branch. Include `index.html`, `app.js`, `worker.js`, `style.css`, `config.json`, all three Python scripts, and the `templates` directory (including the fictional example roster and observation layout/style files).
3. The four form/backend destinations are now built in from the FS26 Links tab. Planning, timekeeping and timecards paths are generated from the semester. Optional overrides in `config.json` support `{semester}`, `{yyterm}`, and `{semester_root}`. Verify every link in SharePoint before use.
4. The blank `One on One Agendas and Eval.docx` is bundled, with historical Office task metadata and personal author fields removed. Review institutional content before any public deployment; an optional override is available in the site.
5. In GitHub, Settings → Pages → Build and deployment → Deploy from a branch → select the default branch and `/ (root)` → Save. If Pages access policy does not allow a suitable restricted deployment, use an approved internal static host. Do not publish before checking the privacy note above.
6. Open the Pages URL and run one test with the new semester roster. Use desktop Excel to check the workbooks and SharePoint permissions. No sign-in to SharePoint is performed by this tool.

## Semester use

1. Refresh/save the master Courses, Sessions, & Meetings Excel in desktop Excel so lookup formulas have cached values. Download it.
2. Open the website. Upload the workbook and enter the semester code (FS26, SS27, FS27, etc.). Confirm the worksheet name. The default is `Courses, Sessions, Meetings`. If your sheet has another name, enter its exact name. Required columns: SIL, SIL Email, Role, Coordinator, SI Course, Instructor, SI Session Time, SI Session Location. Headers can be in any order together within the first 10 rows; whitespace and case are normalized. The website offers a fictional example roster with the original 19-column layout and reports available worksheets or missing headers rather than generating incomplete resources.
3. Optional: change the week settings, HIGH thresholds, supervisor names, competition policy, accountability points limits, observation slots, whether to include teaching coordinators in planning folders, or any resource links. By default, the planning workflow includes coordinator teaching assignments because the original planning script did not exclude them. Accountability excludes coordinators. Timekeeping has separate logs.
4. Click Generate all resources and then Download semester ZIP. Extract it into a private directory. The ZIP contains the accountability and timekeeping trackers, planning submissions folder, both observation workbooks in the semester Observations folder, Microsoft Forms setup lists, and `READ BEFORE SHARING.txt`.
5. Follow the website checklist. Verify the Accountability Links tab, the timekeeping N2 link, planning filename and D1 folder link, and the merged instructions and dropdowns. Fix unresolved links before sharing. Upload the outputs only to the authorized folders.

## V4: configurable semester policies

Open **Optional settings and SharePoint links**. All fields default to the previous generator's behavior. SIL and coordinator HIGH flags are based on minutes strictly greater than 840 and 950 respectively; blank entries remain blank. Both timekeeping logs begin at week 0. The coordinator last week can be set independently; if blank it matches the SIL log. Competition starts at week 3 and ends at the last shared week unless overridden. Every competition week must be present in both logs. Excluded weeks apply to the per-coordinator running average only, not total hours or the overall average. By default the competition waits for a complete team; turning this off uses the full team denominator and treats missing counts as zero. The competition points value changes the manual-award column heading, not an automatic award calculation.

Supervisor/reviewer names default to `program supervisor`. Accountability points entry accepts integers from -30 through 30 by default, inclusive. Each teaching coordinator has two observation slots per round by default. Two rounds, observation rubric thresholds, dropdown choice lists and backend column mappings remain fixed to the template. Correction form backend and point system link overrides are available in addition to the existing link fields. `READ BEFORE SHARING.txt` records the selected settings. Maintainers can change website defaults in `config.json` without changing Python code.

V4 native generation tests used SS27 with defaults and custom thresholds (721/931), separate week counts, competition dates, completion policy, award label, supervisor names, accountability limits, observation slots and URL overrides. Output counts, generated formulas, validations, and XML structure were checked; invalid settings were rejected. JavaScript syntax and field IDs were checked. Live browser/Excel/SharePoint tests remain necessary.

## Defaults and behavior

- Accountability: 15 weeks, SILs only, 9 list dropdowns and 4 points validations; row 2 merges H2:I2, J2:K2, Q2:R2; dynamic points formulas and filter. The completed FS26 workbook confirms all three merged pairs and the seven Links-tab destinations. The dropdown lists use workbook named ranges.
- Timekeeping: weeks 0–16, competition 3–16, same generator logic as previous script, generic supervisor labels, permanent correction form/point-system links. Template uses fictitious names which are fully replaced on generation.
- Planning: `{first} - {course} - {instructor last}` folders, `{first} {last initial}. PS {semester}.xlsx`; D1 dynamically updated, B1/C1 unchanged. One folder per person in the uploaded roster; duplicate names or folder collisions fail explicitly. The input must contain one roster row per person. Teaching coordinators included by default to match the transition checklist; N/A, none, TBD, dash, or blank session time is not a teaching assignment.
- The website does not calculate or refresh external Excel lookup formulas. It reads saved values only. The site never calls SharePoint; permission and URL validation is a manual step.
- The downloadable archive is generated in memory and no user file is saved on GitHub. The runtime is loaded from a third-party CDN, so use an approved deployment and review its dependency policy; do not expose internal links or templates publicly without approval.

## Local testing / maintenance

Use `python -m http.server 8000` in this folder, then open `http://localhost:8000`. Direct `file://` opening is not supported. The worker needs CDN access. For command-line testing install `lxml`, then run `python -c "import generator as g; print(g.generate('path/to/roster.xlsx','SS27'))"`. This does not require a browser. `config.json` controls browser defaults; `generator.py` controls naming, validation and workbook generation; `timekeeping.py` is the existing XML-based timekeeping generator. The templates are deliberately not semester-specific; do not replace with a real completed tracker. No actual roster or generated output should be committed.

## Verification status

The Python generation engine was run against the provided SS27 roster: 36 SILs, 7 coordinators, 540 accountability rows, 612 SIL weekly timekeeping records, 119 coordinator weekly records, 40 planning folders (36 SILs and 4 teaching coordinators); 3 non-teaching coordinators with N/A session times are excluded from planning and host lists. Both observation workbooks have been generated and structurally validated: 36 SIL rows per round, 16 coordinator observation slots, 144 leadership/peer tracker rows. The real blank agenda and all seven accountability Links-tab destinations are now included. The browser wrapper is provided for deployment; the actual hosted browser flow and Microsoft Excel UI/SharePoint access require a live smoke test after deployment.

## Microsoft Forms setup

The ZIP includes three roster-derived alphabetical lists: observation session hosts, roster-derived observers, and coordinators. Add Pro Staff, GA, and any eligible coordinators not present in the roster manually. The tool does not edit live Forms, archive/reset live response backends, or assign observers automatically.

## Observation workbooks (V3)

- Preserve the original instructions, scoring key and worksheet names (the coordinator sheet's trailing space was removed). Both peer sign-up rounds use the session-hosting SIL roster, with blank observer assignments, backup preferences, dates and notes. Yellow conditional formatting marks unassigned first-preference slots; observers have a roster-derived dropdown.
- The tracker creates two observation slots per teaching coordinator per round; four SIL evaluation sheets (two leadership, two peer), with the original five 0–2 scoring categories. All historical names, dates, ratings, notes and external response caches are excluded. The original table-based layouts are recreated as filterable ranges with original column styles/widths; they are not an exact Excel UI clone. Extra observations can be handled manually; do not assume additional rows automatically extend every formula or validation.
- Peer observer names are linked to the generated sign-up workbook; the observer coordinator/email use the new roster lookup sheet. Leadership emails include current coordinators; add Pro Staff, GA and other staff manually. Preferred names are blank unless an optional Preferred Name roster column is available.
- Both workbooks reference the actual original observation response backend path. The expected backend worksheet is `Current semester`, the helper key column is BE (host + observer + round), date F, scores O/W/AH/AM/AV. There is no backend file in the supplied materials. These are preserved from the original formulas, not verified against live responses. Use the optional backend link override if necessary. Keep both generated files in the same directory. Excel may require Data > Workbook Links > Change Source after uploading to SharePoint. Verify against a real response before using points or completion status. A repeated host/observer/round combination is ambiguous and must be manually reviewed.
- The original key gives facilitation 10–40 and learning strategies/CLTs 4–10. V3 uses these ranges, leaves unavailable scores blank, and marks out-of-range scores CHECK rather than awarding points. Total is blank until all five point values are numeric.
- No live forms, SharePoint folders, permissions, response archives, meeting agendas, training materials, weekly emails or other transition resources are modified.

### Verification
The native Python generator passed SS27 and a fictional FS28 test, missing-column and wrong-sheet tests, and a custom-sheet-name test. ZIP/XML structure was validated and both JS files passed Node syntax checks. Browser/Pyodide execution on the actual hosted site, Excel rendering/recalculation and live SharePoint links remain to be tested. The example roster is fictional rather than the real previous roster, so publishing it does not expose student details.
