# SI Program Workspace

Three browser-based tools, combined into a single GitHub Pages website. No real rosters, completed trackers or student outcome data are included. The only example roster is the fictional format guide in the semester transition module.

## Deploy

1. Create a new repository, suggested name `SI-Program-Workspace`.
2. Extract the deployment ZIP. Upload its **contents** to the repository root, keeping the three module directories and all template files intact. Do not flatten directories. Root `index.html` is the portal.
3. Go to Settings → Pages → Deploy from a branch → `main` → `/ (root)` → Save.
4. Visit the URL shown by GitHub Pages, e.g. `https://<username>.github.io/SI-Program-Workspace/`.

All internal links use relative paths. No server or installation is needed; use a current version of desktop Chrome/Edge. Semester transition needs internet access to download Pyodide and lxml. The other tools use local JavaScript only. The existing separate repositories can remain as they are; the master site contains all three tools and does not depend on those repositories.

## Workspaces

| Module | Uploads | Output |
| --- | --- | --- |
| `transition/` | Master roster | Planning sheets and agendas, accountability and timekeeping trackers, observation tracker and sign-up, Forms option lists, checklist |
| `analytics/` | Accountability tracker, timekeeping tracker, roster; optional observation tracker | Interactive analytics, cohort comparisons, rankings, follow-up queue, local analytical assistant; observation page only when supplied |
| `report/` | One data workbook containing BOTH `<semester> CaRT+TC+Visits` and `<semester> Raw TC Data` sheets; separate roster | Original-format Excel summary and course worksheets; methodology/data quality on website |

See module READMEs for field definitions and detailed behavior. All report sheet names are editable; defaults follow the selected FS/SS semester code. Both data sheets must be present in the same data workbook, with the required columns and data rows. The report page displays the required columns, data-format guidance and every proxy. It preserves the legacy recorded-event-hours proxy and clearly distinguishes it from attendance-weighted estimated hours.

## Observation analysis

The optional fourth analytics upload expects the current Observation Tracker with the five existing tracking sheets (coordinator, leadership rounds 1/2, peer rounds 1/2). The Key and Leadership emails sheets are not needed for analysis. Completion uses saved form YES/NO; errors and blanks are unknown, not infractions. Results include counts, observer workload, unassigned slots, category-level 0–2 rubric points, total 0–10 for fully scored completed forms, points submission, and follow-up details. Coordinator observations do not contain scoring fields. Round filters are independent of global week filters; other filters apply to the observed person. The observer team in peer observations is not the observed person's team. A blank round in a numbered sheet is inferred with a warning; invalid identities and contradictory rounds are excluded. Refresh live links and save in desktop Excel first. The existing local assistant still analyzes accountability and timekeeping, not observation fields.

## Privacy

The website does not store uploads or send them to an analysis server. Navigation between workspaces discards the active in-memory dataset, so upload files again when returning. GitHub Pages may be public even when its repository is private. This package includes institutional templates and internal SharePoint links in the transition module, which need institutional approval before public hosting. Use an approved internal host if necessary. Never publish real source files or generated resources. No passwords or personal records are bundled. The supplied blank agenda has been cleaned of historical Word task metadata and personal author fields; its visible content is unchanged.

## Validation

Browser component tests with uploaded FS26 workbooks covered all existing analytics pages, optional observation page and filters, clearing/reimporting without observation data, and with observations. SS26 report generation and download, wrong raw sheet detection and custom sheet input were checked. The generated workbook passed ZIP integrity checks. The portal/subpage links and relative asset paths were checked statically. The browser environment blocked direct HTTP navigation; the tests injected the real HTML and JS into Chromium. Live GitHub Pages navigation, transition worker/CDN execution in the deployed site, Microsoft Excel visual checks and live SharePoint lookup refresh remain to be verified. Transition Python code is carried forward from V4, apart from the navigation wrapper and blank agenda metadata cleanup.
