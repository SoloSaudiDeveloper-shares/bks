# bks

## Production Plan Template

`Production_Plan_Template.xlsx` is a production plan and portfolio status report template for a
multimedia/production department. It ships with **fictional sample data** (Project Alpha, Team Member 1, ...)
so every view is populated; clear it and type your own (see the Guide sheet, section 6).

`Production_Plan_Template_AR.xlsx` is the same workbook in Arabic: right-to-left sheets, Arabic sheet names,
labels, dropdown values, guide and sample data (المشروع (أ)، عضو الفريق 1 ...). Its formulas and results are
identical to the English version. The sheets are: لوحة المعلومات، المشاريع، الجدول الزمني، المعالم،
المخاطر والمشكلات، الفريق، سجل التغييرات، الإعدادات، الدليل.

| Sheet | Purpose |
|---|---|
| Dashboard | One-page management view: KPIs, health doughnut, status bars, delivery pipeline, sorted status table, look-ahead, top risks |
| Projects | **Main input.** One row per project (up to 60); grey columns calculate automatically |
| Timeline | Automatic 52-week Gantt chart, coloured by health, with progress, slip and milestones |
| Milestones | Optional checkpoints shown on the Timeline and in the look-ahead |
| Risks & Issues | RAID log with probability × impact scoring and a risk matrix |
| Team | Team list (feeds the Lead/Owner dropdowns) and workload against capacity |
| Change Log | Change control and re-baselining record |
| Settings | Status date, reporting period, RAG thresholds, weekend, holidays, dropdown lists |
| Guide | How to use it, health rules, status and phase definitions, Data Check rules, reading the Dashboard, milestone / risk / change-type reference, common questions |

### Starting your own plan

1. Clear the sample data: Projects `C7:O66`, Team `B7:D31`, Milestones `B7:G106`,
   Risks & Issues `C7:L56`, Change Log `C7:L56`, and on Settings `C6`, `C8`, `C9` and the Programs list `H7:H26`.
2. Settings: department name, reporting period, status date (blank = today), weekend, public holidays.
3. Team: names, roles and capacity (active projects each person can lead at once).
4. Projects: name, lead, priority, status, start date, end date and % complete
   (optional: program, type, phase, forecast end, notes).
5. Optional: milestones, risks/issues and change requests.
6. Fix every row whose Data Check (last column on Projects) is not OK. Besides missing data it flags
   contradictions such as a Closed phase with an open status, a Completed project without an actual end date
   or a Not Started project with progress. The phase rules use the first and last phase of the Settings list.

### Rebuilding and testing

```
python tools/build_production_plan.py                 # Production_Plan_Template.xlsx
python tools/build_production_plan.py --lang ar       # Production_Plan_Template_AR.xlsx
```

The Arabic version is produced from the same generator: `tools/i18n_ar.py` translates every text, formula
literal, number format, validation message and sheet name and turns the sheets right-to-left, using the
dictionary in `tools/i18n_ar_text.py`. A build that meets an untranslated text writes it to `<file>.missing.json`.

`--data file.json` replaces the sample data (keys: `settings`, `team`, `projects`, `milestones`, `risks`,
`changes`, `programs`, `holidays`, `types`, `phases`).

`tools/tests/run_tests.py` builds the workbook from many datasets (empty, rule boundaries, randomised
60-project plans for each weekend option, gaps, list growth, a renamed phase list), recalculates it in LibreOffice and checks every
calculated value, the chart sources, the Gantt bars and the data-validation rules against an independent Python
model. Set `RECALC_SCRIPT` to a LibreOffice recalculation script that prints a JSON summary with `total_errors`;
set `PLAN_LANG=ar` to run the same checks against the Arabic workbook.
