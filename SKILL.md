---
name: study-plan-builder
description: Create or revise personalized, multi-sheet study-plan workbooks (.xlsx) from a structured JSON learning plan. Use when the user asks for a learning roadmap, weekly plan, daily tasks, weekly check-ins, curated resources, milestones, or a complete self-study tracker in Excel. Includes a de-identified embedded-software example.
license: MIT
metadata:
  version: "1.0.0"
  language: en
---

# Study Plan Builder

Turn a learning goal into a polished, editable `.xlsx` workbook: a guide, a
weekly roadmap, daily tasks, weekly check-ins, a resource list, milestones, and
a review template. The generator is fully data-driven by a JSON specification.

The included worked example is a 16-week embedded-software plan
(16 weeks, 112 daily tasks, 216 planned hours, 24 resources, 6 milestones).
It is a de-identified template, not a fixed curriculum: replace the content
to fit the learner, goal, available time, and local job market.

## What you get

Every generated workbook has seven visible sheets:

| Sheet | Purpose |
|---|---|
| Guide | Learner snapshot, weekly rhythm, rules, live progress dashboard, long-term path |
| Roadmap | One row per week: theme, knowledge points, resources, lab, acceptance, job-search action |
| Daily Tasks | One row per study day: hours, task type, where to learn, concrete task, deliverable, status dropdown |
| Weekly Check-in | Plan hours and completed task count pulled from Daily Tasks; prompts for reflection |
| Resources | Curated learning resources with language labels, priority, exact sections, and usage advice |
| Milestones | Evidence-based checkpoints and a fallback when a checkpoint is missed |
| Review Template | Reusable checklist / reflection / cause-chain prompts |

The workbook uses formulas, not pasted numbers, for the dashboard and weekly
rollups. It also includes filters, frozen panes, status dropdowns, conditional
formatting, clickable resource links, and print-ready landscape setup.

## Requirements

- Python 3.10 or newer
- `openpyxl` (see `requirements.txt`)

No network access is required to build a workbook. To verify calculated values
without opening Excel/WPS, use a spreadsheet engine such as LibreOffice or Excel
automation; `openpyxl` only writes the formulas.

## Quick start

From the skill root:

```bash
python -m pip install -r requirements.txt

# 1. Validate the bundled example without writing a file
python scripts/build_study_plan.py \
  --spec examples/embedded-software-16-week/study-plan.json --check

# 2. Build the example workbook
python scripts/build_study_plan.py \
  --spec examples/embedded-software-16-week/study-plan.json \
  --out examples/embedded-software-16-week/16-week-embedded-software-study-plan.xlsx
```

PowerShell (Windows):

```powershell
python scripts\build_study_plan.py --spec examples\embedded-software-16-week\study-plan.json --check
python scripts\build_study_plan.py --spec examples\embedded-software-16-week\study-plan.json --out examples\embedded-software-16-week\16-week-embedded-software-study-plan.xlsx
```

If `--out` is omitted, the workbook is written next to the spec using
`meta.output_name` (default `study-plan.xlsx`). `--check` prints JSON statistics
and exits non-zero if validation fails.

## Workflow

1. **Clarify the goal and constraints.** Ask for the target role or skill,
   current level, start date, hours per week, preferred language, hard
   deadlines, and what “done” must look like (project, portfolio, certificate,
   interview readiness). Do not invent credentials, measurements, or personal
   facts.
2. **Design the learning path before the rows.** Use
   `references/planning-method.md`: phase progression, one primary resource per
   topic, concrete outputs, spaced retrieval, weekly review, and portfolio
   evidence.
3. **Write the JSON spec.** Start from the example rather than an empty file.
   Copy the schema in `references/spec-schema.md`. Write in the learner's
   language unless asked otherwise. Every daily task needs five fields:
   `hours`, `kind`, `where`, `task`, `deliver`.
4. **Validate and build.**
   ```bash
   python scripts/build_study_plan.py --spec path/to/spec.json --check
   python scripts/build_study_plan.py --spec path/to/spec.json --out path/to/plan.xlsx
   ```
5. **Recalculate and verify.** Open the file in Excel/WPS/LibreOffice and allow
   recalculation, or recalculate with an available spreadsheet tool, then save.
   Check the dashboard values, weekly planned hours, status dropdowns, filters,
   and at least the Guide, Roadmap, Daily Tasks, and Resources sheets visually.
6. **Deliver.** Give the `.xlsx` to the user with a short note on how to use it:
   edit statuses and actual hours in Daily Tasks; fill Weekly Check-in each
   week; update the resource list when links change.

## Authoring rules that keep the plan usable

- **Be specific about where to learn.** `where` should name the resource and an
  exact chapter, section, page, or playlist episode. “Watch a video” is not
  enough. Prefer sources the learner can access in their language; mark
  optional/backup English references as such.
- **Separate learning from doing.** `learn` is what to understand; `lab`, `task`,
  and `deliver` are what must be produced. Avoid a plan that only says “read”
  or “watch”.
- **Make hours honest.** Use realistic weekday/weekend rhythms, include rests
  and holidays, and keep a fallback rhythm for busy weeks. Planned total hours
  are the sum of `days[].hours`.
- **Plan retrieval.** Include daily recall cards, weekly self-testing, and
  periodic review of earlier mistakes. Do not rely on passive re-reading.
- **Make outcomes observable.** Acceptance criteria should be testable: code,
  waveform, test report, benchmark, demo, commit, write-up, or mock interview.
- **Do not fabricate.** If you cannot verify a resource, metric, benchmark, or
  claim, omit it, label it as an assumption, or replace it with a verifiable
  task. Never turn a target number into a claimed achievement.
- **De-identify public examples.** Replace names, schools, employers, contact
  details, project numbers that identify the person, and progress notes. Reset
  statuses to the initial value when publishing a starter template.
- **Keep one primary resource per topic.** Too many parallel courses increase
  switching cost. Put alternatives in the resource list as optional/backup.

## Editing an existing workbook

Always edit the **JSON spec** and rebuild; do not hand-edit generated cells.
Keep the spec next to the workbook (or in version control), update it, rebuild
to the same output path (or a new version), recalculate, and re-check. If the
workbook is locked by Excel, close it or build to a new filename.

To create a different plan, copy the example directory, edit `study-plan.json`,
and change `meta.title`, dates, phase names, copy, weeks, resources, and
milestones. The generator accepts **at most 7 days per week** and a different
number of days per week is allowed; days are consecutive from the week start.
The example has 16 weeks; the generator works with any positive number of weeks.
Resources, milestones, and review sections may be arrays with varied lengths.

## Files in this skill

| Path | Use |
|---|---|
| `scripts/build_study_plan.py` | Generator and validator |
| `references/spec-schema.md` | Full JSON field reference and examples |
| `references/planning-method.md` | How to design a credible learning plan |
| `examples/embedded-software-16-week/study-plan.json` | De-identified embedded-software example spec |
| `examples/embedded-software-16-week/16-week-embedded-software-study-plan.xlsx` | Recalculated example workbook |
| `docs/preview-guide.png`, `docs/preview-daily.png` | Preview screenshots of the example |

## Notes and limitations

- Chinese copy is the default for the example, but the generator accepts any
  Unicode text; labels and headers are data-driven.
- The phase color palette automatically cycles in first-appearance order.
- The workbook is designed for desktop Excel/WPS/LibreOffice. Some mobile
  viewers may not support formulas, dropdowns, or conditional formatting.
- The generator does not fetch or validate URLs. Resource quality and link
  availability are the author's responsibility; re-check before delivery.
- This skill creates a plan, not a guarantee of learning outcomes. Practice,
  feedback, and evidence still belong to the learner.
