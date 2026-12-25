# Study Plan Builder

**A reusable Agent Skill that turns a structured learning plan into a polished, formula-driven Excel workbook.**

Describe the learner, the goal, the timeline, and the resources in a JSON spec.
The generator produces a ready-to-edit `.xlsx` with a roadmap, daily tasks,
weekly check-ins, a curated resource list, milestones, and a review template.

The bundled example is a **16-week embedded-software study plan** built for a
Chinese-speaking undergraduate moving toward embedded software, then embedded
AI, then architecture. The published example is de-identified and reset to a
clean “not started” state.

![Guide sheet preview](docs/preview-guide.png)

## What is an Agent Skill?

An Agent Skill is a small, portable instruction package that an AI coding
assistant can load when a task matches its description. This repository follows
the common `SKILL.md` convention: the YAML front matter tells the agent *when*
to use the skill, and the Markdown body tells it *how* to do the work well.

## Features

- **Seven connected worksheets** — Guide, Roadmap, Daily Tasks, Weekly Check-in,
  Resources, Milestones, Review Template.
- **Live formulas** — a dashboard counts tasks and hours; weekly rows pull plan
  hours, completed tasks, and completion rate from Daily Tasks.
- **Built for daily use** — status dropdowns, conditional formatting, filters,
  frozen panes, wrapped text, and automatic row heights.
- **Resources that tell you where to start** — language label, priority, exact
  chapters or playlist episodes, and a suggested deliverable.
- **Data-driven and reusable** — any subject, any positive number of weeks, up
  to seven study days per week; all titles, tasks, and labels come from JSON.
- **Safe to share** — the example removes personal identifiers and resets
  progress fields.

![Daily tasks sheet preview](docs/preview-daily.png)

## Quick start

Requirements: **Python 3.10+** and **openpyxl**.

```bash
python -m pip install -r requirements.txt

# Validate the example (no workbook written)
python scripts/build_study_plan.py \
  --spec examples/embedded-software-16-week/study-plan.json --check

# Build the example workbook
python scripts/build_study_plan.py \
  --spec examples/embedded-software-16-week/study-plan.json \
  --out examples/embedded-software-16-week/16-week-embedded-software-study-plan.xlsx
```

PowerShell:

```powershell
python scripts\build_study_plan.py --spec examples\embedded-software-16-week\study-plan.json --check
python scripts\build_study_plan.py --spec examples\embedded-software-16-week\study-plan.json --out examples\embedded-software-16-week\16-week-embedded-software-study-plan.xlsx
```

If `--out` is omitted, the workbook is written beside the spec using
`meta.output_name`. `--check` prints JSON statistics and exits non-zero on
validation errors.

> **Recalculate before sharing.** `openpyxl` writes formulas but does not
> compute them. Open the workbook in Excel, WPS, or LibreOffice to let it
> calculate and save, or use your spreadsheet tool to recalculate it. The
> bundled example workbook has already been recalculated.

## The bundled example

| Item | Value |
|---|---|
| Plan | Embedded-software foundation → projects → Linux / IoT / embedded AI → interview execution |
| Timeline | 2026-12-21 to 2027-04-11 (16 weeks) |
| Daily tasks | 112 |
| Planned hours | 216 |
| Weekly rhythm | Weekdays 1.5 h each + Saturday 4 h + Sunday 2.5 h; Spring Festival weeks reduced to 12 h / 8 h |
| Resources | 24 curated items |
| Milestones | 6 evidence-based checkpoints |
| Language | Chinese learner-facing content |

The example is intentionally complete enough to show the level of detail a
good plan should have: every study day names *where* to learn and *what* to
produce. Use it as a template, not as a fixed prescription. The English
documentation uses the example to explain the schema.

See [`examples/embedded-software-16-week/study-plan.json`](examples/embedded-software-16-week/study-plan.json)
for the full input and
[`examples/embedded-software-16-week/16-week-embedded-software-study-plan.xlsx`](examples/embedded-software-16-week/16-week-embedded-software-study-plan.xlsx)
for the generated workbook.

## How it works

```text
study-plan.json
      │
      ▼
validate_spec()  ──► clear errors + statistics (--check)
      │
      ▼
build()          ──► styles, formulas, dropdowns, links, print setup
      │
      ▼
study-plan.xlsx  ──► recalculate in Excel / WPS / LibreOffice
```

The Python script does not need a network connection. It reads a UTF-8 JSON
spec, validates the required structure, and writes a styled `.xlsx` with
`openpyxl`. Use `--check` before building whenever you edit the spec.

### Specification in one minute

A spec has five top-level keys:

```json
{
  "meta": {},
  "weeks": [],
  "resources": [],
  "milestones": [],
  "review": {"sections": []}
}
```

- `meta` holds titles, `start_date`, learner snapshot, weekly rhythm, rules,
  dashboard labels, and long-term path. See
  [`references/spec-schema.md`](references/spec-schema.md) for every field.
- `weeks[]` holds `phase`, `theme`, `learn`, `res`, `lab`, `accept`, `job`, and
  a `days[]` array. Each day requires `hours`, `kind`, `where`, `task`,
  `deliver`; optional fields are `status`, `actual_hours`, and `note`.
- `resources[]` holds `module`, `name`, `language`, `type`, `url`, `priority`,
  `sections`, and `how`. URLs are optional; an empty value renders `—`.
- `milestones[]` holds `time`, `milestone`, `evidence`, `criteria`, and
  `fallback`.
- `review.sections[]` holds `title`, `type` (`checkbox`, `fields`, or
  `arrows`), and `items`.

Copy strings may use these optional placeholders:
`{weeks}`, `{tasks}`, `{hours}`, `{start}`, `{end}`, `{title}`, `{learner}`.

## What the sheets contain

| Sheet | Rows / columns | Notes |
|---|---|---|
| `使用说明` / Guide | Learner snapshot, rhythm table, numbered rules, 7-row dashboard, long-term path | The dashboard automatically reads Daily Tasks column I |
| `16周路线` / Roadmap | One row per week | Phase badge colors, theme, knowledge points, main resource, lab, acceptance, job-search action |
| `每日任务` / Daily Tasks | One row per study day | Column F is “where to learn”; column G is the concrete task; column I is a status dropdown |
| `每周打卡` / Weekly Check-in | One row per week | Plan hours, completed tasks, and completion rate are formulas; reflection fields are manual |
| `资源清单` / Resources | One row per resource | Language and priority color coding; clickable links; exact sections; how to use |
| `里程碑` / Milestones | One row per checkpoint | Must-show evidence, pass criteria, fallback |
| `复盘模板` / Review | Three reusable prompt blocks | Checkboxes, free-text fields, cause-chain arrows |

Default sheet names are English-independent Chinese labels matching the example;
`meta.sheet_names` can override any of `guide`, `roadmap`, `daily`, `weekly`,
`resources`, `milestones`, and `review`. In the example only `roadmap` is
overridden to `16周路线`.

## Repository layout

```text
study-plan-builder/
├── SKILL.md                         # Agent-facing instructions and triggers
├── README.md                        # This guide
├── LICENSE                          # MIT
├── requirements.txt                 # openpyxl
├── .gitignore
├── scripts/
│   └── build_study_plan.py          # Validator + workbook generator
├── references/
│   ├── spec-schema.md               # Full JSON field reference
│   └── planning-method.md           # How to design a credible plan
├── examples/
│   └── embedded-software-16-week/
│       ├── study-plan.json
│       ├── 16-week-embedded-software-study-plan.xlsx
│       └── README.md                # Example-specific notes (optional)
└── docs/
    ├── preview-guide.png
    └── preview-daily.png
```

## Designing good plans

The generator handles layout; the author handles credibility. The short
checklist:

1. Start from the learner's target and constraints, not from a list of courses.
2. Sequence phases so later work uses earlier skills.
3. Name one primary resource per topic and point to exact sections.
4. Make each day end with an artifact: code, notes, a test, a diagram, a
   benchmark, or a recording.
5. Add retrieval and reflection: daily cards, weekly self-tests, interview
   questions, failure reviews, and spaced revisits.
6. Keep every metric and project claim traceable to evidence. Never fabricate.
7. Avoid more than 7 consecutive days in a week; include rest and a fallback
   plan for busy weeks.

Read the full method in [`references/planning-method.md`](references/planning-method.md).

## Publishing to GitHub

This directory is initialized as a Git repository with an initial commit. If
you are publishing from your machine:

```bash
git remote add origin https://github.com/<your-github-username>/study-plan-builder.git
git branch -M main
git push -u origin main
```

Create an empty repository on GitHub first (no README or license, so the push
does not conflict). `gh` CLI is optional; you can also create the repository in
the browser. The included `LICENSE` uses a generic placeholder name; replace it
with your preferred copyright holder before publishing if desired.

## License

MIT — see [`LICENSE`](LICENSE). The example's learning resources belong to
their respective authors and are linked, not redistributed.
