# Example: 16-Week Embedded Software Study Plan

This directory is a complete, de-identified example for the `study-plan-builder`
skill.

| File | What it is |
|---|---|
| `study-plan.json` | Full input specification (16 weeks, 112 days, 24 resources, 6 milestones) |
| `16-week-embedded-software-study-plan.xlsx` | Generated workbook, recalculated and visually checked |

The learner-facing content is in Chinese, matching the example persona.
Personal identifiers were replaced with “示例学员 / 示例高校”, and all progress
fields were reset to `未开始`.

## Rebuild

From the repository root:

```bash
python scripts/build_study_plan.py \
  --spec examples/embedded-software-16-week/study-plan.json --check
python scripts/build_study_plan.py \
  --spec examples/embedded-software-16-week/study-plan.json \
  --out examples/embedded-software-16-week/16-week-embedded-software-study-plan.xlsx
```

Then recalculate the output with Excel, WPS, or LibreOffice before sharing.

## Adapt it

1. Copy this directory to a new example name.
2. Change `meta.title`, `meta.start_date`, `meta.output_name`, and `meta.info`.
3. Rewrite `weeks` and its `days` for the new goal; keep each day's
   where / task / deliverable concrete.
4. Replace `resources`, `milestones`, and `review.sections` as needed.
5. Run `--check`, build, recalculate, and inspect the workbook.

Useful examples inside the spec:

- `weeks[0].days[0]`: a learning day with a named video episode range and output.
- `weeks[2].days[5]`: a weekend project with an explicit acceptance artifact.
- `meta.resource_notes`: step-by-step guidance for a learner who does not know
  where to start.
- `review.sections`: checkbox, fields, and arrows prompt types.

The plan is a template, not a compulsory syllabus. Adjust dates, hours, tools,
and resource choices to the actual learner and the roles they target.
