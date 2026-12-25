# Study Plan JSON Specification

This reference documents every field the bundled generator reads. The source of
truth is `scripts/build_study_plan.py`; `examples/embedded-software-16-week/study-plan.json`
is a complete, de-identified example.

The spec is a UTF-8 JSON object. Keep it in the same directory as, or version
control it beside, the workbook it builds.

```json
{
  "meta": {},
  "weeks": [],
  "resources": [],
  "milestones": [],
  "review": { "sections": [] }
}
```

`meta`, `weeks`, `resources`, `milestones`, and `review` are all expected at the
top level. `weeks` must be non-empty. `resources` and `milestones` may be empty
arrays, and `review.sections` may be empty, although the example includes all
three.

## Template variables

Optional `{placeholders}` are filled in copy strings (titles, subtitles, notes,
rules, rhythm cells, long-path cells, week/day/resource/milestone text, review
text). Unknown braces are left untouched.

| Variable | Value |
|---|---|
| `{weeks}` | Number of entries in `weeks` |
| `{tasks}` | Total daily-task rows |
| `{hours}` | Sum of `days[].hours` (integer when whole) |
| `{start}` | `meta.start_date` in ISO format |
| `{end}` | Last day of the final week |
| `{title}` | `meta.title` |
| `{learner}` | `meta.learner` (or empty) |

Use doubled braces `{{` / `}}` only when you intend literal braces; malformed
format strings are returned unchanged.

## `meta`

| Field | Required | Type | Description |
|---|---|---|---|
| `title` | yes | string | Workbook title shown on the Guide sheet and used as a fallback property title |
| `start_date` | yes | ISO date string | Week 1 starts on this date (`YYYY-MM-DD`); dates are derived sequentially |
| `subtitle` | no | string | Band beneath the title; placeholders allowed |
| `learner` | no | string | Used by the `{learner}` placeholder; the example uses a de-identified label |
| `output_name` | no | string | Default output filename when `--out` is omitted (default `study-plan.xlsx`) |
| `info` | no | array of objects | Guide snapshot rows: `{"label": "...", "value": "..."}` |
| `rhythm_title` | no | string | Heading for the weekly rhythm section |
| `rhythm_headers` | no | 4 strings | Column labels for the rhythm table |
| `rhythm` | no | array of 4-item arrays | Rows such as `["周一至周五", "1.5h/天", "任务", "产出"]` |
| `rhythm_note` | no | string | Optional full-width note under the rhythm table |
| `rules_title` | no | string | Heading for the rules section |
| `rules` | no | array of strings | Numbered `01`, `02`, … rules |
| `dashboard_title` | no | string | Heading above the live dashboard |
| `dashboard_note` | no | string | Note below the dashboard |
| `long_path_title` | no | string | Heading for the long-term path section |
| `long_path_headers` | no | 4 strings | Column labels for the long-term path table |
| `long_path` | no | array of objects | Each row: `{"when", "stage", "focus", "proof"}` |
| `long_path_note` | no | string | Optional note under the long-term path |
| `roadmap_title` | no | string | Roadmap sheet title |
| `roadmap_subtitle` | no | string | Roadmap sheet subtitle |
| `roadmap_headers` | no | 9 strings | Override roadmap headers |
| `roadmap_widths` | no | 9 numbers | Override roadmap column widths |
| `roadmap_note` | no | string | Amber note row after the roadmap table |
| `daily_title` | no | string | Daily sheet title; default includes `{weeks}` and `{tasks}` dynamically |
| `daily_subtitle` | no | string | Daily sheet subtitle |
| `daily_headers` | no | 11 strings | Override daily-task headers |
| `daily_note` | no | string | Note placed below the Daily Tasks rows (row `last_daily + 2`) |
| `weekly_title` | no | string | Weekly check-in title |
| `weekly_subtitle` | no | string | Weekly check-in subtitle |
| `weekly_headers` | no | 12 strings | Override weekly headers |
| `resources_title` | no | string | Resources sheet title |
| `resources_subtitle` | no | string | Resources sheet subtitle |
| `resource_headers` | no | 8 strings | Override resource headers |
| `resource_notes_title` | no | string | Heading for the guidance block beneath Resources |
| `resource_notes` | no | array of objects | Each `{"text": "...", "tone": "..."}`; tones: `teal`, `blue`, `amber`, `green`, `purple` |
| `milestones_title` | no | string | Milestones sheet title |
| `milestones_subtitle` | no | string | Milestones sheet subtitle |
| `milestone_headers` | no | 5 strings | Override milestone headers |
| `sheet_names` | no | object | Override any default sheet name: keys `guide`, `roadmap`, `daily`, `weekly`, `resources`, `milestones`, `review` |
| `property_title` | no | string | `.xlsx` document title property; default is `{title}` |
| `creator` | no | string | Document creator property; default `study-plan-builder` |
| `subject` | no | string | Document subject property |

### Default sheet names

```json
{
  "guide": "使用说明",
  "roadmap": "学习路线",
  "daily": "每日任务",
  "weekly": "每周打卡",
  "resources": "资源清单",
  "milestones": "里程碑",
  "review": "复盘模板"
}
```

Override them only if you want different labels, for example:

```json
"sheet_names": {"roadmap": "16周路线"}
```

Formula references use the overridden names, so sheet names with spaces or
apostrophes are escaped. For best compatibility, keep names short and avoid
leading/trailing spaces.

## `weeks`

Each element is a weekly overview plus its study days.

| Field | Required | Type | Description |
|---|---|---|---|
| `phase` | yes | string | Phase or stage label; distinct values receive colors in first-appearance order |
| `theme` | yes | string | Weekly theme for the roadmap and weekly check-in |
| `learn` | yes | string | Knowledge points / what to understand |
| `res` | yes | string | Main resource and exact starting point |
| `lab` | yes | string | Hands-on practice / how to learn |
| `accept` | yes | string | Observable acceptance criteria |
| `job` | yes | string | Job-search, outreach, or portfolio action for the week |
| `days` | yes | non-empty array, ≤ 7 items | Study days for this week |
| `code` | no | string | Short week code; default `W1`, `W2`, … |
| `start_date` | no | ISO date | Override this week's start; default start_date + 7 × (week index − 1) |
| `weekly_theme` | no | string | Alternative theme displayed only on Weekly Check-in |

### `weeks[].days[]`

| Field | Required | Type | Description |
|---|---|---|---|
| `hours` | yes | number ≥ 0 | Planned hours; contributes to planned total and dashboard |
| `kind` | yes | string | Task type, e.g. reading, coding, lab, review, project, mock interview |
| `where` | yes | string | Resource + exact chapter/section/page/episode; do not leave vague |
| `task` | yes | string | Concrete action: what to learn or do |
| `deliver` | yes | string | Artifact or acceptance check due by day's end |
| `status` | no | enum | `未开始`, `进行中`, `已完成`, `跳过`; default `未开始`. The dropdown accepts these four values. |
| `actual_hours` | no | number or null | Blank by default; learner fills after study |
| `note` | no | string | Blank by default; difficulties, reflections, links |

Days are assigned weekdays consecutively starting from the week's start date:
the first day is `周一`, the second `周二`, … up to a maximum of seven days.
If you need a rest day inside a week, either omit the day (the remaining days
still advance one calendar day per item) or place a zero-hour review/rest task
explicitly if you want it listed.

Weekly rollups on the Weekly Check-in sheet read the week `code` from column A
of Daily Tasks. Therefore a custom `code` must be unique across weeks.

## `resources`

| Field | Required | Type | Description |
|---|---|---|---|
| `module` | yes | string | Skill area, e.g. `C/C++`, `MCU`, `RTOS`, `Linux`, `网络/IoT`, `嵌入式AI`, `面试` |
| `name` | yes | string | Resource title |
| `language` | yes | string | Learner-facing label, e.g. `中文视频`, `中文`, `英文`, `中文译本` |
| `type` | yes | string | Format: video playlist, official docs, manual, book, course, handbook, etc. |
| `url` | no | string | Clickable link. Empty string (or `""`) is displayed as `—`; `—` is not linked |
| `priority` | yes | string | `主线` (teal), `选读` (amber), or `备查` (purple); other values use the backup color |
| `sections` | yes | string | Exactly which chapters, sections, episodes, or pages to use and in what order |
| `how` | yes | string | How a beginner should use it, with a concrete output |

Resources are colored by `language`: values containing `英文` get the amber
English-reference treatment; everything else gets the teal local-language
treatment. Priority controls the priority badge color.

Resource guidance notes are configured separately in `meta.resource_notes`
(not inside the resource objects).

## `milestones`

Each checkpoint object requires:

| Field | Type | Description |
|---|---|---|
| `time` | string | Date, month, week range, or relative checkpoint |
| `milestone` | string | What should be true at this checkpoint |
| `evidence` | string | Artifact the learner must be able to show |
| `criteria` | string | Observable pass bar |
| `fallback` | string | What to do if the checkpoint is missed |

## `review`

```json
"review": {
  "title": "每周复盘模板",
  "subtitle": "先写事实，再写解释。每个问题都指向下一步动作。",
  "sections": [
    {"title": "本周完成", "type": "checkbox", "items": ["..."]},
    {"title": "本周卡住了什么", "type": "fields", "items": ["..."]},
    {"title": "一次真实 bug 的因果链", "type": "arrows", "items": ["现象", "假设", "验证", "修复"]}
  ]
}
```

| Field | Required | Description |
|---|---|---|
| `title` | no | Defaults to `meta.review_title` or `复盘模板` |
| `subtitle` | no | Defaults to `meta.review_subtitle` or empty |
| `sections` | yes | Array of section objects |
| `sections[].title` | no | Section heading |
| `sections[].type` | no | `checkbox` (teal □), `fields` (gold •), or `arrows` (purple →); default `checkbox` |
| `sections[].items` | no | Array of prompt strings |
| `sections[].row_height` | no | Minimum row height in points; auto-height still applies when text is longer |

## Complete miniature example

```json
{
  "meta": {
    "title": "4 周 Python 数据分析入门",
    "start_date": "2027-01-04",
    "subtitle": "计划周期：{start} — {end}｜{weeks} 周，共 {tasks} 个任务，{hours} 小时",
    "info": [
      {"label": "计划对象", "value": "{learner} · 零基础"},
      {"label": "计划周期", "value": "{start} — {end}（{weeks} 周，共 {hours} 小时）"}
    ],
    "rhythm": [
      ["周一至周五", "1h/天", "读一节 + 写一个小例子", "可运行代码"],
      ["周六", "3h", "做一个小项目", "Git commit"]
    ],
    "rules": ["每天至少写 20 行代码", "每周日复盘"],
    "output_name": "python-4-week-plan.xlsx"
  },
  "weeks": [
    {
      "phase": "基础",
      "theme": "变量与列表",
      "learn": "变量、列表、循环",
      "res": "官方教程第 1–3 章",
      "lab": "用列表管理一小组数据并输出统计",
      "accept": "能不看参考写出列表遍历与统计",
      "job": "记录三个目标岗位的 JD 关键词",
      "days": [
        {"hours": 1, "kind": "读书+练习", "where": "教程第 1 章", "task": "变量与输入输出；写 3 个例子", "deliver": "3 个可运行示例"},
        {"hours": 1, "kind": "编程", "where": "教程第 2 章", "task": "列表与循环；实现成绩统计", "deliver": "成绩统计脚本 + 1 组边界测试"},
        {"hours": 1, "kind": "复盘", "where": "错题本", "task": "闭卷重写本周代码并口述思路", "deliver": "复盘记录"}
      ]
    }
  ],
  "resources": [
    {
      "module": "Python 基础",
      "name": "Python Tutorial",
      "language": "英文",
      "type": "官方教程",
      "url": "https://docs.python.org/3/tutorial/",
      "priority": "主线",
      "sections": "第 1–3 章：基础语法、流程控制、数据结构",
      "how": "边读边敲；每读一节写一个 20 行内的小例子"
    }
  ],
  "milestones": [
    {"time": "第 2 周末", "milestone": "能独立完成一个小脚本", "evidence": "Git 仓库 + 运行结果", "criteria": "覆盖正常、空输入和异常输入", "fallback": "删去进阶阅读，只保留每日编程 1 小时"}
  ],
  "review": {
    "title": "每周复盘",
    "subtitle": "用事实和下一步动作代替情绪总结。",
    "sections": [
      {"title": "本周完成", "type": "checkbox", "items": ["完成计划任务", "代码可复现", "记录一个真实 bug"]},
      {"type": "arrows", "title": "一次 bug 的因果链", "items": ["现象", "假设", "验证", "根因", "修复", "防复发"]}
    ]
  }
}
```

The miniature example is illustrative; it has not been built as a separate
sample. Copy the bundled embedded example for a complete working reference.

## Validation behavior

`--check` validates:

- `meta.title` and `meta.start_date` exist; `start_date` is an ISO date.
- `weeks` is a non-empty array; each week has `phase`, `theme`, `learn`, `res`,
  `lab`, `accept`, `job`, and non-empty `days` with at most 7 items.
- Each day has `hours`, `kind`, `where`, `task`, `deliver` (none empty/null),
  numeric `hours ≥ 0`, and a recognized `status` if supplied.
- `resources`, `milestones`, and `review.sections` exist with the required
  fields listed above.

`--check` is intentionally structural, not a spell/URL/grammar checker. Review
the output visually and verify external links yourself. Build errors can still
surface for malformed nested objects, for example a non-string where a string is
expected or an `info` item missing `label`/`value` during generation.

## Style and layout behavior

- Header and palette colors are defined at the top of the script; change them
  there if you need a different brand palette.
- `phase` values are assigned palette colors in order of first appearance and
  cycle after eight phases.
- Column widths and most header labels are overridable through `meta`; row
  heights are calculated with a display-width estimator so Chinese and English
  text both wrap reasonably.
- The workbook opens at 90% zoom, hides gridlines on every sheet, and is set to
  landscape, fit-to-one-page-wide, unlimited pages tall.
- The dashboard follows Daily Tasks column I. Weekly “已完成任务” counts also
  follow column I. Weekly “本周实际(h)” is intentionally manual.
- Weekly `作业验收` column G uses its own dropdown values:
  `未开始`, `进行中`, `已通过`, `需返工`.
- The top-level guide dashboard and every weekly row use formulas. If you
  inspect the file with `openpyxl(data_only=True)` before recalculation, formula
  cells will be empty; recalculate first.
