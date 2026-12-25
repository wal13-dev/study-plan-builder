#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build a formula-enabled, multi-sheet study plan workbook from a JSON spec.

The generator is data-driven: every title, task, resource, and review prompt
comes from the spec. The example in ../examples/embedded-software-16-week/
shows the full input format.

Requires: Python 3.10+ and openpyxl.
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import OrderedDict
from datetime import date, timedelta
from pathlib import Path
from typing import Any

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
    from openpyxl.utils import get_column_letter
except ImportError as exc:  # pragma: no cover - friendly CLI message
    raise SystemExit(
        "Missing dependency: openpyxl. Install it with: python -m pip install openpyxl"
    ) from exc


# ------------------------------------------------------------------ palette
NAVY = "1F3A5F"
TEAL = "0F766E"
PURPLE = "5B3F8C"
GOLD = "B45309"
TEXT = "1F2937"
MUTED = "64748B"
WHITE = "FFFFFF"
PAPER = "F7F9FC"
BORDER_C = "D9E2EC"
GREEN_FILL = "DCFCE7"
AMBER_FILL = "FEF3C7"
RED_FILL = "FEE2E2"
GRAY_FILL = "E5E7EB"
BLUE_FILL = "EAF1F8"
TEAL_FILL = "E6F4F1"
PURPLE_FILL = "F3EEF9"
GOLD_FILL = "FEF3E2"
ROSE_FILL = "FCE8EC"
CYAN_FILL = "E6F6FA"

WEEKDAYS = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
STATUSES = ("未开始", "进行中", "已完成", "跳过")
CHECKIN_STATUSES = ("未开始", "进行中", "已通过", "需返工")
FONT_NAME = "Microsoft YaHei"

DEFAULT_SHEETS = {
    "guide": "使用说明",
    "roadmap": "学习路线",
    "daily": "每日任务",
    "weekly": "每周打卡",
    "resources": "资源清单",
    "milestones": "里程碑",
    "review": "复盘模板",
}

# Phase badge colours, assigned in order of first appearance.
PHASE_PALETTE = [
    (BLUE_FILL, NAVY),
    (TEAL_FILL, TEAL),
    ("EAF4E4", "3F6212"),
    (AMBER_FILL, GOLD),
    (PURPLE_FILL, PURPLE),
    (GOLD_FILL, GOLD),
    (CYAN_FILL, "0E7490"),
    (ROSE_FILL, "9F1239"),
]

ROADMAP_HEADERS = [
    "周次", "起止日期", "阶段", "本周主题", "学什么（知识点）",
    "主资源（在哪学）", "实操作业（怎么学）", "验收标准", "求职/投递动作",
]
ROADMAP_WIDTHS = [7, 23, 16, 27, 45, 40, 47, 43, 28]
DAILY_HEADERS = [
    "周次", "日期", "星期", "建议时长(h)", "类型", "在哪学（资源+分P/章节）",
    "具体任务（学什么/做什么）", "产出/验收（当天结束前）", "状态",
    "实际时长(h)", "困难/备注",
]
DAILY_WIDTHS = [6, 12, 7, 10, 10, 36, 48, 30, 10, 10, 26]
WEEKLY_HEADERS = [
    "周次", "起止", "本周主题", "计划(h)", "已完成任务", "完成率",
    "作业验收", "本周实际(h)", "三个能脱稿回答的问题", "一个真实 bug/失败",
    "下周要删的一件事", "备注",
]
WEEKLY_WIDTHS = [6, 22, 27, 9, 10, 10, 12, 11, 36, 36, 28, 22]
RESOURCE_HEADERS = [
    "模块", "资源名称", "语言", "类型", "链接", "优先级", "具体看哪几节",
    "新手怎么用 / 产出",
]
RESOURCE_WIDTHS = [11, 32, 11, 16, 50, 9, 42, 45]
MILESTONE_HEADERS = ["时间", "里程碑", "必须拿出的证据", "验收标准", "没通过怎么办"]
MILESTONE_WIDTHS = [22, 20, 48, 48, 47]


# ------------------------------------------------------------------ styling helpers
def fill(c: str) -> PatternFill:
    return PatternFill("solid", fgColor=c)


def fnt(size: float = 10, bold: bool = False, color: str = TEXT, name: str = FONT_NAME) -> Font:
    return Font(name=name, size=size, bold=bold, color=color)


THIN = Side(style="thin", color=BORDER_C)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style(cell, size=10, bold=False, color=TEXT, bg=None, align="left", valign="center", wrap=True):
    cell.font = fnt(size, bold, color)
    cell.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    if bg:
        cell.fill = fill(bg)
    cell.border = BORDER


def title(ws, text, ncols, subtitle=None):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, text)
    c.font = Font(name=FONT_NAME, size=22, bold=True, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 42
    if subtitle:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
        c = ws.cell(2, 1, subtitle)
        c.font = fnt(9.5, False, MUTED)
        c.fill = fill(PAPER)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
        ws.row_dimensions[2].height = 28


def header(ws, row, values, widths, bg=NAVY):
    for j, (v, w) in enumerate(zip(values, widths), 1):
        ws.column_dimensions[get_column_letter(j)].width = w
        c = ws.cell(row, j, v)
        c.font = fnt(10, True, WHITE)
        c.fill = fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = 32


def section(ws, row, text, ncols, color=TEAL, bg=TEAL_FILL):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = fnt(12, True, color)
    c.fill = fill(bg)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for j in range(1, ncols + 1):
        ws.cell(row, j).border = BORDER
    ws.row_dimensions[row].height = 26


def note(ws, row, text, ncols, bg=AMBER_FILL, color=GOLD, size=9.5):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = fnt(size, False, color)
    c.fill = fill(bg)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    for j in range(1, ncols + 1):
        ws.cell(row, j).border = BORDER


# ------------------------------------------------------------------ text & validation helpers
def display_units(text: Any) -> int:
    return sum(2 if ord(ch) > 127 else 1 for ch in str(text or ""))


def est_lines(text: Any, width: float) -> int:
    width = max(1, int(width))
    return max(1, (display_units(text) + width - 1) // width)


def auto_height(values, widths, min_h=40, line_h=15, pad=10, max_lines=None):
    lines = max(est_lines(v, w) for v, w in zip(values, widths))
    if max_lines is not None:
        lines = min(lines, max_lines)
    return max(min_h, line_h * lines + pad)


class _KeepMissing(dict):
    def __missing__(self, key):
        return "{" + key + "}"


def render_copy(value, ctx):
    """Fill optional {placeholders} in spec copy; leave unknown braces intact."""
    if not isinstance(value, str):
        return value
    try:
        return value.format_map(_KeepMissing(ctx))
    except (ValueError, KeyError):
        return value


def safe_sheet_ref(name: str) -> str:
    return "'" + name.replace("'", "''") + "'!"


def days_in_week(week: dict) -> list[dict]:
    return week.get("days", [])


def validate_spec(spec: dict) -> tuple[list[str], dict]:
    errors: list[str] = []
    if not isinstance(spec, dict):
        return ["Spec root must be a JSON object."], {}
    meta = spec.get("meta")
    if not isinstance(meta, dict):
        errors.append("meta must be an object.")
        meta = {}
    for key in ("title", "start_date"):
        if not meta.get(key):
            errors.append(f"meta.{key} is required.")
    start = None
    try:
        start = date.fromisoformat(str(meta.get("start_date", "")))
    except ValueError:
        errors.append("meta.start_date must be an ISO date (YYYY-MM-DD).")
    weeks = spec.get("weeks")
    if not isinstance(weeks, list) or not weeks:
        errors.append("weeks must be a non-empty array.")
        weeks = []
    total_tasks = 0
    total_hours = 0.0
    last_end = None
    for wi, week in enumerate(weeks, 1):
        prefix = f"weeks[{wi - 1}]"
        if not isinstance(week, dict):
            errors.append(f"{prefix} must be an object.")
            continue
        for key in ("phase", "theme", "learn", "res", "lab", "accept", "job", "days"):
            if key not in week:
                errors.append(f"{prefix}.{key} is required.")
        days = week.get("days")
        if not isinstance(days, list) or not days:
            errors.append(f"{prefix}.days must be a non-empty array.")
            continue
        if len(days) > 7:
            errors.append(f"{prefix}.days has {len(days)} items; a week can have at most 7.")
        for di, day in enumerate(days, 1):
            dp = f"{prefix}.days[{di - 1}]"
            if not isinstance(day, dict):
                errors.append(f"{dp} must be an object.")
                continue
            for key in ("hours", "kind", "where", "task", "deliver"):
                if key not in day or day[key] in (None, ""):
                    errors.append(f"{dp}.{key} is required and cannot be empty.")
            hours = day.get("hours")
            if not isinstance(hours, (int, float)) or hours < 0:
                errors.append(f"{dp}.hours must be a non-negative number.")
            else:
                total_hours += float(hours)
            if day.get("status", "未开始") not in STATUSES:
                errors.append(f"{dp}.status must be one of {STATUSES}.")
            total_tasks += 1
        if start is not None:
            ws_date = week.get("start_date")
            try:
                week_start = date.fromisoformat(ws_date) if ws_date else start + timedelta(days=7 * (wi - 1))
                last_end = week_start + timedelta(days=6)
            except (TypeError, ValueError):
                errors.append(f"{prefix}.start_date must be an ISO date when provided.")
    for key in ("resources", "milestones"):
        if not isinstance(spec.get(key), list):
            errors.append(f"{key} must be an array.")
    review = spec.get("review")
    if not isinstance(review, dict) or not isinstance(review.get("sections"), list):
        errors.append("review.sections must be an array.")
    resources = spec.get("resources") if isinstance(spec.get("resources"), list) else []
    for ri, resource in enumerate(resources, 1):
        if not isinstance(resource, dict):
            errors.append(f"resources[{ri - 1}] must be an object.")
            continue
        for key in ("module", "name", "language", "type", "priority", "sections", "how"):
            if key not in resource:
                errors.append(f"resources[{ri - 1}].{key} is required.")
    for mi, milestone in enumerate(spec.get("milestones") or [], 1):
        if not isinstance(milestone, dict):
            errors.append(f"milestones[{mi - 1}] must be an object.")
            continue
        for key in ("time", "milestone", "evidence", "criteria", "fallback"):
            if key not in milestone:
                errors.append(f"milestones[{mi - 1}].{key} is required.")
    stats = {
        "weeks": len(weeks),
        "tasks": total_tasks,
        "hours": total_hours,
        "resources": len(resources),
        "milestones": len(spec.get("milestones") or []),
        "last_end": last_end.isoformat() if last_end else "",
    }
    return errors, stats


# ------------------------------------------------------------------ workbook builder
def build(spec: dict, out_path: Path) -> dict:
    meta = spec["meta"]
    weeks = spec["weeks"]
    resources = spec.get("resources", [])
    milestones = spec.get("milestones", [])
    review = spec.get("review", {})
    sn = dict(DEFAULT_SHEETS)
    sn.update(meta.get("sheet_names", {}))
    total_tasks = sum(len(days_in_week(w)) for w in weeks)
    total_hours = sum(float(d["hours"]) for w in weeks for d in days_in_week(w))
    start = date.fromisoformat(meta["start_date"])
    last_daily = 3 + total_tasks
    last_week = 3 + len(weeks)
    q_daily = safe_sheet_ref(sn["daily"])
    ctx = _KeepMissing(
        weeks=len(weeks),
        tasks=total_tasks,
        hours=(int(total_hours) if float(total_hours).is_integer() else total_hours),
        start=start.isoformat(),
        end=(start + timedelta(days=7 * len(weeks) - 1)).isoformat(),
        title=meta.get("title", ""),
        learner=meta.get("learner", ""),
    )

    def rt(value):
        return render_copy(value, ctx)

    wb = Workbook()
    ws0 = wb.active
    ws0.title = sn["guide"]
    ws0.sheet_properties.tabColor = NAVY
    tab_colors = {
        "roadmap": TEAL, "daily": PURPLE, "weekly": GOLD,
        "resources": "2563EB", "milestones": "BE123C", "review": "475569",
    }
    for key in ("roadmap", "daily", "weekly", "resources", "milestones", "review"):
        ws = wb.create_sheet(sn[key])
        ws.sheet_properties.tabColor = tab_colors[key]
        ws.sheet_view.showGridLines = False

    # Unique phases in first-appearance order.
    phases = list(OrderedDict.fromkeys(w["phase"] for w in weeks))
    phase_style = {}
    for pi, phase in enumerate(phases):
        phase_style[phase] = PHASE_PALETTE[pi % len(PHASE_PALETTE)]

    # ---------- Guide
    ws = ws0
    ws.sheet_view.showGridLines = False
    for j, w in enumerate([18, 24, 58, 38], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    title(ws, rt(meta["title"]), 4, rt(meta.get("subtitle", "")))
    ws["A2"].fill = fill(TEAL_FILL)
    ws["A2"].font = fnt(11, True, TEAL)
    info = meta.get("info", [])
    r = 4
    for item in info:
        label, value = rt(item.get("label", "")), rt(item.get("value", ""))
        ws.cell(r, 1, label).font = fnt(10, True, NAVY)
        ws.cell(r, 1).fill = fill(BLUE_FILL)
        ws.cell(r, 1).border = BORDER
        ws.cell(r, 1).alignment = Alignment(vertical="center", indent=1)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c = ws.cell(r, 2, value)
        c.font = fnt(10, False, TEXT)
        c.fill = fill(WHITE)
        c.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        for j in range(1, 5):
            ws.cell(r, j).border = BORDER
        ws.row_dimensions[r].height = auto_height([value], [24 + 58 + 38 - 6], min_h=24, max_lines=3)
        r += 1
    r += 1
    section(ws, r, rt(meta.get("rhythm_title", "每周节奏（建议）")), 4)
    r += 1
    rhythm_headers = meta.get("rhythm_headers", ["时间块", "建议时长", "任务", "产出"])
    for j, v in enumerate(rhythm_headers, 1):
        c = ws.cell(r, j, rt(v))
        c.font = fnt(10, True, WHITE)
        c.fill = fill(NAVY)
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    r += 1
    rhythm = meta.get("rhythm", [])
    for row in rhythm:
        vals = [rt(v) for v in row]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = BORDER
            c.font = fnt(9.5, j == 1, TEXT if j != 1 else TEAL)
            c.fill = fill(WHITE if r % 2 == 0 else PAPER)
            c.alignment = Alignment(vertical="center", wrap_text=True, indent=1 if j != 2 else 0)
        ws.row_dimensions[r].height = auto_height(vals, [18, 24, 58, 38], min_h=36)
        r += 1
    if meta.get("rhythm_note"):
        note(ws, r, rt(meta["rhythm_note"]), 4)
        ws.row_dimensions[r].height = auto_height([rt(meta["rhythm_note"])], [130], min_h=32)
    r += 2
    section(ws, r, rt(meta.get("rules_title", "执行规则（必须遵守）")), 4)
    r += 1
    for i, rule in enumerate(meta.get("rules", []), 1):
        ws.cell(r, 1, f"{i:02d}").font = fnt(10, True, TEAL)
        ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        text = rt(rule)
        c = ws.cell(r, 2, text)
        c.font = fnt(10, False, TEXT)
        c.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        for j in range(1, 5):
            ws.cell(r, j).border = BORDER
        ws.row_dimensions[r].height = auto_height([text], [24 + 58 + 38 - 6], min_h=25)
        r += 1
    r += 1
    section(ws, r, rt(meta.get("dashboard_title", "进度看板（自动统计《每日任务》状态）")), 4)
    r += 1
    dash_start = r
    dash = [
        ("总任务数", f"=COUNTA({q_daily}$B$4:$B${last_daily})", None),
        ("已完成任务", f'=COUNTIF({q_daily}$I$4:$I${last_daily},"已完成")', GREEN_FILL),
        ("进行中任务", f'=COUNTIF({q_daily}$I$4:$I${last_daily},"进行中")', AMBER_FILL),
        ("未开始任务", f'=COUNTIF({q_daily}$I$4:$I${last_daily},"未开始")', GRAY_FILL),
        ("计划总时长（h）", f"=SUM({q_daily}$D$4:$D${last_daily})", BLUE_FILL),
        ("已完成时长（h）", f'=SUMIF({q_daily}$I$4:$I${last_daily},"已完成",{q_daily}$D$4:$D${last_daily})', GREEN_FILL),
        ("任务完成率", f"=IF(B{dash_start}=0,0,B{dash_start + 5}/B{dash_start})", TEAL_FILL),
    ]
    for i, (label, formula, bg) in enumerate(dash):
        ws.cell(r, 1, label).font = fnt(10, True, NAVY)
        ws.cell(r, 1).fill = fill(PAPER)
        ws.cell(r, 1).border = BORDER
        ws.cell(r, 1).alignment = Alignment(vertical="center", indent=1)
        c = ws.cell(r, 2, formula)
        c.font = fnt(11, True, TEAL)
        c.fill = fill(bg or WHITE)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c.border = BORDER
        if label == "任务完成率":
            c.number_format = "0.0%"
        ws.row_dimensions[r].height = 23
        r += 1
    note(ws, r, rt(meta.get("dashboard_note", "表中的数字是公式，不需要手工改；只需更新《每日任务》的“状态”和“实际时长”。")), 4, bg=BLUE_FILL, color=NAVY)
    ws.row_dimensions[r].height = 24
    r += 2
    section(ws, r, rt(meta.get("long_path_title", "长期路线：本阶段在整条路径中的位置")), 4)
    r += 1
    long_headers = meta.get("long_path_headers", ["时间", "阶段", "重点", "要拿出的证据"])
    for j, (v, w) in enumerate(zip(long_headers, [18, 24, 62, 38]), 1):
        ws.column_dimensions[get_column_letter(j)].width = w
        c = ws.cell(r, j, v)
        c.font = fnt(10, True, WHITE)
        c.fill = fill(NAVY)
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    r += 1
    for k, stage in enumerate(meta.get("long_path", [])):
        vals = [rt(stage.get(x, "")) for x in ("when", "stage", "focus", "proof")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = BORDER
            c.font = fnt(9.2, j in (1, 2), TEXT if j not in (1, 2) else NAVY)
            c.fill = fill(WHITE if k % 2 == 0 else PAPER)
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[r].height = auto_height(vals, [18, 24, 62, 38], min_h=42)
        r += 1
    if meta.get("long_path_note"):
        note(ws, r, rt(meta["long_path_note"]), 4, bg=BLUE_FILL, color=NAVY)
        ws.row_dimensions[r].height = auto_height([rt(meta["long_path_note"])], [130], min_h=30)

    # ---------- Roadmap
    ws = wb[sn["roadmap"]]
    headers = meta.get("roadmap_headers", ROADMAP_HEADERS)
    widths = meta.get("roadmap_widths", ROADMAP_WIDTHS)
    title(ws, rt(meta.get("roadmap_title", "学习路线总览")), len(headers), rt(meta.get("roadmap_subtitle", "")))
    header(ws, 3, headers, widths)
    for i, w in enumerate(weeks, 1):
        row = 3 + i
        start_w = date.fromisoformat(w["start_date"]) if w.get("start_date") else start + timedelta(days=7 * (i - 1))
        end_w = start_w + timedelta(days=6)
        vals = [
            w.get("code", f"W{i}"), f"{start_w:%Y-%m-%d} ~ {end_w:%Y-%m-%d}", rt(w["phase"]),
            rt(w["theme"]), rt(w["learn"]), rt(w["res"]), rt(w["lab"]), rt(w["accept"]), rt(w["job"]),
        ]
        bg, fg = phase_style[w["phase"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = BORDER
            c.font = fnt(9.3, j in (1, 3), TEXT if j not in (1, 3) else fg)
            c.fill = fill(bg if j == 3 else (WHITE if i % 2 else PAPER))
            c.alignment = Alignment(horizontal="center" if j in (1, 2, 3) else "left", vertical="center", wrap_text=True,
                                    indent=0 if j in (1, 2, 3) else 1)
        ws.row_dimensions[row].height = auto_height(vals, widths, min_h=70)
        ws.cell(row, 1).font = fnt(11, True, fg)
    ws.freeze_panes = "E4"
    ws.auto_filter.ref = f"A3:I{last_week}"
    if meta.get("roadmap_note"):
        nr = last_week + 1
        note(ws, nr, rt(meta["roadmap_note"]), len(headers), bg=AMBER_FILL, color=GOLD)
        ws.row_dimensions[nr].height = 26

    # ---------- Daily tasks
    ws = wb[sn["daily"]]
    title(ws, rt(meta.get("daily_title", f"每日任务（{len(weeks)} 周，共 {total_tasks} 条）")), len(DAILY_HEADERS), rt(meta.get("daily_subtitle", "")))
    header(ws, 3, meta.get("daily_headers", DAILY_HEADERS), DAILY_WIDTHS)
    row = 4
    for wi, w in enumerate(weeks, 1):
        bg, fg = phase_style[w["phase"]]
        start_w = date.fromisoformat(w["start_date"]) if w.get("start_date") else start + timedelta(days=7 * (wi - 1))
        for di, day in enumerate(w["days"]):
            d = start_w + timedelta(days=di)
            actual = day.get("actual_hours")
            vals = [
                w.get("code", f"W{wi}"), d, WEEKDAYS[di], float(day["hours"]), rt(day["kind"]),
                rt(day["where"]), rt(day["task"]), rt(day["deliver"]), day.get("status", "未开始"),
                actual if actual is not None else None, day.get("note", ""),
            ]
            for j, v in enumerate(vals, 1):
                c = ws.cell(row, j, v)
                c.border = BORDER
                c.font = fnt(9.2, j in (1, 9), TEXT if j not in (1, 9) else (fg if j == 1 else TEXT))
                c.fill = fill(WHITE if (wi + di) % 2 == 0 else PAPER)
                c.alignment = Alignment(horizontal="center" if j in (1, 2, 3, 4, 5, 9, 10) else "left",
                                        vertical="center", wrap_text=True, indent=0 if j in (1, 2, 3, 4, 5, 9, 10) else 1)
            ws.cell(row, 2).number_format = "yyyy-mm-dd"
            ws.cell(row, 4).number_format = "0.0"
            ws.cell(row, 10).number_format = "0.0"
            lines = max(est_lines(vals[5], 34), est_lines(vals[6], 46), est_lines(vals[7], 28))
            ws.row_dimensions[row].height = max(46, 15 * lines + 8)
            row += 1
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = f"A3:K{last_daily}"
    dv = DataValidation(type="list", formula1='"未开始,进行中,已完成,跳过"', allow_blank=False,
                        showDropDown=False, errorTitle="选择状态", error="请从下拉列表选择：未开始/进行中/已完成/跳过")
    ws.add_data_validation(dv)
    dv.add(f"I4:I{last_daily}")
    for val, bg, fg in [("已完成", GREEN_FILL, "166534"), ("进行中", AMBER_FILL, "92400E"),
                        ("跳过", GRAY_FILL, MUTED), ("未开始", WHITE, MUTED)]:
        ws.conditional_formatting.add(f"I4:I{last_daily}",
                                      CellIsRule(operator="equal", formula=[f'"{val}"'], fill=fill(bg), font=fnt(9.2, True, fg)))
    if meta.get("daily_note"):
        nr = last_daily + 2
        note(ws, nr, rt(meta["daily_note"]), len(DAILY_HEADERS), bg=BLUE_FILL, color=NAVY)
        ws.row_dimensions[nr].height = auto_height([rt(meta["daily_note"])], [sum(DAILY_WIDTHS) - 8], min_h=34)

    # ---------- Weekly check-in
    ws = wb[sn["weekly"]]
    title(ws, rt(meta.get("weekly_title", "每周打卡与复盘")), len(WEEKLY_HEADERS), rt(meta.get("weekly_subtitle", "")))
    header(ws, 3, meta.get("weekly_headers", WEEKLY_HEADERS), WEEKLY_WIDTHS)
    for i, w in enumerate(weeks, 1):
        row = 3 + i
        start_w = date.fromisoformat(w["start_date"]) if w.get("start_date") else start + timedelta(days=7 * (i - 1))
        end_w = start_w + timedelta(days=6)
        vals = [
            w.get("code", f"W{i}"), f"{start_w:%m.%d}—{end_w:%m.%d}", rt(w.get("weekly_theme", w["theme"])),
            f"=SUMIF({q_daily}$A$4:$A${last_daily},$A{row},{q_daily}$D$4:$D${last_daily})",
            f'=COUNTIFS({q_daily}$A$4:$A${last_daily},$A{row},{q_daily}$I$4:$I${last_daily},"已完成")',
            f"=IF(COUNTIF({q_daily}$A$4:$A${last_daily},$A{row})=0,0,E{row}/COUNTIF({q_daily}$A$4:$A${last_daily},$A{row}))",
            "未开始", None, "", "", "", "",
        ]
        bg, fg = phase_style[w["phase"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = BORDER
            c.font = fnt(9.2, j in (1, 6), TEXT if j not in (1, 6) else fg)
            c.fill = fill(WHITE if i % 2 else PAPER)
            c.alignment = Alignment(horizontal="center" if j in (1, 2, 4, 5, 6, 7, 8) else "left",
                                    vertical="center", wrap_text=True, indent=0 if j in (1, 2, 4, 5, 6, 7, 8) else 1)
        ws.cell(row, 4).number_format = "0.0"
        ws.cell(row, 6).number_format = "0.0%"
        ws.cell(row, 8).number_format = "0.0"
        ws.row_dimensions[row].height = 50
    ws.freeze_panes = "C4"
    ws.auto_filter.ref = f"A3:L{last_week}"
    dv2 = DataValidation(type="list", formula1='"未开始,进行中,已通过,需返工"', allow_blank=False,
                         showDropDown=False, errorTitle="选择验收状态", error="请选择：未开始/进行中/已通过/需返工")
    ws.add_data_validation(dv2)
    dv2.add(f"G4:G{last_week}")
    for val, bg in [("已通过", GREEN_FILL), ("需返工", RED_FILL), ("进行中", AMBER_FILL), ("未开始", GRAY_FILL)]:
        ws.conditional_formatting.add(f"G4:G{last_week}", CellIsRule(operator="equal", formula=[f'"{val}"'], fill=fill(bg)))
    ws.conditional_formatting.add(f"F4:F{last_week}", ColorScaleRule(start_type="num", start_value=0, start_color="FEE2E2",
                                                                     mid_type="num", mid_value=0.5, mid_color="FEF3C7",
                                                                     end_type="num", end_value=1, end_color="DCFCE7"))

    # ---------- Resources
    ws = wb[sn["resources"]]
    title(ws, rt(meta.get("resources_title", "学习资源清单")), len(RESOURCE_HEADERS), rt(meta.get("resources_subtitle", "")))
    header(ws, 3, meta.get("resource_headers", RESOURCE_HEADERS), RESOURCE_WIDTHS)
    for i, resource in enumerate(resources, 1):
        row = 3 + i
        url = resource.get("url") or ""
        vals = [
            rt(resource["module"]), rt(resource["name"]), rt(resource["language"]), rt(resource["type"]),
            url if url else "—", resource["priority"], rt(resource["sections"]), rt(resource["how"]),
        ]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = BORDER
            c.font = fnt(9.2, j in (1, 2, 6), TEXT)
            c.fill = fill(WHITE if i % 2 else PAPER)
            c.alignment = Alignment(horizontal="center" if j in (3, 4, 6) else "left",
                                    vertical="center", wrap_text=True, indent=0 if j in (3, 4, 6) else 1)
        lang = resource["language"]
        lc = ws.cell(row, 3)
        if "英文" in lang:
            lc.fill = fill(GOLD_FILL)
            lc.font = fnt(9.2, True, GOLD)
        else:
            lc.fill = fill(TEAL_FILL)
            lc.font = fnt(9.2, True, TEAL)
        if url and url != "—":
            c = ws.cell(row, 5)
            c.hyperlink = url
            c.font = Font(name=FONT_NAME, size=9.0, color="1D4ED8", underline="single")
        pc = ws.cell(row, 6)
        if resource["priority"] == "主线":
            pc.fill = fill(TEAL_FILL)
            pc.font = fnt(9.2, True, TEAL)
        elif resource["priority"] == "选读":
            pc.fill = fill(AMBER_FILL)
            pc.font = fnt(9.2, True, GOLD)
        else:
            pc.fill = fill(PURPLE_FILL)
            pc.font = fnt(9.2, True, PURPLE)
        ws.row_dimensions[row].height = auto_height(vals, RESOURCE_WIDTHS, min_h=58)
    ws.freeze_panes = "C4"
    if resources:
        ws.auto_filter.ref = f"A3:H{3 + len(resources)}"
    r = 3 + len(resources) + 2
    if meta.get("resource_notes_title"):
        section(ws, r, rt(meta["resource_notes_title"]), len(RESOURCE_HEADERS))
        tones = {"teal": (TEAL_FILL, TEAL), "blue": (BLUE_FILL, NAVY), "amber": (AMBER_FILL, GOLD),
                 "green": (GREEN_FILL, "166534"), "purple": (PURPLE_FILL, PURPLE)}
        for k, entry in enumerate(meta.get("resource_notes", []), 1):
            bg, color = tones.get(entry.get("tone", "blue"), (BLUE_FILL, NAVY))
            text = rt(entry.get("text", ""))
            note(ws, r + k, text, len(RESOURCE_HEADERS), bg=bg, color=color, size=9.5)
            ws.row_dimensions[r + k].height = max(34, auto_height([text], [sum(RESOURCE_WIDTHS) - 8], min_h=34))

    # ---------- Milestones
    ws = wb[sn["milestones"]]
    title(ws, rt(meta.get("milestones_title", "里程碑：什么时候算“这一阶段过关”")), len(MILESTONE_HEADERS), rt(meta.get("milestones_subtitle", "")))
    header(ws, 3, meta.get("milestone_headers", MILESTONE_HEADERS), MILESTONE_WIDTHS)
    for i, m in enumerate(milestones, 1):
        row = 3 + i
        vals = [rt(m.get(x, "")) for x in ("time", "milestone", "evidence", "criteria", "fallback")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = BORDER
            c.font = fnt(9.4, j in (1, 2), TEXT if j not in (1, 2) else NAVY)
            c.fill = fill(WHITE if i % 2 else PAPER)
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[row].height = auto_height(vals, MILESTONE_WIDTHS, min_h=54)
    ws.freeze_panes = "C4"
    if milestones:
        ws.auto_filter.ref = f"A3:E{3 + len(milestones)}"

    # ---------- Review template
    ws = wb[sn["review"]]
    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 104
    title(ws, rt(review.get("title", meta.get("review_title", "复盘模板"))), 2, rt(review.get("subtitle", meta.get("review_subtitle", ""))))
    r = 4
    for sec in review.get("sections", []):
        section(ws, r, rt(sec.get("title", "")), 2)
        r += 1
        kind = sec.get("type", "checkbox")
        glyph = {"checkbox": "□", "fields": "•", "arrows": "→"}.get(kind, "□")
        color = {"checkbox": TEAL, "fields": GOLD, "arrows": PURPLE}.get(kind, TEAL)
        default_h = {"checkbox": 30, "fields": 28, "arrows": 34}.get(kind, 30)
        for item in sec.get("items", []):
            text = rt(item)
            ws.cell(r, 1, glyph).font = fnt(11 if kind == "checkbox" else 10, True, color)
            ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
            c = ws.cell(r, 2, text if kind != "fields" else text)
            c.font = fnt(9.8, kind == "fields", TEXT)
            c.alignment = Alignment(vertical="center" if kind != "fields" else "top", wrap_text=True, indent=1)
            for j in (1, 2):
                ws.cell(r, j).border = BORDER
            ws.row_dimensions[r].height = max(sec.get("row_height", default_h), auto_height([text], [104], min_h=default_h))
            r += 1
        r += 1

    # workbook properties and page setup
    wb.properties.title = meta.get("property_title", rt(meta["title"]))
    wb.properties.creator = meta.get("creator", "study-plan-builder")
    wb.properties.subject = meta.get("subject", rt(meta.get("roadmap_title", meta["title"])))
    for s in wb.worksheets:
        s.sheet_view.zoomScale = 90
        s.page_setup.orientation = "landscape"
        s.page_setup.fitToWidth = 1
        s.page_setup.fitToHeight = 0
        s.sheet_properties.pageSetUpPr.fitToPage = True
    wb.calculation.fullCalcOnLoad = True
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {"out": str(out_path), "weeks": len(weeks), "daily_tasks": total_tasks, "planned_hours": total_hours}


# ------------------------------------------------------------------ CLI
def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build a formula-enabled study plan workbook from a JSON spec.")
    parser.add_argument("--spec", required=True, help="Path to study-plan JSON spec.")
    parser.add_argument("--out", help="Output .xlsx path. Defaults to <spec folder>/<meta.output_name>.")
    parser.add_argument("--check", action="store_true", help="Validate the spec and print stats without building.")
    args = parser.parse_args(argv)
    spec_path = Path(args.spec).expanduser().resolve()
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except OSError as exc:
        print(f"error: cannot read {spec_path}: {exc}", file=sys.stderr)
        return 2
    except json.JSONDecodeError as exc:
        print(f"error: invalid JSON at {spec_path}:{exc.lineno}:{exc.colno}: {exc.msg}", file=sys.stderr)
        return 2
    errors, stats = validate_spec(spec)
    if errors:
        print("Spec validation failed:", file=sys.stderr)
        for err in errors:
            print(f"  - {err}", file=sys.stderr)
        return 1
    if args.check:
        print(json.dumps({"ok": True, **stats}, ensure_ascii=False, indent=2))
        return 0
    meta = spec["meta"]
    if args.out:
        out_path = Path(args.out).expanduser().resolve()
    else:
        out_path = (spec_path.parent / meta.get("output_name", "study-plan.xlsx")).resolve()
    try:
        result = build(spec, out_path)
    except PermissionError:
        print(f"error: cannot write {out_path}. Close the workbook in Excel/WPS and retry.", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"error: build failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    print(f"saved: {result['out']}")
    print(f"weeks: {result['weeks']} | daily tasks: {result['daily_tasks']} | planned hours: {result['planned_hours']:g}")
    print("Next: open in Excel/WPS to calculate formulas, or recalc with your spreadsheet tool before sharing a PDF.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
