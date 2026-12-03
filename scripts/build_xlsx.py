"""从 scripts/checklist_items.py 生成两个交付物：

    checklist.xlsx  可勾选的 Excel（勾选列 + 结论下拉 + 统计页）
    checklist.md    Markdown 版，便于评审在网页上直接读

用法（在仓库根目录）：
    python scripts/build_xlsx.py                # 生成到仓库根目录
    python scripts/build_xlsx.py --out-dir out  # 生成到指定目录
    python scripts/build_xlsx.py --check        # 只校验现有产物是否与数据源一致

设计要点：
  * 唯一数据源是 checklist_items.ITEMS，本脚本只做渲染，不写业务判断；
  * 单元格写入固定值（不写公式到明细页），统计页才用 COUNTIF 公式，便于人工改结论后自动刷新；
  * 属性里的创建/修改时间写死，重复生成的内容完全一致（测试会比对）。
"""

from __future__ import annotations

import argparse
import datetime as dt
import math
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checklist_items as data  # noqa: E402

FIXED_TIME = dt.datetime(2026, 12, 1, 9, 0, 0)

COLUMNS = [
    ("序号", 6),
    ("检查方面", 11),
    ("检查项", 30),
    ("检查方法", 56),
    ("通过标准", 52),
    ("不通过时的处理", 40),
    ("依据", 26),
    ("级别", 8),
    ("勾选", 7),
    ("结论", 10),
    ("检查人", 10),
    ("检查日期", 12),
    ("备注", 20),
]
COL_INDEX = {name: i + 1 for i, (name, _) in enumerate(COLUMNS)}
CHECK_COL = get_column_letter(COL_INDEX["勾选"])
RESULT_COL = get_column_letter(COL_INDEX["结论"])
LEVEL_COL = get_column_letter(COL_INDEX["级别"])
DATE_COL = get_column_letter(COL_INDEX["检查日期"])

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="微软雅黑", size=15, bold=True, color="1F4E79")
BODY_FONT = Font(name="微软雅黑", size=9)
BOLD_FONT = Font(name="微软雅黑", size=9, bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
BAND_FILL = PatternFill("solid", fgColor="F2F7FB")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
GRAY_FILL = PatternFill("solid", fgColor="E7E6E6")

USAGE_STEPS = [
    "1. 每次提审前，复制一份 checklist.xlsx，文件名加日期（如 checklist-20261201.xlsx），不要直接改原文件。",
    "2. 按「检查方面」顺序逐项执行「检查方法」，全程只用虚构测试数据与测试账号。",
    "3. 每项检查完，在「勾选」列选 ☑，在「结论」列选 通过 / 不通过 / 不适用，填写检查人与日期。",
    "4. 级别为「阻断」的项只要有一项不通过，本次提审即挂起，按「不通过时的处理」整改后复测。",
    "5. 全部通过后，把「统计」页截图连同本文件一起附到提审工单，作为自查证据。",
]

RESULT_RULE = "结论取值：通过 / 不通过 / 不适用；不适用的必须在「备注」写明理由。"


def _fill_font(ws, cell, value, font=BODY_FONT, fill=None, align=WRAP_TOP):
    cell.value = value
    cell.font = font
    cell.alignment = align
    cell.border = BORDER
    if fill is not None:
        cell.fill = fill


def build_usage_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet("使用说明")
    ws.sheet_view.showGridLines = False
    widths = [4, 22, 26, 26, 26, 26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.merge_cells("A1:F1")
    _fill_font(ws, ws["A1"], data.TITLE, font=TITLE_FONT, align=Alignment(vertical="center"))
    ws.row_dimensions[1].height = 34

    ws.merge_cells("A2:F2")
    _fill_font(ws, ws["A2"], data.SUBTITLE + "　｜　版本 v" + data.VERSION,
               font=Font(name="微软雅黑", size=10, color="595959"))
    ws.row_dimensions[2].height = 22

    rows = [
        ("清单总数", str(len(data.ITEMS)) + " 项（要求不少于 20 项）"),
        ("覆盖方面", "5 个：" + " / ".join(a["name"] for a in data.ASPECTS)),
        ("方面分布", " / ".join(a["name"] + " " + str(data.counts_by_aspect()[a["name"]])
                             for a in data.ASPECTS)),
        ("级别说明", "阻断：不通过即不得提审；重要：当版必须整改；一般：可排入下一版"),
        ("结论口径", RESULT_RULE),
    ]
    r = 4
    for label, value in rows:
        _fill_font(ws, ws.cell(row=r, column=2), label, font=BOLD_FONT,
                   align=Alignment(vertical="center"))
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        _fill_font(ws, ws.cell(row=r, column=3), value)
        ws.row_dimensions[r].height = 26
        r += 1

    r += 1
    _fill_font(ws, ws.cell(row=r, column=2), "使用步骤", font=Font(name="微软雅黑", size=11, bold=True,
                                                                color="1F4E79"))
    r += 1
    for step in USAGE_STEPS:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        _fill_font(ws, ws.cell(row=r, column=2), step)
        ws.row_dimensions[r].height = 32
        r += 1

    r += 1
    _fill_font(ws, ws.cell(row=r, column=2), "维护说明", font=Font(name="微软雅黑", size=11, bold=True,
                                                                color="1F4E79"))
    r += 1
    notes = [
        "本文件由 scripts/build_xlsx.py 生成，内容唯一来源是 scripts/checklist_items.py，"
        "不要在 Excel 里直接加删检查项，改数据源后重新生成。",
        "重新生成命令：python scripts/build_xlsx.py",
        "校验命令：python scripts/verify_delivery.py（打印各项实测值）与 pytest -q（跑全部断言）。",
        "本清单只使用虚构测试数据（示例会所、示例企业、掩码手机号），不含任何真实个人信息或企业信息。",
    ]
    for note in notes:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        _fill_font(ws, ws.cell(row=r, column=2), note)
        ws.row_dimensions[r].height = 30
        r += 1


def build_checklist_sheet(wb: Workbook) -> int:
    ws = wb.create_sheet("自查清单")
    n = len(data.ITEMS)

    for i, (name, width) in enumerate(COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = width

    last_col = get_column_letter(len(COLUMNS))
    ws.merge_cells("A1:" + last_col + "1")
    _fill_font(ws, ws["A1"], data.TITLE + "（v" + data.VERSION + "）", font=TITLE_FONT,
               align=Alignment(horizontal="left", vertical="center"))
    ws.row_dimensions[1].height = 32

    for i, (name, _w) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=2, column=i)
        _fill_font(ws, cell, name, font=HEADER_FONT, fill=HEADER_FILL, align=CENTER)
    ws.row_dimensions[2].height = 26

    first_data_row = 3
    for offset, item in enumerate(data.ITEMS):
        r = first_data_row + offset
        band = BAND_FILL if offset % 2 == 1 else None
        values = [
            item["id"],
            item["aspect"],
            item["title"],
            item["method"],
            item["criteria"],
            item["action"],
            item["basis"],
            item["level"],
            "☐",
            "",
            "",
            "",
            "",
        ]
        for i, value in enumerate(values, start=1):
            align = CENTER if i in (1, 2, 8, 9, 10, 11, 12) else WRAP_TOP
            _fill_font(ws, ws.cell(row=r, column=i), value, fill=band, align=align)
        ws.row_dimensions[r].height = _row_height(item)

    last_row = first_data_row + n - 1

    # 勾选列：☐ / ☑ 二选一；结论列：通过 / 不通过 / 不适用
    dv_check = DataValidation(type="list", formula1='"☐,☑"', allow_blank=False,
                              showErrorMessage=True, errorTitle="只能选 ☐ 或 ☑",
                              error="未检查选 ☐，已检查选 ☑。")
    dv_result = DataValidation(type="list", formula1='"通过,不通过,不适用"', allow_blank=True,
                               showErrorMessage=True, errorTitle="结论取值非法",
                               error="只能选 通过 / 不通过 / 不适用。")
    dv_level = DataValidation(type="list", formula1='"阻断,重要,一般"', allow_blank=True,
                              showErrorMessage=True, errorTitle="级别取值非法",
                              error="只能选 阻断 / 重要 / 一般。")
    dv_date = DataValidation(type="date", operator="between",
                             formula1="DATE(2026,1,1)", formula2="DATE(2030,12,31)",
                             allow_blank=True, showErrorMessage=True, errorTitle="日期格式不对",
                             error="请填 2026-01-01 至 2030-12-31 之间的日期。")
    for dv in (dv_check, dv_result, dv_level, dv_date):
        ws.add_data_validation(dv)
    dv_check.add(CHECK_COL + str(first_data_row) + ":" + CHECK_COL + str(last_row))
    dv_result.add(RESULT_COL + str(first_data_row) + ":" + RESULT_COL + str(last_row))
    dv_level.add(LEVEL_COL + str(first_data_row) + ":" + LEVEL_COL + str(last_row))
    dv_date.add(DATE_COL + str(first_data_row) + ":" + DATE_COL + str(last_row))

    # 结论上色，扫一眼就知道哪几项挂了
    result_range = RESULT_COL + str(first_data_row) + ":" + RESULT_COL + str(last_row)
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"通过"'],
                                                           fill=GREEN_FILL))
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"不通过"'],
                                                           fill=RED_FILL))
    ws.conditional_formatting.add(result_range, CellIsRule(operator="equal", formula=['"不适用"'],
                                                           fill=GRAY_FILL))
    level_range = LEVEL_COL + str(first_data_row) + ":" + LEVEL_COL + str(last_row)
    ws.conditional_formatting.add(level_range, CellIsRule(operator="equal", formula=['"阻断"'],
                                                          font=Font(name="微软雅黑", size=9, bold=True,
                                                                    color="C00000")))

    ws.freeze_panes = "C" + str(first_data_row)
    ws.auto_filter.ref = "A2:" + last_col + str(last_row)

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:2"
    return last_row


def _row_height(item: dict) -> float:
    """按最长的三列估算行高，保证打印与屏幕都不截断。"""
    limits = [("检查方法", 56), ("通过标准", 52), ("不通过时的处理", 40), ("检查项", 30)]
    lines = 1
    for field, width in limits:
        text = item["method"] if field == "检查方法" else (
            item["criteria"] if field == "通过标准" else (
                item["action"] if field == "不通过时的处理" else item["title"]))
        chars_per_line = max(8, int(width / 1.9))
        lines = max(lines, math.ceil(len(text) / chars_per_line))
    return min(180, max(46, lines * 14 + 8))


def build_stats_sheet(wb: Workbook, last_row: int) -> None:
    ws = wb.create_sheet("统计")
    ws.sheet_view.showGridLines = False
    for i, w in enumerate([18, 10, 10, 10, 10, 10, 12], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.merge_cells("A1:G1")
    _fill_font(ws, ws["A1"], "自查进度统计（改结论后自动刷新）", font=TITLE_FONT,
               align=Alignment(vertical="center"))
    ws.row_dimensions[1].height = 30

    headers = ["检查方面", "项数", "通过", "不通过", "不适用", "未填", "完成率"]
    for i, name in enumerate(headers, start=1):
        _fill_font(ws, ws.cell(row=3, column=i), name, font=HEADER_FONT, fill=HEADER_FILL, align=CENTER)

    sheet = "'自查清单'!"
    rng_result = sheet + "$" + RESULT_COL + "$3:$" + RESULT_COL + "$" + str(last_row)
    rng_aspect = sheet + "$B$3:$B$" + str(last_row)
    rng_check = sheet + "$" + CHECK_COL + "$3:$" + CHECK_COL + "$" + str(last_row)

    r = 4
    for aspect in data.ASPECTS:
        name = aspect["name"]
        _fill_font(ws, ws.cell(row=r, column=1), name, align=Alignment(vertical="center"))
        ws.cell(row=r, column=2).value = len(data.items_by_aspect(name))
        ws.cell(row=r, column=3).value = '=COUNTIFS(' + rng_aspect + ',"' + name + '",' + rng_result + ',"通过")'
        ws.cell(row=r, column=4).value = '=COUNTIFS(' + rng_aspect + ',"' + name + '",' + rng_result + ',"不通过")'
        ws.cell(row=r, column=5).value = '=COUNTIFS(' + rng_aspect + ',"' + name + '",' + rng_result + ',"不适用")'
        ws.cell(row=r, column=6).value = '=B' + str(r) + '-C' + str(r) + '-D' + str(r) + '-E' + str(r)
        ws.cell(row=r, column=7).value = '=IF(B' + str(r) + '=0,0,C' + str(r) + '/B' + str(r) + ')'
        ws.cell(row=r, column=7).number_format = "0%"
        for c in range(1, 8):
            cell = ws.cell(row=r, column=c)
            cell.font = BODY_FONT
            cell.border = BORDER
            if c > 1:
                cell.alignment = CENTER
        r += 1

    total_row = r
    _fill_font(ws, ws.cell(row=total_row, column=1), "合计", font=BOLD_FONT, align=CENTER)
    for c in range(2, 7):
        letter = get_column_letter(c)
        cell = ws.cell(row=total_row, column=c)
        cell.value = '=SUM(' + letter + '4:' + letter + str(total_row - 1) + ')'
        cell.font = BOLD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    rate = ws.cell(row=total_row, column=7)
    rate.value = '=IF(B' + str(total_row) + '=0,0,C' + str(total_row) + '/B' + str(total_row) + ')'
    rate.number_format = "0%"
    rate.font = BOLD_FONT
    rate.alignment = CENTER
    rate.border = BORDER

    # 固定值区：由数据源现算，供人一眼核对（测试会断言与数据源一致）
    counts = data.counts_by_aspect()
    levels = {lv: sum(1 for i in data.ITEMS if i["level"] == lv) for lv in data.LEVELS}
    r = total_row + 2
    fixed = [
        ("清单总项数", len(data.ITEMS), "不少于 20 项"),
        ("覆盖方面数", len(data.ASPECTS), "基础信息 / 隐私 / 内容 / 功能 / 合规"),
        ("基础信息项数", counts["基础信息"], "名称、简介、类目、主体与管理员、提审信息"),
        ("隐私项数", counts["隐私"], "指引、弹窗、按需授权、SDK、注销"),
        ("内容项数", counts["内容"], "测试数据、未完成文案、发布审核、图片、会员信息"),
        ("功能项数", counts["功能"], "测试账号、主要路径、支付退款、微信能力"),
        ("合规项数", counts["合规"], "诱导分享、生成式 AI、强制授权、绝对化用语、举报"),
        ("阻断级项数", levels.get("阻断", 0), "任一项不通过即不得提审"),
        ("重要级项数", levels.get("重要", 0), "当版必须整改"),
        ("一般级项数", levels.get("一般", 0), "可排入下一版"),
    ]
    for label, value, note in fixed:
        _fill_font(ws, ws.cell(row=r, column=1), label, font=BOLD_FONT,
                   align=Alignment(vertical="center"))
        cell = ws.cell(row=r, column=2)
        cell.value = value
        cell.font = BODY_FONT
        cell.alignment = CENTER
        cell.border = BORDER
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
        _fill_font(ws, ws.cell(row=r, column=3), note, align=Alignment(vertical="center"))
        r += 1

    # 已勾选数：勾选列选 ☑ 的条数
    r += 1
    _fill_font(ws, ws.cell(row=r, column=1), "已勾选（☑）", font=BOLD_FONT, align=Alignment(vertical="center"))
    cell = ws.cell(row=r, column=2)
    cell.value = '=COUNTIF(' + rng_check + ',"☑")'
    cell.font = BODY_FONT
    cell.alignment = CENTER
    cell.border = BORDER


def build_xlsx(out_dir: Path) -> Path:
    wb = Workbook()
    wb.remove(wb.active)
    build_usage_sheet(wb)
    last_row = build_checklist_sheet(wb)
    build_stats_sheet(wb, last_row)
    wb.active = 1
    wb.properties.creator = "会员空间平台 · 提审自查"
    wb.properties.title = data.TITLE
    wb.properties.subject = "微信小程序提审前自查清单"
    wb.properties.created = FIXED_TIME
    wb.properties.modified = FIXED_TIME
    target = out_dir / "checklist.xlsx"
    wb.save(target)
    return target


def _md_cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\n", " ")


def build_markdown(out_dir: Path) -> Path:
    counts = data.counts_by_aspect()
    levels = {lv: sum(1 for i in data.ITEMS if i["level"] == lv) for lv in data.LEVELS}
    lines = []
    lines.append("# " + data.TITLE + "（v" + data.VERSION + "）")
    lines.append("")
    lines.append("> " + data.SUBTITLE)
    lines.append(">")
    lines.append("> " + data.TOTAL_DECLARATION + "；" + RESULT_RULE)
    lines.append("")
    lines.append("## 清单概览")
    lines.append("")
    lines.append("| 检查方面 | 项数 | 阻断 | 重要 | 一般 | 覆盖内容 |")
    lines.append("| --- | ---: | ---: | ---: | ---: | --- |")
    for aspect in data.ASPECTS:
        name = aspect["name"]
        sub = data.items_by_aspect(name)
        lv = {k: sum(1 for i in sub if i["level"] == k) for k in data.LEVELS}
        lines.append("| " + name + " | " + str(len(sub)) + " | " + str(lv["阻断"]) + " | "
                     + str(lv["重要"]) + " | " + str(lv["一般"]) + " | " + aspect["desc"] + " |")
    lines.append("| **合计** | **" + str(len(data.ITEMS)) + "** | **" + str(levels["阻断"]) + "** | **"
                 + str(levels["重要"]) + "** | **" + str(levels["一般"]) + "** | 5 个方面 |")
    lines.append("")
    lines.append("## 使用方法")
    lines.append("")
    for step in USAGE_STEPS:
        lines.append(step)
    lines.append("")
    lines.append("Excel 版（checklist.xlsx）的「勾选」列可选 ☐ / ☑，「结论」列下拉为 "
                 "通过 / 不通过 / 不适用，「统计」页按结论自动汇总完成率。本 Markdown 版用于评审阅读，"
                 "两份内容由同一数据源生成，条目与文字完全一致。")
    lines.append("")

    numerals = ["一", "二", "三", "四", "五"]
    for idx, aspect in enumerate(data.ASPECTS):
        name = aspect["name"]
        sub = data.items_by_aspect(name)
        lines.append("## " + numerals[idx] + "、" + name + "（" + str(len(sub)) + " 项）")
        lines.append("")
        lines.append("| 编号 | 检查项 | 检查方法 | 通过标准 | 不通过时的处理 | 依据 | 级别 | 勾选 |")
        lines.append("| --- | --- | --- | --- | --- | --- | --- | :---: |")
        for item in sub:
            lines.append("| " + " | ".join([
                item["id"],
                _md_cell(item["title"]),
                _md_cell(item["method"]),
                _md_cell(item["criteria"]),
                _md_cell(item["action"]),
                _md_cell(item["basis"]),
                item["level"],
                "☐",
            ]) + " |")
        lines.append("")

    lines.append("## 勾选总表")
    lines.append("")
    lines.append("打印或复制到提审工单时用这一段，逐项打勾；全部通过后再提交提审。")
    lines.append("")
    for aspect in data.ASPECTS:
        lines.append("### " + aspect["name"])
        lines.append("")
        for item in data.items_by_aspect(aspect["name"]):
            lines.append("- [ ] " + item["id"] + " " + item["title"])
        lines.append("")

    lines.append("## 维护说明")
    lines.append("")
    lines.append("- 数据源：scripts/checklist_items.py（唯一来源，改条目改这里）。")
    lines.append("- 重新生成：python scripts/build_xlsx.py")
    lines.append("- 交付校验：python scripts/verify_delivery.py && pytest -q")
    lines.append("- 本清单只使用虚构测试数据（示例会所、示例企业、掩码手机号），"
                 "不含任何真实个人信息或企业信息。")
    lines.append("")

    target = out_dir / "checklist.md"
    target.write_text("\n".join(lines), encoding="utf-8", newline="\n")
    return target


def check_consistency(out_dir: Path) -> list:
    """只校验现有产物是否与数据源一致，返回问题列表。"""
    problems = []
    xlsx = out_dir / "checklist.xlsx"
    md = out_dir / "checklist.md"
    if not xlsx.exists():
        problems.append("缺少 checklist.xlsx")
    else:
        wb = load_workbook(xlsx)
        ws = wb["自查清单"]
        ids = []
        for row in ws.iter_rows(min_row=3, values_only=True):
            if row[0]:
                ids.append(row[0])
        expected = [i["id"] for i in data.ITEMS]
        if ids != expected:
            problems.append("Excel 行与数据源不一致：%d 行 vs %d 项" % (len(ids), len(expected)))
    if not md.exists():
        problems.append("缺少 checklist.md")
    else:
        text = md.read_text(encoding="utf-8")
        missing = [i["id"] for i in data.ITEMS if i["id"] not in text]
        if missing:
            problems.append("Markdown 缺条目：" + ",".join(missing))
    return problems


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="生成提审自查清单（xlsx + md）")
    parser.add_argument("--out-dir", default=None, help="输出目录，默认仓库根目录")
    parser.add_argument("--check", action="store_true", help="只校验现有产物，不重新生成")
    args = parser.parse_args(argv)

    root = Path(__file__).resolve().parents[1]
    out_dir = Path(args.out_dir).resolve() if args.out_dir else root
    out_dir.mkdir(parents=True, exist_ok=True)

    issues = data.validate()
    if issues:
        print("数据源自检未通过：")
        for issue in issues:
            print(" - " + issue)
        return 1

    if args.check:
        problems = check_consistency(out_dir)
        if problems:
            print("产物与数据源不一致：")
            for p in problems:
                print(" - " + p)
            return 1
        print("产物与数据源一致：" + str(len(data.ITEMS)) + " 项 / " + str(len(data.ASPECTS)) + " 个方面")
        return 0

    xlsx = build_xlsx(out_dir)
    md = build_markdown(out_dir)
    print("生成 " + str(xlsx) + "（" + str(len(data.ITEMS)) + " 项）")
    print("生成 " + str(md))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
