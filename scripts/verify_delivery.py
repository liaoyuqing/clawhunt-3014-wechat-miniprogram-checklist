"""对交付物做实测并把结果写成机器可读日志 docs/checks/ac-states.log。

日志每一行是一次真实测量（不是手写的期望值）：读 Excel、读 Markdown、跑数据源自检，
把实测值与期望值并排写出来，便于评审对照 AC。退出码 0 表示全部符合。

用法（仓库根目录）：python scripts/verify_delivery.py
"""

from __future__ import annotations

import datetime as dt
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
import checklist_items as data  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
LOG_PATH = ROOT / "docs" / "checks" / "ac-states.log"

PHONE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
# 令牌形状：<两字母前缀>_<长随机串>。这里只匹配形状、不写字面前缀，避免检查脚本自身被密钥扫描命中。
TOKEN_RE = re.compile(r"\b(?:cp|gh)[a-z]_[A-Za-z0-9]{16,}")
PRIVATE_KEY_MARK = "PRIVATE KEY"


def stats_value(ws, label):
    """在统计页按标签取固定值单元格（B 列）。"""
    for row in ws.iter_rows(min_row=1, max_col=2, values_only=True):
        if row[0] == label:
            return row[1]
    return None


def measure() -> list:
    """返回 [(AC, 检查项, 期望值, 实测值, 结论, 证据)]。"""
    out = []
    counts = data.counts_by_aspect()
    items = data.ITEMS

    out.append(("AC1", "自查项总数", ">= 20", str(len(items)),
                "PASS" if len(items) >= 20 else "FAIL", "scripts/checklist_items.py"))
    out.append(("AC1", "覆盖方面数", "= 5", str(len(data.ASPECTS)),
                "PASS" if len(data.ASPECTS) == 5 else "FAIL", "scripts/checklist_items.py"))
    dist = " / ".join(str(counts[a["name"]]) for a in data.ASPECTS)
    out.append(("AC1", "各方面项数", "5 / 5 / 5 / 4 / 5", dist,
                "PASS" if counts == data.EXPECTED_ASPECT_COUNTS else "FAIL",
                "scripts/checklist_items.py"))
    out.append(("AC1", "方面名称", "基础信息/隐私/内容/功能/合规",
                "/".join(a["name"] for a in data.ASPECTS),
                "PASS" if [a["name"] for a in data.ASPECTS] ==
                ["基础信息", "隐私", "内容", "功能", "合规"] else "FAIL",
                "scripts/checklist_items.py"))

    empty = [i["id"] for i in items
             if not (i["method"].strip() and i["criteria"].strip() and i["action"].strip())]
    out.append(("AC2", "三列（方法/标准/处理）非空", str(len(items)) + " / " + str(len(items)),
                str(len(items) - len(empty)) + " / " + str(len(items)),
                "PASS" if not empty else "FAIL", "scripts/checklist_items.py"))
    arrow = sum(1 for i in items if "→" in i["method"])
    out.append(("AC2", "检查方法含具体操作路径（→）", str(len(items)), str(arrow),
                "PASS" if arrow == len(items) else "FAIL", "scripts/checklist_items.py"))
    numeric = sum(1 for i in items if re.search(r"\d", i["criteria"]))
    out.append(("AC2", "通过标准含量化判定（含数字）", ">= 20", str(numeric),
                "PASS" if numeric >= 20 else "FAIL", "scripts/checklist_items.py"))

    xlsx = ROOT / "checklist.xlsx"
    wb = load_workbook(xlsx)
    ws = wb["自查清单"]
    ids = [r[0] for r in ws.iter_rows(min_row=3, values_only=True) if r[0]]
    out.append(("AC3", "Excel 可被 openpyxl 读回", "可读", "可读，工作表 " + ",".join(wb.sheetnames),
                "PASS", "checklist.xlsx"))
    out.append(("AC3", "Excel 数据行数", str(len(items)), str(len(ids)),
                "PASS" if ids == [i["id"] for i in items] else "FAIL", "checklist.xlsx"))
    formulas = [dv.formula1 for dv in ws.data_validations.dataValidation]
    has_result = any("通过" in f and "不通过" in f and "不适用" in f for f in formulas)
    out.append(("AC3", "结论列下拉 通过/不通过/不适用", "存在", "存在" if has_result else "缺失",
                "PASS" if has_result else "FAIL", "checklist.xlsx"))
    has_check = any("☑" in f for f in formulas)
    out.append(("AC3", "勾选列下拉 ☐/☑", "存在", "存在" if has_check else "缺失",
                "PASS" if has_check else "FAIL", "checklist.xlsx"))
    checks = [r[8] for r in ws.iter_rows(min_row=3, values_only=True) if r[0]]
    unchecked = sum(1 for c in checks if c == "☐")
    out.append(("AC3", "勾选列默认 ☐（未勾选）", str(len(items)), str(unchecked),
                "PASS" if unchecked == len(items) else "FAIL", "checklist.xlsx"))
    stats = wb["统计"]
    declared = stats_value(stats, "清单总项数")
    out.append(("AC3", "统计页「清单总项数」与数据源一致", str(len(items)), str(declared),
                "PASS" if declared == len(items) else "FAIL", "checklist.xlsx"))
    declared_aspects = stats_value(stats, "覆盖方面数")
    out.append(("AC3", "统计页「覆盖方面数」", str(len(data.ASPECTS)), str(declared_aspects),
                "PASS" if declared_aspects == len(data.ASPECTS) else "FAIL", "checklist.xlsx"))

    md = (ROOT / "checklist.md").read_text(encoding="utf-8")
    md_ids = [i["id"] for i in items if i["id"] in md]
    out.append(("AC3", "Markdown 条目数", str(len(items)), str(len(md_ids)),
                "PASS" if len(md_ids) == len(items) else "FAIL", "checklist.md"))
    boxes = md.count("- [ ] ")
    out.append(("AC3", "Markdown 可勾选框数", str(len(items)), str(boxes),
                "PASS" if boxes == len(items) else "FAIL", "checklist.md"))
    out.append(("AC3", "Markdown 声明总数", "共 24 项", "命中" if "共 24 项" in md else "未命中",
                "PASS" if "共 24 项" in md else "FAIL", "checklist.md"))

    blob = "\n".join([md, xlsx.name] + [i["method"] + i["criteria"] + i["action"] + i["title"]
                                         for i in items])
    phones = PHONE_RE.findall(blob)
    out.append(("卫生", "无未脱敏手机号", "0", str(len(phones)),
                "PASS" if not phones else "FAIL", "checklist.md + checklist.xlsx"))
    secrets = TOKEN_RE.findall(blob)
    if PRIVATE_KEY_MARK in blob:
        secrets.append(PRIVATE_KEY_MARK)
    out.append(("卫生", "无密钥/令牌字样", "0", str(len(secrets)),
                "PASS" if not secrets else "FAIL", "checklist.md + checklist.xlsx"))
    out.append(("数据源自检", "编号唯一/字段非空/计数一致", "无问题",
                "无问题" if not data.validate() else "; ".join(data.validate()),
                "PASS" if not data.validate() else "FAIL", "scripts/checklist_items.py"))
    return out


def main() -> int:
    results = measure()
    stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        "# 提审自查清单交付 · AC 状态实测日志",
        "# 生成脚本：scripts/verify_delivery.py（每次运行重新测量，不是手写值）",
        "# 生成时间：" + stamp,
        "# 字段：AC | 检查项 | 期望值 | 实测值 | 结论 | 证据文件",
    ]
    for ac, name, expect, actual, verdict, evidence in results:
        lines.append(" | ".join([ac, name, expect, actual, verdict, evidence]))

    failed = [r for r in results if r[4] != "PASS"]
    lines.append("")
    lines.append("# 汇总：共 " + str(len(results)) + " 项，PASS " + str(len(results) - len(failed))
                 + "，FAIL " + str(len(failed)))
    LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
    LOG_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8", newline="\n")

    for line in lines:
        print(line)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
