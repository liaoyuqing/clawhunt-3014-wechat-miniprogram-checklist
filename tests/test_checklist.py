"""提审自查清单交付的验收断言。

覆盖三条 AC：
  AC1 自查项不少于 20 项、覆盖 5 个方面
  AC2 每项写明检查方法、通过标准、不通过时的处理（且不是空话）
  AC3 清单可直接勾选使用（Excel 可读、有勾选列与结论下拉、Markdown 同步）

运行：pytest -q
"""

from __future__ import annotations

import re
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))

import build_xlsx  # noqa: E402
import checklist_items as data  # noqa: E402

REQUIRED_ASPECTS = ["基础信息", "隐私", "内容", "功能", "合规"]
# 需求正文点名的检查对象，必须能在清单里找到落点
REQUIRED_TOPICS = [
    "名称", "简介", "类目", "主体", "管理员",
    "隐私", "授权", "测试数据", "审核",
    "测试账号", "路径",
    "诱导分享", "生成式",
]
VAGUE_PHRASES = ["确认无误", "正常即可", "没问题", "自行判断", "视情况而定"]


def all_text(item: dict) -> str:
    return "".join(item[k] for k in ("title", "method", "criteria", "action", "basis"))


# ---------------------------------------------------------------- AC1


def test_total_items_at_least_20():
    assert len(data.ITEMS) >= 20, "需求要求自查项不少于 20 项"


def test_total_items_matches_declaration():
    assert len(data.ITEMS) == 24
    assert "共 24 项" in data.TOTAL_DECLARATION


def test_five_aspects_in_required_order():
    assert [a["name"] for a in data.ASPECTS] == REQUIRED_ASPECTS


def test_aspect_counts_match_declaration():
    counts = data.counts_by_aspect()
    assert counts == {"基础信息": 5, "隐私": 5, "内容": 5, "功能": 4, "合规": 5}
    assert counts == data.EXPECTED_ASPECT_COUNTS
    assert sum(counts.values()) == len(data.ITEMS)
    for name, count in counts.items():
        assert count >= 4, name + " 至少 4 项才算覆盖该方面"


def test_ids_unique_and_follow_naming():
    ids = [i["id"] for i in data.ITEMS]
    assert len(ids) == len(set(ids))
    pattern = re.compile(r"^(BI|PR|CT|FN|CM)-\d{2}$")
    for item in data.ITEMS:
        assert pattern.match(item["id"]), item["id"]
        prefix = {"基础信息": "BI", "隐私": "PR", "内容": "CT", "功能": "FN", "合规": "CM"}[item["aspect"]]
        assert item["id"].startswith(prefix + "-")


def test_required_topics_covered():
    blob = "\n".join(all_text(i) for i in data.ITEMS)
    missing = [t for t in REQUIRED_TOPICS if t not in blob]
    assert not missing, "需求点名的检查对象未覆盖：" + ",".join(missing)


# ---------------------------------------------------------------- AC2


def test_every_item_has_three_columns_non_empty():
    for item in data.ITEMS:
        for field, label in (("method", "检查方法"), ("criteria", "通过标准"), ("action", "不通过时的处理")):
            value = item[field].strip()
            assert value, item["id"] + " 缺少" + label
            assert len(value) >= 20, item["id"] + " 的" + label + "过于简略（<20 字）"


def test_method_points_to_concrete_ui_path():
    for item in data.ITEMS:
        assert "→" in item["method"], item["id"] + " 的检查方法没有写到具体入口"
        assert len(item["method"]) >= 30, item["id"] + " 的检查方法不够具体"


def test_method_mentions_tool_or_account():
    markers = ["账号", "后台", "真机", "开发者工具", "面板", "设置", "管理", "公众平台", "日志"]
    for item in data.ITEMS:
        assert any(m in item["method"] for m in markers), item["id"] + " 未说明用什么工具/账号检查"


def test_criteria_is_measurable():
    for item in data.ITEMS:
        assert len(item["criteria"]) >= 20, item["id"] + " 的通过标准过于笼统"
        assert re.search(r"\d|已通过|一致|可达|可查|0 处|0 条|可点击", item["criteria"]), \
            item["id"] + " 的通过标准缺少可判定依据"


def test_action_is_an_action_not_a_platitude():
    for item in data.ITEMS:
        assert len(item["action"]) >= 15, item["id"] + " 的不通过处理过于笼统"
        assert any(v in item["action"] for v in ["补", "改", "下架", "删除", "隐藏", "修复", "新建",
                                                 "更换", "接入", "统一", "修", "移除", "重置", "关闭"]), \
            item["id"] + " 的不通过处理没有写清动作"


def test_no_vague_wording():
    blob = "\n".join(all_text(i) for i in data.ITEMS)
    hits = [p for p in VAGUE_PHRASES if p in blob]
    assert not hits, "出现空话表述：" + ",".join(hits)


def test_every_item_has_basis_and_level():
    for item in data.ITEMS:
        assert item["basis"].strip(), item["id"] + " 缺少依据"
        assert item["level"] in ("阻断", "重要", "一般"), item["id"] + " 级别非法"


def test_data_source_self_check_passes():
    assert data.validate() == []


# ---------------------------------------------------------------- AC3 Excel


@pytest.fixture(scope="module")
def workbook():
    return load_workbook(ROOT / "checklist.xlsx")


def test_xlsx_exists_and_readable(workbook):
    assert (ROOT / "checklist.xlsx").stat().st_size > 8000
    assert workbook.sheetnames == ["使用说明", "自查清单", "统计"]


def test_xlsx_row_count_matches_source(workbook):
    ws = workbook["自查清单"]
    ids = [row[0] for row in ws.iter_rows(min_row=3, values_only=True) if row[0]]
    assert ids == [i["id"] for i in data.ITEMS]


def test_xlsx_has_required_headers(workbook):
    ws = workbook["自查清单"]
    headers = [c.value for c in ws[2]]
    for name in ["序号", "检查方面", "检查项", "检查方法", "通过标准", "不通过时的处理",
                 "依据", "级别", "勾选", "结论", "检查人", "检查日期"]:
        assert name in headers, "缺少表头：" + name


def test_xlsx_has_result_dropdown(workbook):
    ws = workbook["自查清单"]
    formulas = [dv.formula1 for dv in ws.data_validations.dataValidation]
    assert any(f and "通过" in f and "不通过" in f and "不适用" in f for f in formulas), \
        "结论列缺少 通过/不通过/不适用 下拉"


def test_xlsx_has_checkbox_dropdown(workbook):
    ws = workbook["自查清单"]
    formulas = [dv.formula1 for dv in ws.data_validations.dataValidation]
    assert any(f and "☐" in f and "☑" in f for f in formulas), "勾选列缺少 ☐/☑ 下拉"


def test_xlsx_dropdowns_cover_every_data_row(workbook):
    ws = workbook["自查清单"]
    last = 2 + len(data.ITEMS)
    for dv in ws.data_validations.dataValidation:
        if dv.formula1 and "不通过" in dv.formula1:
            assert str(last) in str(dv.sqref), "结论下拉未覆盖到末行"


def test_xlsx_defaults_are_unchecked(workbook):
    ws = workbook["自查清单"]
    for row in ws.iter_rows(min_row=3, max_row=2 + len(data.ITEMS), values_only=True):
        assert row[8] == "☐", row[0] + " 勾选列默认值应为 ☐"
        assert row[9] in (None, ""), row[0] + " 结论列应留空待填"


def test_xlsx_cells_match_source(workbook):
    ws = workbook["自查清单"]
    rows = [row for row in ws.iter_rows(min_row=3, values_only=True) if row[0]]
    for row, item in zip(rows, data.ITEMS):
        assert row[0] == item["id"]
        assert row[1] == item["aspect"]
        assert row[2] == item["title"]
        assert row[3] == item["method"]
        assert row[4] == item["criteria"]
        assert row[5] == item["action"]
        assert row[6] == item["basis"]
        assert row[7] == item["level"]


def test_xlsx_stats_sheet_declares_real_numbers(workbook):
    ws = workbook["统计"]
    fixed = {row[0]: row[1] for row in ws.iter_rows(min_row=1, max_col=2, values_only=True) if row[0]}
    assert fixed["清单总项数"] == len(data.ITEMS)
    assert fixed["覆盖方面数"] == len(data.ASPECTS)
    for name, count in data.counts_by_aspect().items():
        assert fixed[name + "项数"] == count
    formulas = [c.value for row in ws.iter_rows() for c in row if isinstance(c.value, str)]
    assert any(v.startswith("=COUNTIFS") for v in formulas), "统计页缺少自动汇总公式"


# ---------------------------------------------------------------- AC3 Markdown


def test_markdown_contains_every_item():
    text = (ROOT / "checklist.md").read_text(encoding="utf-8")
    for item in data.ITEMS:
        assert item["id"] in text
        assert item["title"] in text
    assert text.count("- [ ] ") == len(data.ITEMS)


def test_markdown_declares_totals_and_aspects():
    text = (ROOT / "checklist.md").read_text(encoding="utf-8")
    assert "共 24 项" in text
    for name, count in data.counts_by_aspect().items():
        assert "## " in text
        assert name in text
    assert text.count("## ") >= 5


# ---------------------------------------------------------------- 可复现与卫生


def test_rebuild_reproduces_same_content(tmp_path):
    build_xlsx.build_xlsx(tmp_path)
    build_xlsx.build_markdown(tmp_path)
    rebuilt = load_workbook(tmp_path / "checklist.xlsx")
    committed = load_workbook(ROOT / "checklist.xlsx")
    assert rebuilt.sheetnames == committed.sheetnames
    for name in committed.sheetnames:
        a = [[c.value for c in row] for row in committed[name].iter_rows()]
        b = [[c.value for c in row] for row in rebuilt[name].iter_rows()]
        assert a == b, name + " 页内容与重新生成的结果不一致"
    assert (tmp_path / "checklist.md").read_text(encoding="utf-8") == \
        (ROOT / "checklist.md").read_text(encoding="utf-8")


def test_build_script_check_mode_passes():
    proc = subprocess.run([sys.executable, str(SCRIPTS / "build_xlsx.py"), "--check"],
                          cwd=str(ROOT), capture_output=True, text=True, timeout=120)
    assert proc.returncode == 0, proc.stdout + proc.stderr
    assert "产物与数据源一致" in proc.stdout


def test_no_real_personal_data():
    blob = "\n".join(all_text(i) for i in data.ITEMS)
    blob += (ROOT / "checklist.md").read_text(encoding="utf-8")
    assert not re.findall(r"(?<!\d)1[3-9]\d{9}(?!\d)", blob), "出现未脱敏的 11 位手机号"


def test_no_secret_material():
    token = re.compile(r"\b(?:cp|gh)[a-z]_[A-Za-z0-9]{16,}")
    files = [ROOT / "checklist.md", ROOT / "README.md",
             SCRIPTS / "checklist_items.py", SCRIPTS / "build_xlsx.py"]
    for path in files:
        text = path.read_text(encoding="utf-8")
        assert not token.search(text), path.name + " 含疑似令牌"
        assert "PRIVATE KEY" not in text, path.name + " 含私钥标记"
