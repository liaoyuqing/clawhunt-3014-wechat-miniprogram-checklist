# 会员空间平台 · 微信小程序提审前自查清单

面向「会员空间平台」微信小程序会员端，每次提审前逐项执行的自查清单：**24 项、5 个方面**（基础信息 / 隐私 / 内容 / 功能 / 合规），每项都写明**检查方法**（点哪里、看什么、用什么账号）、**通过标准**（可判定）、**不通过时的处理**（谁做什么）。

交付两种可直接使用的形态，内容由同一份数据源生成，不会出现「Excel 和文档不一致」：

- `checklist.xlsx`：可勾选使用。勾选列 `☐ / ☑` 下拉、结论列 `通过 / 不通过 / 不适用` 下拉、日期列校验、结论自动上色，另有「统计」页按结论实时汇总完成率。
- `checklist.md`：Markdown 版，评审直接在网页上读；末尾附 24 个可勾选框，便于复制进提审工单。

## 交付物

| 文件 | 说明 |
| --- | --- |
| `checklist.xlsx` | 主交付物：24 项自查清单（使用说明 / 自查清单 / 统计 三张表） |
| `checklist.md` | Markdown 版清单，含 5 个方面明细表与勾选总表 |
| `scripts/checklist_items.py` | **唯一数据源**：24 条检查项、5 个方面、级别与依据 |
| `scripts/build_xlsx.py` | 由数据源生成 `checklist.xlsx` 与 `checklist.md`（可复跑，`--check` 只校验） |
| `scripts/verify_delivery.py` | 实测交付物并写 `docs/checks/ac-states.log`（实测值，非手写） |
| `scripts/inspect_xlsx.py` | 把 Excel 结构（表头 / 下拉范围 / 冻结窗格 / 公式）导出成纯文本 |
| `tests/test_checklist.py` | 29 条 pytest 断言，覆盖三条 AC 与卫生检查 |
| `docs/checks/ac-states.log` | AC 逐项实测日志（20 项，全部 PASS） |
| `docs/checks/test-output.txt` | 真实 pytest 输出（29 passed） |
| `docs/checks/xlsx-structure.txt` | Excel 结构实测导出，供打不开 Excel 的评审核对 |

## 运行与测试

环境：Python 3.11+（实测 3.11.9）。依赖只有 `openpyxl` 与 `pytest`。

一条命令跑通全部测试：

```bash
pip install -r requirements.txt && pytest -q
```

实测输出（退出码 0）：

```text
.............................                                            [100%]
29 passed in 1.49s
```

其他命令：

```bash
python scripts/build_xlsx.py            # 重新生成 checklist.xlsx 与 checklist.md
python scripts/build_xlsx.py --check    # 只校验现有产物与数据源是否一致
python scripts/verify_delivery.py       # 实测交付物，打印并写 docs/checks/ac-states.log
python scripts/inspect_xlsx.py          # 打印 Excel 结构
```

## 逐条 AC 对照

| AC（需求原文） | 实现位置 | 证据 | 结果 |
| --- | --- | --- | --- |
| 1. 自查项不少于 20 项，覆盖 5 个方面 | `scripts/checklist_items.py`（`ITEMS` 24 条、`ASPECTS` 5 个、`EXPECTED_ASPECT_COUNTS`） | `tests/test_checklist.py::test_total_items_at_least_20`、`::test_five_aspects_in_required_order`、`::test_aspect_counts_match_declaration`；`docs/checks/ac-states.log` 前 4 行 | 通过：24 项，基础信息 5 / 隐私 5 / 内容 5 / 功能 4 / 合规 5 |
| 2. 每项写明检查方法与通过标准 | 同上，每条含 `method` / `criteria` / `action` / `basis` / `level` | `::test_every_item_has_three_columns_non_empty`、`::test_method_points_to_concrete_ui_path`、`::test_criteria_is_measurable`、`::test_action_is_an_action_not_a_platitude`、`::test_no_vague_wording` | 通过：24/24 三列非空；方法均含具体入口路径（→）；通过标准含量化判定 |
| 3. 清单可直接勾选使用 | `scripts/build_xlsx.py`（勾选列 `☐/☑`、结论列 `通过/不通过/不适用`、条件格式、统计页） | `::test_xlsx_has_checkbox_dropdown`、`::test_xlsx_has_result_dropdown`、`::test_xlsx_defaults_are_unchecked`、`::test_xlsx_cells_match_source`、`::test_xlsx_stats_sheet_declares_real_numbers`；`docs/checks/xlsx-structure.txt` 的 `data_validations` 段 | 通过：下拉覆盖 I3:I26 / J3:J26，默认全部 `☐` 且结论留空 |

补充证据：`::test_rebuild_reproduces_same_content` 证明删掉产物后可由脚本原样重建（单元格逐格比对一致、Markdown 全文一致）；`::test_build_script_check_mode_passes` 证明 `--check` 退出码 0。

## 清单内容概览

| 方面 | 项数 | 阻断 | 重要 | 一般 | 覆盖内容 |
| --- | ---: | ---: | ---: | ---: | --- |
| 基础信息 | 5 | 3 | 2 | 0 | 名称、服务类目、主体与成员权限、头像/简介/客服/投诉、提审信息与测试账号 |
| 隐私 | 5 | 4 | 1 | 0 | 隐私指引与收集项一致、首屏弹窗与拒绝分支、按需授权、SDK 清单与跨境、注销与撤回 |
| 内容 | 5 | 4 | 1 | 0 | 测试数据残留、未完成文案、发布内容审核、图片内容安全、会员信息授权与脱敏 |
| 功能 | 4 | 2 | 1 | 1 | 测试账号可用、主要路径与弱网、支付金额（分）与退款、分享/订阅消息/客服 |
| 合规 | 5 | 3 | 1 | 1 | 诱导分享、生成式 AI 备案、强制与频繁索权、绝对化用语、举报与未成年人保护 |
| **合计** | **24** | **16** | **6** | **2** | 5 个方面 |

级别口径：**阻断**＝任一项不通过即不得提审；**重要**＝当版必须整改；**一般**＝可排入下一版。

## 目录结构

```text
.
├── README.md
├── checklist.xlsx                 # 主交付物（可勾选）
├── checklist.md                   # Markdown 版
├── requirements.txt
├── pytest.ini
├── scripts/
│   ├── checklist_items.py         # 唯一数据源（24 项 / 5 方面）
│   ├── build_xlsx.py              # 生成 xlsx + md，支持 --check
│   ├── verify_delivery.py         # 实测并写 AC 日志
│   └── inspect_xlsx.py            # 导出 Excel 结构
├── tests/
│   └── test_checklist.py          # 29 条断言
└── docs/checks/
    ├── ac-states.log              # AC 实测日志（20 项 PASS）
    ├── test-output.txt            # 真实 pytest 输出
    └── xlsx-structure.txt         # Excel 结构导出
```

## 怎么改成自己项目的清单

1. 改 `scripts/checklist_items.py`：`ITEMS` 增删条目，`EXPECTED_ASPECT_COUNTS` 与 `TOTAL_DECLARATION` 同步改。
2. 跑 `python scripts/build_xlsx.py` 重新生成两个交付物。
3. 跑 `pytest -q`：条目少于 20、方面缺失、三列为空、方法没有具体入口、通过标准不可判定、Excel 与数据源不一致，都会被断言拦下。

数据源自带 `validate()`：编号唯一、字段非空、方面计数与声明一致，`build_xlsx.py` 生成前会先跑它。

## 数据与保密

- 清单中的示例一律为虚构：**示例会所**、**示例企业**、掩码手机号 `138****0001`。
- 不含任何真实个人信息、真实企业信息，也不出现客户名称。
- 交付物中不含密钥、令牌或账号口令；脚本不联网。

## 统一技术约定符合性

本单交付物是**文档 + 生成/校验脚本**，不是业务后端，逐条说明：

| 约定 | 本单情况 |
| --- | --- |
| 后端 Python 3.11+ / FastAPI / SQLAlchemy / Alembic / PostgreSQL 16 / Redis | 不涉及：本单无服务端与数据库，交付物为清单文档；生成脚本用 Python 3.11+，仅依赖 openpyxl |
| 业务表统一字段（id / org_id / site_id / created_at …） | 不涉及：无业务表。清单条目本身是静态数据，存放在 `checklist_items.py` |
| 金额一律以「分」存整数 | 清单 FN-03 直接检查被查项目的金额是否以分存储（接口 amount 为整数分），本条即该约定的落地检查项 |
| 配置与密钥只从环境变量读取 | 本仓库无任何配置与密钥；脚本不读环境变量、不写凭据 |
| 不得引入向境外发送数据的第三方 SDK | 依赖只有 openpyxl 与 pytest，均为本地库，不联网、无遥测 |
| 依赖其他工单的接口时用接口桩或 mock | 本单依赖为「无」，不需要接口桩 |

## 对接点

清单本身不调用任何接口。若要把自查接进平台流水线，建议的对接点是 `scripts/checklist_items.py`：

- 每次发版在 CI 里跑 `pytest -q` 与 `python scripts/verify_delivery.py`，产出带日期的 `ac-states.log` 作为提审附件；
- 清单的「结论」列可由人工填写后，用 openpyxl 读回做发布门禁（级别为「阻断」的项若为「不通过」，则阻断发布）。

## 已知限制

1. Excel 的勾选是**单元格下拉 `☐ / ☑`**，不是 ActiveX 复选框控件。原因：跨平台（Excel / WPS / LibreOffice / 在线预览）都能用，且可被脚本读回校验；真复选框控件在非 Windows 环境常显示异常，也不便于自动核对。
2. 「统计」页用 `COUNTIFS` 公式，需在 Excel / WPS / LibreOffice 打开时计算；openpyxl 读回的是公式文本，因此脚本侧的统计核对读的是「统计」页的固定值区（由数据源现算），测试 `::test_xlsx_stats_sheet_declares_real_numbers` 同时校验固定值与公式存在。
3. 清单是流程性文档，不能替代微信平台的实际审核结论；条目依据《微信小程序平台运营规范》《个人信息保护法》《广告法》《生成式人工智能服务管理暂行办法》等，规范更新时需要同步维护 `checklist_items.py`。
4. 本仓库不含小程序代码，因此「未授权前不调用敏感接口」这类条目只能靠人工按清单用开发者工具 Network 面板核对，无法在 CI 里自动断言。
5. 未做真机截图：本单 AC 未要求截图，且清单是通用流程文档，截图会绑定某一具体项目版本。
