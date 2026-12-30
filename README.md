# 管理体系内部审核技能（ISO 9001:2026 版）

四阶段交互式内部审核助手：审核方案 → 实施计划 → 部门检查表 → 审核报告，一问一答引导，输出可直接打印的 txt+md 文档。
审核准则为 **ISO 9001:2026**（原技能为 GB/T 19001—2016 / ISO 9001:2015），并已剔除 IATF 16949 相关内容。

## 主要变化（相对上游 @engicool/internal-management-audit v1.2.0）

| 项目 | 上游版本 | 本版本 |
|------|----------|--------|
| 管理体系标准原文 | GB/T 19001—2016（109 条可检索） | ISO 9001:2026 中文版（145 条） |
| 汽车行业标准 | IATF 16949:2016（176 条，含补充要求） | 已剔除，技能不再覆盖 IATF |
| 审核指南 | GB/T 19011-2021（92 条） | 保留，92 条 |
| 版本差异对照 | 无 | 新增 2016→2026 条款差异表（SKILL.md 第 ⑩ 节） |
| 检查要点库 | 含 IATF 补充章节 | 按 2026 条款重构，增列气候变化、机遇措施、审核方案、测量追溯性检查点 |
| 来源可靠性 | 页码可溯源 | ISO 9001:2026 原文无页码标记，检索结果如实标注"无法提供页码溯源" |

## 目录结构

```
internal-management-audit-2026/
├── SKILL.md                          # 技能主文档：铁律、四阶段流程、版本差异对照、TRACE 自评
├── README.md                         # 本文件
├── _meta.json                        # 元信息
├── scripts/
│   ├── build_report.py               # 按阶段生成 txt+md 文档
│   ├── build_report_docx.py          # 生成表单边框版 .docx 审核报告（需 python-docx）
│   └── clause_lookup.py              # 条款原文检索闸门（防幻觉）
└── references/
    ├── internal_audit_phases.md      # 四阶段完整交互式提示词（提问清单+交付物结构）
    ├── audit_checklist.md            # ISO 9001:2026 检查要点库
    ├── nc_classification.md          # 不符合项分级与描述规范
    ├── report_form_spec.md           # 审核报告 Word 表单版式规范
    └── 01-标准原文/
        ├── ISO_9001-2026_质量管理体系要求.md     # 145 条
        ├── GBT_19011-2021_管理体系审核指南.md    # 92 条
        └── _sources.json                          # 来源与可靠性登记
```

## 快速开始

```bash
# 列出内置标准与条款数量
python scripts/clause_lookup.py --sources

# 取条款原文（引用前必须先查）
python scripts/clause_lookup.py --clause 9.2.2
python scripts/clause_lookup.py --clause 7.1.5.2
python scripts/clause_lookup.py --clause 6.1.3

# 列出全部可检索条款号
python scripts/clause_lookup.py --list

# 生成阶段文档（--input 为信息 JSON 文件，不是 md）
python scripts/build_report.py --stage scheme    --input info.json --out-dir ./out
python scripts/build_report.py --stage plan      --input info.json --out-dir ./out
python scripts/build_report.py --stage checklist --input info.json --out-dir ./out
python scripts/build_report.py --stage report    --input info.json --out-dir ./out

# 生成表单边框版 Word 报告（推荐交付方式）
python scripts/build_report_docx.py --input info.json --out 内部审核报告_20261228.docx
```

各阶段 `info.json` 主要字段（缺失自动标「待补充」）：

| 阶段 | 主要字段 |
|------|----------|
| scheme | `standard` / `criteria`、`scope`、`purpose`、`audit_team`（列表）、`plan_period`、`focus` |
| plan | `audit_date`、`audit_team`、`departments`（名称列表或含 `name`/`time` 的对象列表）、`open_meeting`/`close_meeting` |
| checklist | `audit_date`、`criteria`、`departments`：**对象列表**，每项含 `name`、`responsibilities`、`core_processes`、`special_requirements`、`criteria`、`items`（每项含 `clause`/`question`/`method`） |
| report | `audit_date`、`criteria`、`scope`、`audit_team`、`nc_list`（每项含 `no`/`clause`/`level`/`description`）、`observations`、`conclusion`、`improvements` |

`checklist` 阶段的 `departments` 必须是对象列表；若传入纯字符串列表，脚本会报 `AttributeError`。

`build_report.py` 与 `clause_lookup.py` 仅依赖 Python 3 标准库；`build_report_docx.py` 依赖 `python-docx`（`pip install python-docx`）及中文字体宋体。

## 报告表单版式（v1.1.0 新增）

阶段4 报告默认交付 .docx 表单版：A4 纵向、可用宽 17.0 cm、单表承载全部内容、外框 1.5 pt 内框 0.5 pt，
行结构为「审核日期/被审核部门 → 审核组组成 → 审核目的 → 审核范围 → 审核依据 → 质量体系内部审核综述 →
一 不合格数量分布性质 → 二 运行状况评价 → 三 纠正措施要求及分发对象 → 四 不符合项明细（嵌套表）→
五 观察项与改进建议 → 奖惩建议 / 批准意见 / 备注 → 编制/审核/批准签署栏」。
版面参数、列宽、占位规则的完整定义见 `references/report_form_spec.md`。

## 注意事项

1. **条款引用必须先查原文。** 条款不存在时脚本退出码为 1，此时停止判定，不得凭记忆补充内容。
2. **不得跨版本套用条款。** 2026 版无 `10.3`（持续改进在 `10.1`），`6.1` 拆为 `6.1.1`/`6.1.2`/`6.1.3`；
   审 2016 版体系文件时若发现引用 `10.3`，应作为转版差距记录，而不是按 2026 版条款判为符合。
3. **不覆盖 IATF 16949、行业补充要求与顾客特殊要求（CSR）。** 需要时请用户提供原文放入
   `references/01-标准原文/` 并登记 `_sources.json`，否则只能标注「待企业补充」。
4. **页码溯源受限。** ISO 9001:2026 原文来自用户提供的 Markdown 文档，无页码标记，
   作为正式审核报告依据时须回正式出版文本核对。第 4–10 章为完整正文；附录 A 个别段落为概述性转写
   （如 `A.4.1` 含「（此段续及质量管理体系有效性等内容。）」占位标记），附录内容不宜作为判定依据。
   该文档另有少量术语保留英文（如 `validity`、`status`、`alignment`），属源文档特征，技能未改动原文。
5. **判定与签字归企业。** 技能只提供依据与文档框架，严重/一般/观察项的最终判定、批准与签发由企业人员完成。
6. 受控质量文件的单位名称、文件编号、签署人、日期、工序/车间等字段一律留 `[待补]`，不预设企业信息。
