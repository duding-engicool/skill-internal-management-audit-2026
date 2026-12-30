#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""内部审核报告 Word（.docx）生成器——带完整表格边框的表单式报告。

用法：
  python build_report_docx.py --input info.json --out 内部审核报告_20261228.docx

依赖：python-docx（pip install python-docx）。缺失字段自动写「[待补]」，不预设企业信息。

info.json 字段（均可选）：
  doc_no / serial_no            文件编号、序号
  audit_date                    审核日期（区间可直接写「2026-12-28 至 2026-12-29」）
  audited_depts                 被审核部门
  leader / members              审核组长、成员
  purpose                       审核目的（1、2、3… 分行）
  scope                         审核范围
  criteria                      [列表] 审核依据，逐条输出 ①②③
  nc_total / nc_serious / nc_general
  nc_distribution               不符合项分布说明（可省略，按 nc_list 自动统计生成）
  nc_list                       [ {"no","fact","clause","level","dept","due"} ]
  system_eval                   [列表] 体系运行评价段落
  conclusion                    审核结论（可多段，用 \\n 分隔）
  corrective_requirements       纠正措施要求
  distribution                  报告分发对象
  observations                  [列表] 观察项
  improvements                  [列表] 改进建议（建议含验收标准）
  reward / approval / remark    奖惩建议、批准意见、备注（默认留空供手填）
  prepared_by / prepared_date / reviewed_by / reviewed_date / approved_by / approved_date
"""
import argparse
import json

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

TODO = "[待补]"
GRID_COLS = 12            # 主表 12 等分列（每列 17.0/12 cm），按需合并
PAGE_W = 17.0             # 可用正文宽度（A4 21cm - 左右各 2cm）
FONT = "宋体"


# ---------- 基础工具 ----------
def g(d, key, default=TODO):
    v = d.get(key)
    if v in (None, "", [], {}):
        return default
    return v


def set_run(run, size=10.5, bold=False, name=FONT):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)


def para(container, text="", size=10.5, bold=False, align=None,
         space_before=0, space_after=0, line=1.3, first_line_indent=None):
    p = container.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if first_line_indent is not None:
        pf.first_line_indent = Cm(first_line_indent)
    if text:
        set_run(p.add_run(text), size=size, bold=bold)
    return p


def cell_text(cell, text, size=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
              valign=WD_ALIGN_VERTICAL.CENTER, line=1.3):
    """写入单元格：支持 \\n 分段，首段复用已有空段落，避免多余空行。"""
    cell.vertical_alignment = valign
    lines = str(text).split("\n")
    p = cell.paragraphs[0]
    p.text = ""
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = line
    set_run(p.add_run(lines[0]), size=size, bold=bold)
    for ln in lines[1:]:
        p2 = cell.add_paragraph()
        p2.alignment = align
        p2.paragraph_format.space_before = Pt(1)
        p2.paragraph_format.space_after = Pt(1)
        p2.paragraph_format.line_spacing = line
        set_run(p2.add_run(ln), size=size, bold=bold)


def set_table_borders(table, outer_sz=12, inner_sz=4):
    """外框加粗、内框细线，构成表单边框要素。sz 单位为 1/8 磅。"""
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge, sz in (("top", outer_sz), ("left", outer_sz),
                     ("bottom", outer_sz), ("right", outer_sz),
                     ("insideH", inner_sz), ("insideV", inner_sz)):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)


def set_cell_margins(table, left=0.12, right=0.12, top=0.04, bottom=0.04):
    tblPr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for edge, w in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement("w:%s" % edge)
        el.set(qn("w:w"), str(int(w * 567)))   # cm -> twips
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def shade(cell, fill="F2F2F2"):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def fix_widths(table, widths_cm):
    """固定列宽（总宽受页面宽度约束），并禁用自动调整。"""
    table.autofit = False
    tblPr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for row in table.rows:
        for idx, w in enumerate(widths_cm):
            if idx < len(row.cells):
                row.cells[idx].width = Cm(w)
    for idx, w in enumerate(widths_cm):
        table.columns[idx].width = Cm(w)


def row_height(row, cm):
    trPr = row._tr.get_or_add_trPr()
    tr = OxmlElement("w:trHeight")
    tr.set(qn("w:val"), str(int(cm * 567)))
    tr.set(qn("w:hRule"), "atLeast")
    trPr.append(tr)


def no_split(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:cantSplit")
    trPr.append(el)


def merged(table, r, c1, c2):
    """合并第 r 行 c1..c2 列（含端点）并返回单元格。"""
    cell = table.cell(r, c1)
    if c2 > c1:
        cell = cell.merge(table.cell(r, c2))
    return cell


def apply_merged_widths(table, col_w_cm):
    """合并后按 gridSpan 重算每个单元格宽度，避免合并单元格被压窄。"""
    for row in table.rows:
        for c in range(len(table.columns)):
            cell = table.cell(row._index, c)
            tcPr = cell._tc.tcPr
            span = 1
            if tcPr is not None:
                gs = tcPr.find(qn("w:gridSpan"))
                if gs is not None:
                    span = int(gs.get(qn("w:val")))
            cell.width = Cm(col_w_cm * span)


def fmt_criteria(items):
    marks = "①②③④⑤⑥⑦⑧⑨"
    out = []
    for i, it in enumerate(items):
        mark = marks[i] if i < len(marks) else "(%d)" % (i + 1)
        out.append("%s %s" % (mark, it))
    return out


# ---------- 主流程 ----------
def build(info, out_path):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.0)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)

    # 标题
    para(doc, "内部质量管理体系内审报告", size=20, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=10, line=1.2)

    # 编号 / 序号 行（右对齐序号）
    head = doc.add_paragraph()
    head.paragraph_format.space_before = Pt(0)
    head.paragraph_format.space_after = Pt(4)
    head.paragraph_format.line_spacing = 1.0
    head.paragraph_format.tab_stops.add_tab_stop(Cm(PAGE_W), WD_TAB_ALIGNMENT.RIGHT)
    set_run(head.add_run("编号：%s" % g(info, "doc_no", "**—**—8.2.2—05")), size=11, bold=True)
    set_run(head.add_run("\t序号：%s" % g(info, "serial_no", "01")), size=11, bold=True)

    nc_list = info.get("nc_list") or []
    total = info.get("nc_total")
    serious = info.get("nc_serious")
    general = info.get("nc_general")
    if total is None:
        total = len(nc_list) if nc_list else TODO
    if serious is None:
        serious = sum(1 for n in nc_list if "严重" in str(n.get("level", ""))) if nc_list else TODO
    if general is None:
        general = sum(1 for n in nc_list if "一般" in str(n.get("level", ""))) if nc_list else TODO

    depts = g(info, "audited_depts", "本公司内部与产品质量有关的所有部门")
    members = g(info, "members")

    rows = [
        "header", "team", "purpose", "scope", "criteria",
        "summary_head", "summary1", "summary2", "summary3", "nc_table",
        "obs_imp", "reward", "approval", "remark", "sign",
    ]
    table = doc.add_table(rows=len(rows), cols=GRID_COLS)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(table)
    set_cell_margins(table)
    fix_widths(table, [PAGE_W / GRID_COLS] * GRID_COLS)

    # 行0：审核日期 | 年 月 日 | 被审核部门 | 部门
    c = merged(table, 0, 0, 2)
    cell_text(c, "审核日期", align=WD_ALIGN_PARAGRAPH.CENTER)
    c = merged(table, 0, 3, 5)
    cell_text(c, g(info, "audit_date", "　　　年　　月　　日"), align=WD_ALIGN_PARAGRAPH.CENTER)
    c = merged(table, 0, 6, 8)
    cell_text(c, "被审核部门", align=WD_ALIGN_PARAGRAPH.CENTER)
    c = merged(table, 0, 9, 11)
    cell_text(c, depts, align=WD_ALIGN_PARAGRAPH.CENTER)

    # 行1：审核组组成
    c = merged(table, 1, 0, 11)
    cell_text(c, "审核组组成：组长：%s　　成员：%s" % (g(info, "leader"), members))

    # 行2：审核目的
    c = merged(table, 2, 0, 11)
    cell_text(c, "审核目的：\n%s" % g(info, "purpose"), valign=WD_ALIGN_VERTICAL.TOP)

    # 行3：审核范围
    c = merged(table, 3, 0, 11)
    cell_text(c, "审核范围：\n%s" % g(info, "scope"), valign=WD_ALIGN_VERTICAL.TOP)

    # 行4：审核依据
    c = merged(table, 4, 0, 11)
    crit = info.get("criteria") or []
    crit_txt = "\n".join(fmt_criteria(crit)) if crit else TODO
    cell_text(c, "审核依据：\n%s" % crit_txt, valign=WD_ALIGN_VERTICAL.TOP)

    # 行5：综述标题
    c = merged(table, 5, 0, 11)
    cell_text(c, "质量体系内部审核综述", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    shade(c, "F2F2F2")

    # 行6：一、不合格数量、分布、性质
    dist = g(info, "nc_distribution")
    if dist == TODO and nc_list:
        parts = []
        for n in nc_list:
            parts.append("%s（%s，%s）" % (n.get("clause", TODO), n.get("dept", TODO), n.get("level", TODO)))
        dist = "分布：" + "；".join(parts) + "。"
    c = merged(table, 6, 0, 11)
    cell_text(c, "一、不合格数量、分布、性质统计分析情况\n"
                 "本次内审共发现 %s 个不合格项，其中：一般 %s 个，严重 %s 个。%s"
              % (total, general, serious, "" if dist == TODO else "\n" + dist),
              valign=WD_ALIGN_VERTICAL.TOP)

    # 行7：二、运行状况评价
    evals = info.get("system_eval") or []
    ev_txt = "\n".join(evals) if evals else TODO
    c = merged(table, 7, 0, 11)
    cell_text(c, "二、质量管理体系运行状况评价\n结论：\n%s" % ev_txt, valign=WD_ALIGN_VERTICAL.TOP)

    # 行8：三、纠正措施要求及分发
    corr = g(info, "corrective_requirements")
    distrib = g(info, "distribution")
    c = merged(table, 8, 0, 11)
    cell_text(c, "三、纠正措施要求及审核报告分发对象\n"
                 "纠正措施要求：\n%s\n报告分发对象：\n%s" % (corr, distrib),
              valign=WD_ALIGN_VERTICAL.TOP)

    # 行9：四、不符合项明细（嵌套表）
    c = merged(table, 9, 0, 11)
    cell_text(c, "四、不符合项明细", bold=True, valign=WD_ALIGN_VERTICAL.TOP)
    sub_w = [1.3, 2.4, 5.4, 1.6, 1.3, 2.1, 2.3]
    sub = c.add_table(rows=1 + max(len(nc_list), 1), cols=len(sub_w))
    set_table_borders(sub, outer_sz=6, inner_sz=4)
    set_cell_margins(sub)
    fix_widths(sub, sub_w)
    heads = ["序号", "不符合项编号", "不符合事实摘要", "条款号", "分级", "责任部门", "计划完成"]
    for i, h in enumerate(heads):
        cell_text(sub.cell(0, i), h, size=9, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        shade(sub.cell(0, i), "F7F7F7")
    if nc_list:
        for r, n in enumerate(nc_list, 1):
            vals = [str(r), g(n, "no"), g(n, "fact"), g(n, "clause"),
                    g(n, "level"), g(n, "dept"), g(n, "due")]
            for i, v in enumerate(vals):
                align = WD_ALIGN_PARAGRAPH.CENTER if i in (0, 3, 4, 6) else WD_ALIGN_PARAGRAPH.LEFT
                cell_text(sub.cell(r, i), v, size=9, align=align, line=1.2)
    else:
        for i in range(len(sub_w)):
            cell_text(sub.cell(1, i), TODO, size=9, align=WD_ALIGN_PARAGRAPH.CENTER)

    # 行10：五、观察项与改进建议
    obs = info.get("observations") or []
    imps = info.get("improvements") or []
    obs_txt = "\n".join("%d）%s" % (i, x) for i, x in enumerate(obs, 1)) if obs else "本次审核未开具观察项。"
    imp_txt = "\n".join("%s" % x for x in imps) if imps else TODO
    c = merged(table, 10, 0, 11)
    cell_text(c, "五、观察项与改进建议\n观察项：\n%s\n改进建议（含验收标准）：\n%s" % (obs_txt, imp_txt),
              valign=WD_ALIGN_VERTICAL.TOP)

    # 行11-13：奖惩建议 / 批准意见 / 备注
    for r, (label, key) in enumerate([("奖惩建议", "reward"), ("批准意见", "approval"), ("备注", "remark")], 11):
        lc = merged(table, r, 0, 2)
        cell_text(lc, label, align=WD_ALIGN_PARAGRAPH.CENTER)
        vc = merged(table, r, 3, 11)
        cell_text(vc, info.get(key, "") or "", valign=WD_ALIGN_VERTICAL.TOP)
        row_height(table.rows[r], 1.2 if key != "remark" else 1.5)

    # 行14：编制 / 审核 / 批准
    sig = [
        ("编制：%s" % g(info, "prepared_by"), "日期：%s" % g(info, "prepared_date")),
        ("审核：%s" % g(info, "reviewed_by"), "日期：%s" % g(info, "reviewed_date")),
        ("批准：%s" % g(info, "approved_by"), "日期：%s" % g(info, "approved_date")),
    ]
    for k, (c1, c2) in enumerate(sig):
        cell = merged(table, 14, k * 4, k * 4 + 3)
        cell_text(cell, "%s　　%s" % (c1, c2), size=10)
    row_height(table.rows[14], 1.4)

    for r in range(len(rows)):
        no_split(table.rows[r])

    apply_merged_widths(table, PAGE_W / GRID_COLS)

    doc.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser(description="内部审核报告 Word 生成器（表单边框版）")
    ap.add_argument("--input", required=True, help="信息 JSON 文件路径")
    ap.add_argument("--out", required=True, help="输出 .docx 路径")
    args = ap.parse_args()
    with open(args.input, encoding="utf-8") as f:
        info = json.load(f)
    path = build(info, args.out)
    print("已生成：%s" % path)


if __name__ == "__main__":
    main()
