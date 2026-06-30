from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


ROOT = Path(r"E:\各项目分析资料\4其它\指标体系")
CATALOG_PATH = ROOT / "metric_lineage_tool" / "data" / "catalog.json"
WORKBOOK_PATH = ROOT / "outputs" / "项目分析指标体系字典_20260618.xlsx"

HEADER_FILL = "17324D"
BLUE_FILL = "2E5B88"
LINE_COLOR = "C9D3DD"
NOTE_FILL = "F4F6F8"

MODULE_FILLS = {
    "经营结果": "EAF2FB",
    "业务规模": "F9F1DF",
    "人力投入": "E8F4EC",
    "成本结构": "F9EAEA",
    "效率产出": "EEF0F8",
    "结构成长": "F2F5E8",
}


def style_cell(cell, *, fill: str | None = None, bold: bool = False, color="203040", center=False):
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(bold=bold, color=color)
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=True,
    )
    side = Side(style="thin", color=LINE_COLOR)
    cell.border = Border(left=side, right=side, top=side, bottom=side)


def find_sheet(workbook, *keywords):
    for keyword in keywords:
        if keyword in workbook.sheetnames:
            return workbook[keyword]
    for name in workbook.sheetnames:
        if all(keyword in name for keyword in keywords[:1]):
            return workbook[name]
    raise KeyError(f"Sheet not found. Available sheets: {workbook.sheetnames}")


def clear_sheet(ws):
    for merged in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged))
    for row in ws.iter_rows():
        for cell in row:
            cell.value = None
            cell.fill = PatternFill(fill_type=None)
            cell.font = Font(color="000000")
            cell.border = Border()
            cell.alignment = Alignment()


def write_overview(ws, summary):
    clear_sheet(ws)
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:J1")
    ws["A1"] = "项目分析指标体系字典"
    style_cell(ws["A1"], fill=HEADER_FILL, bold=True, color="FFFFFF", center=True)
    ws["A1"].font = Font(bold=True, color="FFFFFF", size=18)

    ws.merge_cells("A2:J2")
    ws["A2"] = f"已同步到 {summary['metricCount']} 指标版本，覆盖经营结果、业务规模、人力投入、成本结构、效率产出、结构成长六大模块。"
    style_cell(ws["A2"], fill="DCEAF6")

    top_blocks = [
        ("板块定位", "围绕项目“创收-人力-成本-利润-成长”的经营闭环，统一字段来源、分析口径和管理解释，支撑月报、方案测算、区域对比和项目复盘。"),
        ("北极星指标", "毛利润。建议同步关注一级支撑指标：创收、区域人力成本、有效人力、出勤有效人力、人力成本占比。"),
        ("经营结果主链路", "发薪人数/有效人力 -> 出勤有效人力 -> 业务规模与创收 -> 人力成本/税费 -> 毛利润。该链路用于管理总览，不等于完整诊断路径。"),
        ("结构解释维度", "一二线结构、新人占比、产品结构、高价值区间占比等，属于横向解释因素，会影响人力投入、业务规模、收入质量和人效。"),
        ("关键诊断指标", "在职覆盖率、出勤兑现率、毛利率、人力成本占比、人均创收、人均毛利润，用于出现异常时的快速下钻。"),
        ("统计粒度", "默认按月统计，可下钻到项目、区域、产品、岗位、一二线、小组、个人。"),
        ("口径原则", "优先采用已沉淀表口径；跨项目统一“创收、人力成本、有效人力、税费、新人保护”定义；缺失指标保留扩展位，不强行统一。"),
    ]

    for row_idx, (label, value) in enumerate(top_blocks, start=4):
        ws.cell(row_idx, 1, label)
        ws.cell(row_idx, 2, value)
        style_cell(ws.cell(row_idx, 1), fill=BLUE_FILL if row_idx == 4 else None, bold=row_idx == 4, color="FFFFFF" if row_idx == 4 else "203040", center=row_idx == 4)
        style_cell(ws.cell(row_idx, 2), fill=BLUE_FILL if row_idx == 4 else None, bold=row_idx == 4, color="FFFFFF" if row_idx == 4 else "203040", center=row_idx == 4)
        if row_idx > 4:
            style_cell(ws.cell(row_idx, 1), fill=NOTE_FILL)
            style_cell(ws.cell(row_idx, 2), fill=NOTE_FILL)

    rows = [
        ["一级模块", "核心问题", "代表指标", "主要来源表"],
        ["经营结果", "项目最终赚了多少钱、利润是否健康？", "创收、毛利润、毛利率、人力成本占比", "经理业绩表、区域汇总表、底稿"],
        ["业务规模", "业务盘子有多大、收入结构是否稳？", "交易额/支用金额、手续费、单量、户均、中收比", "原始业绩表、业务明细表"],
        ["人力投入", "投入了多少人、是否形成有效产能？", "发薪人数、有效人力、一二线有效人力、出勤有效人力、出勤兑现率、缺勤损耗率", "考勤表、花名册、底稿"],
        ["成本结构", "成本花在了哪里、结构是否合理？", "固定工资、绩效工资、社保公积金、人均成本、单位出勤人力成本、固浮占比", "薪资底稿、社保表、汇总报表"],
        ["效率产出", "单位人力产出如何、项目是否高效运转？", "人均创收、人均毛利润、人均单量、出勤人效、单位出勤人力成本", "业务表、考勤表、区域汇总表"],
        ["结构成长", "项目是否具备持续成长性、新人培养投入是否有效？", "创收达成率、新人数量、新人占比、保护期人数、保护绩效领取率、保护期自然达标率、管理半径", "目标表、花名册、考勤表、方案表"],
    ]

    start_row = 4
    start_col = 4
    for row_offset, row in enumerate(rows):
      for col_offset, value in enumerate(row):
            cell = ws.cell(start_row + row_offset, start_col + col_offset, value)
            if row_offset == 0:
                style_cell(cell, fill=BLUE_FILL, bold=True, color="FFFFFF", center=True)
            else:
                style_cell(cell, fill=MODULE_FILLS.get(row[0], "FFFFFF"))

    notes = [
        ("说明", "1. “经营结果主链路”用于首页总览，不建议替代专项诊断链路。"),
        ("", "2. 人力专题更适合按“发薪人数 -> 有效人力 -> 出勤有效人力 -> 出勤人效”单独下钻。"),
        ("", "3. 一二线划分、半脱产人员、新人保护期等争议口径，建议在正式报表上线前单独固化。"),
    ]
    for row_idx, (label, value) in enumerate(notes, start=13):
        ws.cell(row_idx, 1, label)
        ws.cell(row_idx, 2, value)
        style_cell(ws.cell(row_idx, 1), fill=NOTE_FILL)
        style_cell(ws.cell(row_idx, 2), fill=NOTE_FILL)

    widths = {
        "A": 16,
        "B": 72,
        "D": 14,
        "E": 28,
        "F": 38,
        "G": 34,
        "H": 34,
        "I": 14,
        "J": 14,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def write_dictionary(ws, metrics):
    clear_sheet(ws)
    headers = [
        "序号", "一级模块", "二级模块", "指标名称", "指标类型", "核心程度", "统计周期", "统计粒度",
        "指标定义", "计算口径 / 公式", "主数据来源", "建议分析维度", "管理用途 / 解释",
    ]
    for col, value in enumerate(headers, start=1):
        style_cell(ws.cell(1, col, value), fill=HEADER_FILL, bold=True, color="FFFFFF", center=True)

    for idx, metric in enumerate(metrics, start=2):
        row = [
            idx - 1,
            metric["module"],
            metric["submodule"],
            metric["metric_name"],
            metric["metric_type"],
            metric["priority"],
            metric["period"],
            metric["grain"],
            metric["definition"],
            metric["formula"],
            metric["source_tables"],
            metric["dimensions"],
            metric["notes"] or metric["owner"],
        ]
        fill = MODULE_FILLS.get(metric["module"], "FFFFFF")
        for col, value in enumerate(row, start=1):
            style_cell(ws.cell(idx, col, value), fill=fill)

    widths = [8, 12, 14, 20, 12, 12, 12, 18, 36, 36, 28, 28, 30]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = width
    ws.freeze_panes = "A2"


def write_mapping(ws, mappings):
    clear_sheet(ws)
    headers = ["序号", "主题域", "逻辑指标/字段", "优先来源表", "参考字段/表名", "现有数据字典来源", "治理信息补充", "备注"]
    for col, value in enumerate(headers, start=1):
        style_cell(ws.cell(1, col, value), fill=BLUE_FILL, bold=True, color="FFFFFF", center=True)

    for idx, item in enumerate(mappings, start=2):
        row = [
            idx - 1,
            item["metric_name"],
            item["field_id"],
            item["source_table"],
            item["source_column"],
            item["source_table"],
            item["relation_role"],
            item["note"] or item["relation_role"],
        ]
        fill = "FFFFFF" if idx % 2 == 0 else NOTE_FILL
        for col, value in enumerate(row, start=1):
            style_cell(ws.cell(idx, col, value), fill=fill)

    widths = [8, 20, 22, 26, 28, 22, 16, 24]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = width
    ws.freeze_panes = "A2"


def main():
    catalog = json.loads(CATALOG_PATH.read_text(encoding="utf-8"))
    workbook = load_workbook(WORKBOOK_PATH)

    overview_sheet = find_sheet(workbook, "指标总览")
    dictionary_sheet = find_sheet(workbook, "项目分析指标字典")
    mapping_sheet = find_sheet(workbook, "源表映射")

    write_overview(overview_sheet, catalog["summary"])
    write_dictionary(dictionary_sheet, catalog["metrics"])
    write_mapping(mapping_sheet, catalog["mappings"][:300])

    workbook.save(WORKBOOK_PATH)
    print(WORKBOOK_PATH)


if __name__ == "__main__":
    main()
