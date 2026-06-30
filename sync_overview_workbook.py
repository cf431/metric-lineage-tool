from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


WORKBOOK_PATH = Path(r"E:\各项目分析资料\4其它\指标体系\outputs\项目分析指标体系字典_20260618.xlsx")


def apply_cell_style(cell, fill=None, bold=False, color="203040", center=False):
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.font = Font(bold=bold, color=color)
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=True,
    )
    line = Side(style="thin", color="C9D3DD")
    cell.border = Border(left=line, right=line, top=line, bottom=line)


def find_sheet(workbook, keyword):
    if keyword in workbook.sheetnames:
        return workbook[keyword]
    for name in workbook.sheetnames:
        if keyword in name:
            return workbook[name]
    raise KeyError(f"Sheet not found. Available sheets: {workbook.sheetnames}")


def main():
    workbook = load_workbook(WORKBOOK_PATH)
    ws = find_sheet(workbook, "指标总览")

    header_fill = "2E5B88"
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
    end_row = start_row + len(rows) - 1
    end_col = start_col + len(rows[0]) - 1

    for row in range(start_row, end_row + 1):
        for col in range(start_col, end_col + 1):
            ws.cell(row, col).value = None

    for row_idx, row in enumerate(rows, start=start_row):
        for col_idx, value in enumerate(row, start=start_col):
            cell = ws.cell(row_idx, col_idx, value)
            if row_idx == start_row:
                apply_cell_style(cell, fill=header_fill, bold=True, color="FFFFFF", center=True)
            else:
                apply_cell_style(cell)

    fills = {
        5: "EAF2FB",
        6: "F9F1DF",
        7: "E8F4EC",
        8: "F9EAEA",
        9: "EEF0F8",
        10: "F2F5E8",
    }
    for row_idx, fill in fills.items():
        for col_idx in range(start_col, end_col + 1):
            ws.cell(row_idx, col_idx).fill = PatternFill("solid", fgColor=fill)

    workbook.save(WORKBOOK_PATH)
    print(str(WORKBOOK_PATH))


if __name__ == "__main__":
    main()
