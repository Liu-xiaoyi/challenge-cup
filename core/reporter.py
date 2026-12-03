# -*- coding: utf-8 -*-
"""把查重结果导出成 Excel 报告，方便直接照着打电话。"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def export_dedup(duplicated, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "多报名单"

    headers = ["序号", "姓名", "电话", "报名项目数", "涉及材料", "通知状态", "备注"]
    ws.append(headers)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="4472C4")

    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for i, (label, info) in enumerate(duplicated.items(), start=1):
        ws.append([
            i,
            info["姓名"],
            info["电话"],
            info["项目数"],
            "\n".join(info["涉及文件"]),
            "未通知",
            "",
        ])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = border

    widths = [6, 14, 20, 12, 40, 12, 18]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = w
    ws.freeze_panes = "A2"

    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path
