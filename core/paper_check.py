# -*- coding: utf-8 -*-
"""纸质材料人工核查清单 + 纸质编号与电子材料对齐。

真实流程（校科协挑管部）：
  收纸质申报表/策划书 → 人工核盖章签字 → 编号 → 收电子版按编号排序
  → 查多报 → 查电话通知 → 查策划书隐私
  → Word 用 XXX 替换 / PDF、图片用白色文本框遮挡

工具自动做：
  1. 按电子材料预填「待人工核查清单」（编号 / 项目 / 负责人 / 材料类型），
     盖章、签字、日期、结论等列一律留空由人填写。
  2. 把纸质编号清单与电子材料比对，列出缺材料 / 多材料 / 重号 / 断号。
工具绝不做：替人判断盖章是否齐全、自动改纸质编号、改动任何原件。

性能约定：本模块只列文件名 + 读已有汇总表，**绝不 OCR 正文**，
生成清单应是秒级操作，不能让审核同学在第一步等几十秒。
"""
from __future__ import annotations

import os
import re
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

from . import docclass, registry as registry_mod, summary_form, textclean

CHECKLIST_COLUMNS = [
    "编号", "作品名称", "负责人", "电子材料（类型）", "电子文件",
    "申报表盖章", "申报表签字", "策划书盖章", "策划书签字",
    "指导教师签字", "日期填写", "核查结论", "核查人", "备注",
]

_HEAD_FILL = PatternFill("solid", fgColor="4472C4")
_TODO_FILL = PatternFill("solid", fgColor="FFF9C4")
_WARN_FILL = PatternFill("solid", fgColor="FECACA")
_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_WIDTHS = [10, 30, 12, 20, 34, 13, 13, 13, 13, 14, 12, 13, 12, 30]


def _number_of(path):
    """编号取父目录优先（整理后是 001_项目名/申报表.pdf），其次文件名。"""
    for s in (os.path.basename(os.path.dirname(path)), os.path.basename(path)):
        matched = re.match(r"^0*(\d{1,6})", textclean.clean_display(s))
        if matched:
            return str(int(matched.group(1)))
    return ""


def normalize_numbers(raw):
    """解析用户粘贴的纸质编号清单。

    支持逗号/顿号/分号/空格/换行分隔，支持 `001-013` 连续区间，
    支持 `003_项目名` 这类带后缀的粘贴内容。
    """
    if raw is None:
        return []
    if isinstance(raw, (list, tuple)):
        parts = [str(x) for x in raw]
    else:
        parts = re.split(r"[,，;；、\s\r\n]+", str(raw))
    out = []
    for part in parts:
        part = textclean.clean_display(part).strip()
        if not part:
            continue
        rng = re.fullmatch(r"0*(\d{1,6})\s*[-—~～]\s*0*(\d{1,6})", part)
        if rng:
            a, b = int(rng.group(1)), int(rng.group(2))
            if 0 <= b - a <= 500:
                out.extend(str(n) for n in range(a, b + 1))
                continue
        matched = re.match(r"^0*(\d{1,6})", part)
        if matched:
            out.append(str(int(matched.group(1))))
    return list(dict.fromkeys(out))


def _light_kind(path):
    """清单里的材料类型只作辅助：按文件名粗判，不读正文（避免 OCR）。"""
    try:
        return docclass.analyze(path, "")["kind"]
    except Exception:
        return "其他"


def electronic_items(folder, output_root=None, reg=None):
    """列出全部受支持的电子材料（只读、不 OCR、不改动）。"""
    reg = reg or registry_mod.build(folder, output_root)
    items = []
    for path in reg.supported:
        parent = os.path.basename(os.path.dirname(path))
        project = re.sub(r"^\d{1,6}[_\-\s]*", "", parent).strip()
        if not project or project == os.path.basename(folder):
            project = os.path.splitext(os.path.basename(path))[0]
        items.append({
            "编号": _number_of(path),
            "项目": textclean.clean_display(project),
            "类型": _light_kind(path),
            "文件": os.path.basename(path),
            "相对路径": os.path.relpath(path, folder),
        })
    items.sort(key=lambda x: (int(x["编号"]) if x["编号"].isdigit() else 10 ** 9,
                              x["相对路径"]))
    return items


def _head_index(folder, output_root=None):
    """从已有汇总表取负责人，返回 (项目名索引, 按行序列表)。

    整理后目录名有时不是标准项目名（如 `PPT_示例负责人`），按项目名匹配会落空；
    汇总表行序通常与纸质编号一致，故保留一份按序号兜底。读不到就留空，
    绝不猜一个人名填进去。
    """
    idx, ordered = {}, []
    for path in summary_form.find_all_summaries(folder, output_root):
        try:
            rows = summary_form.read_summary_rows(path)
        except Exception:
            continue
        for row in rows:
            key = textclean.compare_key(row.get("project", ""))
            if key and row.get("head"):
                idx[key] = row["head"]
            ordered.append(row.get("head", ""))
    return idx, ordered


def _style_sheet(ws, widths, n_rows):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = _HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER
    for row in ws.iter_rows(min_row=2, max_row=max(2, n_rows + 1)):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = _BORDER
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = width
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 28


def build_checklist(folder, output_root=None, out_path=None, reg=None):
    """生成待人工核查的 Excel 清单。核查列全留空，程序不臆造结论。

    返回 {path, rows, projects, missing_number}。
    """
    if not out_path:
        raise ValueError("缺少输出路径")
    reg = reg or registry_mod.build(folder, output_root)
    items = electronic_items(folder, output_root, reg)
    heads, ordered = _head_index(folder, output_root)

    groups = {}
    no_number = []
    for item in items:
        if not item["编号"]:
            no_number.append(item)
            continue
        group = groups.setdefault(item["编号"], {"项目": "", "类型": set(), "文件": []})
        if len(item["项目"]) > len(group["项目"]):
            group["项目"] = item["项目"]
        group["类型"].add(item["类型"])
        group["文件"].append(item["文件"])

    wb = Workbook()
    ws = wb.active
    ws.title = "纸质核查清单"
    ws.append(CHECKLIST_COLUMNS)

    n_rows = 0
    for num in sorted(groups, key=lambda n: int(n)):
        group = groups[num]
        head = heads.get(textclean.compare_key(group["项目"]), "")
        if not head and num.isdigit() and 0 < int(num) <= len(ordered):
            head = ordered[int(num) - 1]
        ws.append([num, group["项目"], head, "、".join(sorted(group["类型"])),
                   "\n".join(group["文件"]), "", "", "", "", "", "", "", "", ""])
        n_rows += 1
    for item in no_number:
        ws.append(["（缺编号）", item["项目"], "", item["类型"], item["文件"],
                   "", "", "", "", "", "", "", "", "电子材料无编号，请先核对纸质编号"])
        n_rows += 1

    _style_sheet(ws, _WIDTHS, n_rows)
    # 待人工填写的列标黄，并给「齐全/缺失/待补」下拉，减少手打错字
    if n_rows:
        for row in ws.iter_rows(min_row=2, max_row=n_rows + 1, min_col=6, max_col=11):
            for cell in row:
                cell.fill = _TODO_FILL
        dv = DataValidation(type="list", formula1='"齐全,缺失,待补"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add("F2:K%d" % (n_rows + 1))
        dv2 = DataValidation(type="list", formula1='"通过,退回补正,待定"', allow_blank=True)
        ws.add_data_validation(dv2)
        dv2.add("L2:L%d" % (n_rows + 1))
        for row in ws.iter_rows(min_row=2, max_row=n_rows + 1):
            if str(row[0].value).startswith("（缺编号）"):
                row[0].fill = _WARN_FILL
                row[13].fill = _WARN_FILL

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return {"path": out_path, "rows": n_rows, "projects": len(groups),
            "missing_number": len(no_number)}


def compare_numbers(folder, output_root=None, paper_numbers=None, paper_file=None,
                    out_path=None, reg=None):
    """纸质编号清单 vs 电子材料目录，只报差异，不自动改名/删文件。"""
    paper = normalize_numbers(paper_numbers)
    if paper_file and os.path.isfile(paper_file):
        from openpyxl import load_workbook
        wb = load_workbook(paper_file, data_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                if row and row[0] is not None:
                    paper.extend(normalize_numbers(str(row[0])))
        wb.close()
    paper = list(dict.fromkeys(paper))
    if not paper:
        raise ValueError("请填写纸质编号清单（如 001,002,003 或 001-013），"
                         "或给一个第一列为编号的 Excel 路径")

    items = electronic_items(folder, output_root, reg)
    by_num = defaultdict(list)
    for item in items:
        if item["编号"]:
            by_num[item["编号"]].append(item)

    paper_set, elec_set = set(paper), set(by_num)
    missing = [n for n in paper if n not in elec_set]                 # 纸质有、电子无
    extra = sorted((n for n in elec_set if n not in paper_set), key=int)  # 电子有、纸质无
    duplicate = []
    for num in sorted(elec_set, key=int):
        projects = {it["项目"] for it in by_num[num] if it["项目"]}
        if len(projects) > 1:
            duplicate.append({"编号": num, "项目": sorted(projects)})
    nums = sorted(int(n) for n in paper_set)
    gaps = [str(x) for x in range(nums[0], nums[-1] + 1)
            if str(x) not in paper_set] if nums else []
    no_number = [it["文件"] for it in items if not it["编号"]]

    result = {
        "纸质编号数": len(paper), "电子编号数": len(elec_set),
        "缺失电子材料": missing, "多余电子材料": extra,
        "重号": duplicate, "断号": gaps, "无编号材料": no_number,
    }

    if out_path:
        wb = Workbook()
        ws = wb.active
        ws.title = "编号对照"
        ws.append(["类别", "编号", "说明", "涉及文件"])
        for num in missing:
            ws.append(["纸质有·电子缺", num, "该编号的纸质材料已收，但未找到电子版", ""])
        for num in extra:
            ws.append(["电子有·纸质无", num, "电子材料存在，纸质编号清单里没有",
                       "\n".join(it["文件"] for it in by_num[num])])
        for item in duplicate:
            ws.append(["重号", item["编号"], "一个编号对应多个项目：" + " / ".join(item["项目"]), ""])
        for num in gaps:
            ws.append(["断号", num, "纸质编号区间内缺少该号", ""])
        for fn in no_number:
            ws.append(["无编号", "", "电子材料文件名/父目录都没有编号", fn])
        if ws.max_row == 1:
            ws.append(["一致", "", "纸质与电子编号未发现差异", ""])
        _style_sheet(ws, [16, 12, 46, 40], ws.max_row - 1)
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        wb.save(out_path)
        result["path"] = out_path
    return result
