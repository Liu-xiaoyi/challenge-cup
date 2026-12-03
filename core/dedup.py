# -*- coding: utf-8 -*-
"""多报查重：找出同一个人在多少个不同项目里出现，并汇总电话用于通知。

核心逻辑（针对真实材料结构优化）：
- 汇总表每行 = 一个项目。优先从汇总表读，一行一个项目，最可靠。
- 没有汇总表时，退化为从申报表读：按项目编号归并，申报表+策划书算同一个项目。
- 判定主键：姓名（比对时用归一化键，原文保留）。同一个姓名出现在不同项目 = 多报。
- 结构识别统一走 tablemap；读取统一走 registry；清洗统一走 textclean。

2026-12-02：新增 check_ex()，把「退化读申报表 / 读 0 行 / 低置信度 /
未纳入处理的格式」明确回传给人，不再静默给出 0 项目 0 多报。
"""
from __future__ import annotations

import os
import re
from collections import defaultdict

from . import docclass, extractor, registry as registry_mod, tablemap, textclean
from .config import load_config

# 兼容旧调用名
_infer_columns_no_header = tablemap.infer_legacy
infer_columns = tablemap.infer_columns


def _read_summary(folder, progress=None, output_root=None, reg=None, meta=None):
    """读取汇总表，返回 [{项目, 人员:[(姓名,电话,角色)], ...}]。"""
    from openpyxl import load_workbook

    reg = reg or registry_mod.build(folder, output_root)
    rows = []
    found = []
    for path in reg.excel:
        if not reg.is_summary(path):
            continue
        found.append(os.path.basename(path))
        if progress:
            progress("读取汇总表：" + os.path.basename(path))
        try:
            wb = load_workbook(path, data_only=True)
        except Exception as e:
            if meta is not None:
                meta["warnings"].append("汇总表打不开：%s（%s）" % (os.path.basename(path), e))
            continue
        for ws in wb.worksheets:
            layout = tablemap.detect(ws)
            if layout["mode"] == "none":
                if meta is not None:
                    meta["warnings"].append(
                        "%s / %s：表头与列内容都不识别，本工作表未读取" % (os.path.basename(path), ws.title))
                continue
            part, reasons = tablemap.read_rows(ws, layout)
            if meta is not None:
                for reason in reasons:
                    if "推断" in reason or "不识别" in reason:
                        meta["warnings"].append("%s / %s：%s" % (os.path.basename(path), ws.title, reason))
                meta["layouts"].append({"文件": os.path.basename(path), "工作表": ws.title,
                                        "模式": layout["mode"], "置信度": layout["confidence"]})
            for item in part:
                people = []
                if item["head"]:
                    people.append((item["head"], item["phone"], "负责人"))
                for member in item["members"]:
                    people.append((member, "", "队员"))
                rows.append({
                    "项目": item["project"], "人员": people,
                    "学院": item["college"], "老师": item["teacher"],
                    "来源": os.path.basename(path),
                })
        try:
            wb.close()
        except Exception:
            pass
    if meta is not None:
        meta["summary_files"] = found
        meta["summary_found"] = bool(found)
    return rows


def _project_key(filename):
    """从文件名提取项目编号，如 001_xxx_申报表.docx -> 001。"""
    matched = re.match(r"^(\d+)", os.path.basename(filename))
    return matched.group(1) if matched else None


def _people_from_form(path):
    """从申报表的表格里逐行读 (姓名, 电话)。"""
    from docx import Document
    out = []
    try:
        doc = Document(path)
    except Exception:
        return out
    for table in doc.tables:
        rows = [[textclean.clean_display(c.text) for c in row.cells] for row in table.rows]
        for ri, row in enumerate(rows):
            if "姓名" in row and any("学号" in c for c in row):
                ni = row.index("姓名")
                pi = next((i for i, c in enumerate(row) if "电话" in c), None)
                for r in rows[ri + 1:]:
                    if ni >= len(r):
                        continue
                    name = r[ni].strip()
                    if not textclean.is_person(name, strict=True):
                        continue
                    raw = r[pi] if pi is not None and pi < len(r) else ""
                    out.append((name, textclean.norm_phone(raw)))
                break
        for row in rows:
            for i, cell in enumerate(row):
                if cell in ("团队负责人", "项目负责人", "负责人") and i + 1 < len(row):
                    for part in textclean.split_people(row[i + 1], strict=True):
                        out.append((part, ""))
    return out


def _read_from_files(folder, progress=None, output_root=None, reg=None):
    """无汇总表时：从申报表读，按项目编号归并。"""
    cfg = load_config()
    reg = reg or registry_mod.build(folder, output_root)
    projects = defaultdict(lambda: {"项目": "", "人员": [], "来源": "", "keys": set()})
    for i, path in enumerate(reg.supported):
        if progress:
            progress("识别 %d/%d：%s" % (i + 1, len(reg.supported), os.path.basename(path)))
        try:
            item = reg.analyze(path)
        except Exception:
            continue
        if item["kind"] not in ("申报表", "策划书", "报告书"):
            continue
        text = item["text"]
        key = docclass.project_key(path, text)
        info = extractor.find_contacts(text, cfg)
        proj = projects[key]
        proj["项目"] = (proj["项目"] or docclass.project_name(text)
                        or textclean.clean_display(os.path.splitext(os.path.basename(path))[0]))
        proj["来源"] = proj["来源"] or os.path.basename(path)
        seen = {textclean.norm_name(n) for n, _, _ in proj["人员"]}
        for name, phone in _people_from_form(path):
            if textclean.norm_name(name) not in seen:
                seen.add(textclean.norm_name(name))
                proj["人员"].append((name, phone, "成员"))
        for name in info["姓名"]:
            if textclean.norm_name(name) in seen:
                continue
            seen.add(textclean.norm_name(name))
            phone = info["电话"][0] if info["电话"] else ""
            proj["人员"].append((name, phone, "成员"))
    return list(projects.values())


def _build_phone_map(folder, progress=None, output_root=None, reg=None):
    """从申报表的表格里建立 姓名->电话 映射，用于给多报名单补电话。"""
    from docx import Document
    reg = reg or registry_mod.build(folder, output_root)
    phone_map = defaultdict(set)
    for path in reg.supported:
        if os.path.splitext(path)[1].lower() != ".docx" or not reg.is_form(path):
            continue
        try:
            doc = Document(path)
        except Exception:
            continue
        for table in doc.tables:
            for row in table.rows:
                cells = [textclean.clean_display(c.text) for c in row.cells]
                if "姓名" in cells and any("电话" in c for c in cells):
                    name_idx = cells.index("姓名")
                    phone_idx = next(i for i, c in enumerate(cells) if "电话" in c)
                    for r in table.rows:
                        rc = [textclean.clean_display(c.text) for c in r.cells]
                        if len(rc) > max(name_idx, phone_idx):
                            name = rc[name_idx]
                            phone = textclean.norm_phone(rc[phone_idx])
                            if phone and textclean.is_person(name, strict=True):
                                phone_map[name].add(phone)
                    break
    if progress:
        progress("从申报表补录了 %d 个人的电话" % len(phone_map))
    return phone_map


def _duplicates(projects, phone_map):
    person_projects = defaultdict(list)
    phone_of = defaultdict(set)
    for proj in projects:
        for name, phone, role in proj["人员"]:
            if not name:
                continue
            person_projects[textclean.norm_name(name)].append((proj["项目"], phone, role, name))
            if phone:
                phone_of[textclean.norm_name(name)].add(phone)

    duplicated = {}
    for key, entries in person_projects.items():
        unique_projects = {}
        display = key
        for project, phone, role, original in entries:
            display = original
            unique_projects[project] = (phone, role)
        if len(unique_projects) > 1:
            phones = sorted(p for p, _ in unique_projects.values() if p)
            if not phones:
                phones = sorted(phone_of.get(key, []))
            if not phones:
                phones = sorted(phone_map.get(display, []))
            duplicated[display] = {
                "标识": display, "姓名": display,
                "电话": "、".join(phones) if phones else "(未在材料中写明)",
                "项目数": len(unique_projects),
                "涉及文件": list(unique_projects.keys()),
            }
    return duplicated


def check_ex(folder, progress=None, output_root=None, reg=None):
    """返回 (项目记录, 多报字典, 元信息)。元信息用于人机回环，绝不静默归零。"""
    reg = reg or registry_mod.build(folder, output_root)
    meta = {
        "warnings": [], "layouts": [], "summary_files": [], "summary_found": False,
        "degraded": False, "degrade_reason": "", "low_confidence": [], "coverage": {},
        "suspect_same_project": [],
    }
    projects = _read_summary(folder, progress, output_root, reg, meta)
    meta["summary_count"] = len(meta["summary_files"])
    meta["merged_rows"] = 0
    meta["multi_summary"] = len(meta["summary_files"]) > 1
    if meta["multi_summary"]:
        # 目录里混进多张汇总表（主表 + 补报表，或改名后混入的产物表）时，
        # 逐行累加会把项目数和多报人数放大好几倍，但界面上看不出任何异常。
        # 这里按项目名归并键去重合并，并强制告警让人确认数据来源。
        merged, seen = [], {}
        for proj in projects:
            key = textclean.compare_key(proj["项目"])
            if key and key in seen:
                target = seen[key]
                known = {p[0] for p in target["人员"]}
                for person in proj["人员"]:
                    if person[0] not in known:
                        target["人员"].append(person)
                        known.add(person[0])
                continue
            merged.append(proj)
            if key:
                seen[key] = proj
        meta["merged_rows"] = len(projects) - len(merged)
        projects = merged
        meta["warnings"].append(
            "本次读取了 %d 张汇总表（%s），已按项目名去重合并 %d 行；"
            "请确认这些表是否属于同一批项目，避免重复统计。" % (
                len(meta["summary_files"]), "、".join(meta["summary_files"]),
                meta["merged_rows"]))
    if not projects:
        meta["degraded"] = True
        meta["degrade_reason"] = (
            "找到了汇总表但一行都没读出来——表头或列格式不兼容，结果不可信"
            if meta["summary_found"] else "未找到汇总表，已退化读申报表（电话可能不全）")
        if progress:
            progress(meta["degrade_reason"])
        projects = _read_from_files(folder, progress, output_root, reg)

    phone_map = _build_phone_map(folder, progress, output_root, reg)
    duplicated = _duplicates(projects, phone_map)

    # 疑似同一项目：归并键不同但项目名归一化后相同，只提示不自动合并
    by_name = defaultdict(set)
    for proj in projects:
        key = textclean.compare_key(proj["项目"])
        if key:
            by_name[key].add(proj["项目"])
    for key, names in by_name.items():
        if len(names) > 1:
            meta["suspect_same_project"].append(sorted(names))

    meta["low_confidence"] = reg.low_confidence()
    meta["coverage"] = reg.coverage_report()
    if meta["coverage"]["未纳入处理"]["总数"]:
        meta["warnings"].append(
            "有 %d 个未支持格式的文件未纳入处理（%s）" % (
                meta["coverage"]["未纳入处理"]["总数"],
                "、".join(sorted(meta["coverage"]["未纳入处理"]["按格式"]))))
    records = [{"文件名": p["来源"]} for p in projects]
    return records, duplicated, meta


def check(folder, progress=None, output_root=None):
    """兼容旧接口：返回 (项目记录列表, 重复人字典)。"""
    records, duplicated, _ = check_ex(folder, progress, output_root)
    return records, duplicated
