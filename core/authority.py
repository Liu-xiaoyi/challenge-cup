# -*- coding: utf-8 -*-
"""权威脱敏词表：从申报表/汇总表的结构化表格里提取精确值。

这是脱敏最可靠的数据源 —— 不用正则猜正文，而是直接从表格里拿到：
- 每个成员的姓名、学号、电话、专业班级（申报表逐行）
- 学院、指导教师（申报表封面 + 汇总表）
- 作品名称、项目名称（用于反向自检，防止项目名被误挡）

2026-12-02 关键修复：
1. 词表同时收录「原文写法」与「归一化写法」。过去查重能把
   `138-0013-8000` 补成电话，权威词表却因 fullmatch 收不到，导致
   「查重查得到人，脱敏没挡住」。
2. 入口校验也统一走 textclean，不再各自写 `1\\d{10}` 硬正则 ——
   否则带横杠/空格/全角的电话根本进不了词表，add() 再强也没用。
3. 遍历与文本读取走共享扫描层 registry，避免同一份 PDF 被重复 OCR。
"""
from __future__ import annotations

import os
import re

from . import registry as registry_mod, summary_form, textclean


def _clean(v):
    """词表里的值保留原文写法：脱敏按字符串精确匹配，全改归一化反而漏挡。"""
    return str(v).strip() if v is not None else ""


def _split_values(v):
    """统一拆分（含空格分隔），避免「张三 李四 王五」整串进词表导致全漏。"""
    return textclean.split_values(v)


def _person(s):
    return textclean.is_person(_clean(s))


def collect_authority(folder, progress=None, output_root=None, reg=None):
    """返回 {类别: 排序后的词表}。reg 可由上层传入以共享扫描结果。"""
    from docx import Document

    reg = reg or registry_mod.build(folder, output_root)
    data = {
        "姓名": set(), "学号": set(), "电话": set(),
        "专业班级": set(), "学院": set(), "教师": set(),
        "项目": set(),
    }

    def add(kind, value, normalize=True):
        """同时收录原文与归一化写法，原文一字不改。"""
        value = _clean(value)
        if not value:
            return
        data[kind].add(value)
        if not normalize:
            return
        norm = textclean.clean_display(value)
        if norm and norm != value:
            data[kind].add(norm)
        if kind == "姓名":
            compact = norm.replace(" ", "")
            if compact and compact != norm:
                data[kind].add(compact)
        if kind == "电话":
            phone = textclean.norm_phone(value)
            if phone and phone != value:
                data[kind].add(phone)
        if kind == "学号":
            digits = re.sub(r"\D", "", norm)
            if digits and digits != value:
                data[kind].add(digits)

    # ---------- 1) 申报表：docx 表格 + PDF/图片表格式 ----------
    form_count = 0
    for path in reg.supported:
        ext = os.path.splitext(path)[1].lower()
        if not reg.is_form(path):
            continue
        form_count += 1

        if ext == ".docx":
            try:
                doc = Document(path)
            except Exception:
                continue
            for para in doc.paragraphs:
                matched = re.search(
                    r"(?:作品名称|项目名称|作品标题|项目标题)\s*[:：]\s*(.+)", para.text)
                if matched:
                    add("项目", matched.group(1))
            for table in doc.tables:
                rows = [[textclean.clean_display(c.text) for c in row.cells]
                        for row in table.rows]
                for row in rows:
                    for i, cell in enumerate(row):
                        if i + 1 >= len(row):
                            continue
                        if cell in ("所属学院", "学院"):
                            for x in _split_values(row[i + 1]):
                                add("学院", x)
                        if cell in ("指导教师", "指导老师"):
                            for x in _split_values(row[i + 1]):
                                if _person(x):
                                    add("教师", x)
                header_idx, col = None, {}
                for ri, row in enumerate(rows):
                    if "姓名" in row and any("学号" in c for c in row):
                        header_idx = ri
                        for ci, c in enumerate(row):
                            if c:
                                col[c] = ci
                        break
                if header_idx is None:
                    continue

                def cix(*keys):
                    for k in keys:
                        for name, idx in col.items():
                            if k in name:
                                return idx
                    return None

                c_name, c_sid = cix("姓名"), cix("学号")
                c_phone, c_major = cix("电话", "联系电话"), cix("专业", "专业班级")
                for row in rows[header_idx + 1:]:
                    def get(c):
                        return row[c].strip() if c is not None and c < len(row) else ""

                    name = get(c_name)
                    if not _person(name):
                        continue
                    add("姓名", name)
                    sid = get(c_sid)
                    if re.fullmatch(r"\d{8,12}", re.sub(r"\D", "", textclean.clean_display(sid))):
                        add("学号", sid)
                    phone = get(c_phone)
                    if textclean.norm_phone(phone):
                        add("电话", phone)
                    major = get(c_major)
                    if major:
                        m = re.match(r"^([\u4e00-\u9fa5]+?)(?:\d{4}|20\d{2})", major)
                        add("专业班级", m.group(1) if m and len(m.group(1)) >= 2 else major)
            continue

        # --- PDF / 图片：复用申报表的表格式解析，文本走共享缓存 ---
        info = summary_form.extract_form(path, {}, text=reg.text(path))
        if info.get("project"):
            add("项目", info["project"])
        for name in [info.get("head", "")] + list(info.get("members", [])):
            if _person(name):
                add("姓名", name)
        phone = info.get("phone", "")
        if textclean.norm_phone(phone):
            add("电话", phone)
        college = info.get("college", "")
        if college:
            add("学院", college)
        teacher = info.get("teacher", "")
        if teacher:
            for x in _split_values(teacher):
                if _person(x):
                    add("教师", x)

    # ---------- 2) 汇总表：统一走 read_summary_rows（兼容所有学校表头） ----------
    for summary in summary_form.find_all_summaries(folder, output_root):
        try:
            rows = summary_form.read_summary_rows(summary)
        except Exception:
            continue
        for r in rows:
            for name in [r.get("head", "")] + list(r.get("members", [])):
                if _person(name):
                    add("姓名", name)
            # 同时收原文写法与归一写法：策划书正文里可能写「138-0013-8000」，
            # 只存 11 位数字会漏挡。add() 内部还会再补一次归一写法。
            if r.get("phone_raw"):
                add("电话", r["phone_raw"])
            phone = textclean.norm_phone(r.get("phone", ""))
            if phone:
                add("电话", phone)
            for x in _split_values(r.get("teacher", "")):
                if _person(x):
                    add("教师", x)
            for x in _split_values(r.get("college", "")):
                if x:
                    add("学院", x)
            if r.get("project"):
                add("项目", r["project"])

    if progress:
        progress("权威词表：%d份申报表 → 姓名%d 学号%d 电话%d 专业%d 学院%d 教师%d" % (
            form_count, len(data["姓名"]), len(data["学号"]), len(data["电话"]),
            len(data["专业班级"]), len(data["学院"]), len(data["教师"])))

    return {k: sorted(v) for k, v in data.items()}
