# -*- coding: utf-8 -*-
"""自动收集材料中的人员姓名与学院/专业，用于脱敏。

思路：
1. 权威数据源：复用 authority.collect_authority（申报表表格 + 所有汇总表），
   这是最可靠的一批姓名/学院/教师。
2. 正文兜底：只收"XXX同学""团队成员为XXX"里重复出现、且通过严格人名校验的词，
   单次出现的短语（"个人介绍""与科研平"等）一律丢弃。
只收集，不修改任何文件。

2026-12-02：清洗规则统一走 textclean；原文读取走共享 registry，
不再自己 os.walk + extract_text 把每份 PDF 重读一遍。
"""
from __future__ import annotations

import os
import re
from collections import Counter

from . import registry as registry_mod, textclean

# 明显不是人名的词 / 非姓名构词后缀
_JUNK = {"负责人", "团队成员", "指导教师", "指导老师", "所属学院", "姓名",
         "作品名称", "项目名称", "同学", "专业班级", "项目负责人", "团队负责人",
         "申报者", "合作者", "负责人姓名", "第一作者", "教授", "副教授", "讲师"}
_NON_NAME = ("介绍", "经历", "完成", "主要在技", "之间的", "亲手", "具备",
             "优势", "具体", "凡是", "涉及", "专业", "传媒", "公司", "介绍表",
             "优势互补", "科研", "社会", "具体姓名", "以第一", "主持",
             "参与", "核心", "及第", "负责", "研究", "开发", "设计", "技术",
             "指导", "成员", "团队", "工作", "内容", "成果", "项目", "作品")


def _clean_name(v):
    """从字段值里清洗出中文人名（去掉 共6人、教授 等括号内容）。"""
    return textclean.split_people(v, strict=True)


def _person_ok(n):
    return (textclean.is_person(n, strict=True) and n not in _JUNK
            and not any(s in n for s in _NON_NAME))


def _iter_texts(folder, output_root=None, reg=None):
    """产出 (路径, 正文)，文本由共享 registry 提供缓存。"""
    reg = reg or registry_mod.build(folder, output_root)
    for path in reg.supported:
        if os.path.splitext(path)[1].lower() in (".docx", ".pdf"):
            yield path, reg.text(path)


def collect_names(folder, progress=None, output_root=None, reg=None):
    """返回 (人名列表, 单位/专业列表)。"""
    from . import authority

    reg = reg or registry_mod.build(folder, output_root)
    auth = authority.collect_authority(folder, output_root=output_root, reg=reg)
    names = set(auth.get("姓名", [])) | set(auth.get("教师", []))
    orgs = set(auth.get("学院", [])) | set(auth.get("专业班级", []))

    # 正文兜底：统计"XXX同学""团队成员为XXX"出现次数，只留 >=2 且严格像人名的
    freq = Counter()
    for _, text in _iter_texts(folder, output_root, reg):
        for m in re.finditer(r"([\u4e00-\u9fa5]{2,4})同学", text):
            freq[m.group(1)] += 1
        for m in re.finditer(
                r"(?:团队成员|负责人|指导教师)[为是]?\s*"
                r"([\u4e00-\u9fa5]{2,4}(?:[、,，][\u4e00-\u9fa5]{2,4})*)", text):
            for p in textclean.split_values(m.group(1)):
                freq[p] += 1
        for m in re.finditer(r"\d{4}\s*级\s*([\u4e00-\u9fa5]{2,12})专业", text):
            orgs.add(m.group(1))
        for m in re.finditer(r"(?:来自|均来自)\s*([\u4e00-\u9fa5]{2,10})(?:学院|专业)", text):
            orgs.add(m.group(1))
    for n, c in freq.items():
        if c >= 2 and _person_ok(n):
            names.add(n)

    # 去掉粘连前缀（如"业付睿泽"是"专业"截断+"付睿泽"）
    cleaned = set()
    for n in names:
        for prefix in ("业", "级", "院", "自"):
            if n.startswith(prefix) and len(n) > 3 and n[len(prefix):] in names:
                n = n[len(prefix):]
        cleaned.add(n)
    names = cleaned

    junk_orgs = {"作品类别", "所属", "专业班级", "科技发明制作类（A类）", "科技发明制作类（B类）"}
    orgs = {o for o in orgs if o not in junk_orgs and len(o) >= 2}

    if progress:
        progress(f"自动收集：{len(names)} 个人名，{len(orgs)} 个学院/专业")
    return sorted(names), sorted(orgs)


def collect_teachers(folder, progress=None, output_root=None, reg=None):
    """只收集指导教师姓名 —— 用于策划书封面单独遮挡。"""
    from . import authority

    reg = reg or registry_mod.build(folder, output_root)
    teachers = set(authority.collect_authority(
        folder, output_root=output_root, reg=reg).get("教师", []))

    # 正文兜底：指导教师XXX（>=2 次才收）
    freq = Counter()
    for _, text in _iter_texts(folder, output_root, reg):
        for m in re.finditer(
                r"(?:指导教师|指导老师)[:：为是]?\s*([\u4e00-\u9fa5]{2,4})", text):
            freq[m.group(1)] += 1
    for t, c in freq.items():
        if c >= 2 and _person_ok(t):
            teachers.add(t)

    junk = {"指导教师", "指导老师", "副教授", "教授", "讲师", "所属学院"}
    teachers = {t for t in teachers if t not in junk and len(t) >= 2}
    if progress:
        progress(f"收集到 {len(teachers)} 位指导教师")
    return sorted(teachers)
