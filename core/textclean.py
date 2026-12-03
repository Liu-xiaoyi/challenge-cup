# -*- coding: utf-8 -*-
"""统一字符清洗层（L1 显示层 / L2 比对层）。

设计铁律：
- **清洗绝不改写原文**。本模块只产出「比对用的副本」和「展示用的副本」，
  调用方拿去比对、收词、报告；写回材料、生成汇总表时仍用原始值。
- 分层：L1 clean_display 只做无害的 Unicode 归一；L2 compare_key 生成比对键。
- L3 结构层（合并单元格、多行项目名）不在这里猜；L5 语义层（错别字、复姓）
  绝不自动改，只由上层标「疑似」交人确认。
- 所有模块必须从这里取清洗规则，禁止再各写一套正则。
"""
from __future__ import annotations

import os
import re
import unicodedata

__all__ = [
    "clean_display", "compare_key", "norm_phone", "split_values",
    "split_people", "is_person", "norm_name", "norm_project",
    "project_key", "probe",
]

# 零宽 / 不可见 / Word 单元格结束符
_INVISIBLE = dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff\x07\x0b\x0c"), None)
# 各种空格（含全角空格、不换行空格）统一成普通空格
_SPACES = re.compile(r"[\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000\r\t]+")
# 破折号 / 连字符 / 引号统一，避免 En Dash 与连字符造成的「项目名不同」
_TRANSLATE = str.maketrans({
    "\u2010": "-", "\u2011": "-", "\u2012": "-", "\u2013": "-",
    "\u2014": "-", "\u2015": "-", "\u2212": "-", "\u30fc": "-",
    "\uff0d": "-", "\u2018": "'", "\u2019": "'",
    "\u201c": '"', "\u201d": '"', "\u300c": '"', "\u300d": '"',
    "\u300e": '"', "\u300f": '"', "\uff02": '"', "\uff07": "'",
})

# 汉字基本区 + 扩展 A + 扩展 B（生僻字姓名）
_CJK = "\u4e00-\u9fff\u3400-\u4dbf\U00020000-\U0002fa1f"
_PERSON_RE = re.compile(rf"^[{_CJK}]{{2,6}}(?:·[{_CJK}]{{2,8}})?$")
_ENG_NAME_RE = re.compile(r"^[A-Za-z][A-Za-z .'-]{1,40}$")
_SEP_RE = re.compile(r"[、,，;；/|｜\r\n\s]+")
_BRACKET_RE = re.compile(r"[(\[【][^)\]】]*[)\]】]")
_COUNT_RE = re.compile(r"共?\s*\d+\s*人|等\d*\s*人|等$")

# 明显不是人名的标签词（收词时排除，比对时也排除）
_JUNK = {
    "负责人", "团队成员", "指导教师", "指导老师", "所属学院", "姓名",
    "作品名称", "项目名称", "同学", "专业班级", "项目负责人", "团队负责人",
    "申报者", "合作者", "负责人姓名", "第一作者", "申报人", "教授",
    "副教授", "讲师", "学院", "专业", "作品", "项目", "成员", "教师",
}


def clean_display(value) -> str:
    """L1：NFKC 归一 + 去不可见字符 + 统一破折号/引号/空格。原文语义不变。

    例：'智境·物理——基于Blender–Unity' → 只把 – 换成 -，空格压成一个。
    """
    text = unicodedata.normalize("NFKC", str(value if value is not None else ""))
    text = text.translate(_INVISIBLE).translate(_TRANSLATE)
    text = _SPACES.sub(" ", text)
    return re.sub(r" {2,}", " ", text).strip()


def compare_key(value) -> str:
    """L2：生成比对键。去所有标点/空白/符号，大小写折叠。

    用于项目名、姓名、表头名的「相等」判断，不用于展示、不用于写回。
    'Blender–Unity' 与 'Blender-Unity' 在这里必然相等。
    """
    text = clean_display(value)
    out = []
    for ch in text:
        cat = unicodedata.category(ch)
        if cat[0] in ("P", "Z", "C"):       # 标点、分隔符、控制/格式符
            continue
        if ch in "_+=/\\|@#$%^&*~`":        # 常见装饰符号
            continue
        out.append(ch.lower())
    return "".join(out)


def norm_phone(value) -> str:
    """把任意写法的手机号归一成 11 位；无法可靠判定时返回空串（绝不硬猜）。

    支持：横杠 / 空格 / 括号 / 全角数字 / +86 / 0086 / 姓名粘连 / 分机后缀。
    """
    digits = re.sub(r"\D", "", clean_display(value))
    if len(digits) == 13 and digits.startswith("86"):
        digits = digits[2:]
    match = re.search(r"1[3-9]\d{9}", digits)
    return match.group(0) if match else ""


def split_values(value, strip_brackets: bool = True) -> list:
    """通用字段拆分：去括号注释/人数说明，统一所有分隔符（含空白与换行）。

    用于学院、教师、项目名等多值字段，不做人名过滤。
    """
    text = clean_display(value)
    if strip_brackets:
        text = _BRACKET_RE.sub(" ", text)
    text = _COUNT_RE.sub(" ", text)
    return [p.strip(" \u00b7-—_.:：、,，") for p in _SEP_RE.split(text)
            if p.strip(" \u00b7-—_.:：、,，")]


def is_person(value, allow_english: bool = True, strict: bool = False) -> bool:
    """人名校验。

    默认宽松：2-6 汉字、含扩展区生僻字、'阿依古丽·买买提'、'张 三'、英文名。
    strict=True 用于正文兜底自动收集（只允许 2-4 汉字），避免把短语当人名。
    """
    text = clean_display(value)
    if not text or text in _JUNK:
        return False
    compact = text.replace(" ", "")
    if strict:
        return bool(re.fullmatch(rf"[{_CJK}]{{2,4}}", compact))
    if _PERSON_RE.fullmatch(compact):
        return True
    return bool(allow_english and " " in text and _ENG_NAME_RE.fullmatch(text))


def split_people(value, strict: bool = False) -> list:
    """拆多人字段并只保留像人名的值。"""
    return [p for p in split_values(value) if is_person(p, strict=strict)]


def norm_name(value) -> str:
    """姓名比对键：去空格、统一中点。用于多报查重的兜底匹配。"""
    return compare_key(value)


def norm_project(value) -> str:
    """项目名比对键（兼容并替换旧的 summary_form._norm）。"""
    return compare_key(value)


def project_key(name: str = "", number: str = "", fallback: str = "") -> str:
    """全模块唯一的项目归并键，单一命名空间。

    贴合真实流程：纸质材料先编号，电子版按编号对齐，所以**编号优先**。
    编号 > 正文项目名 > 文件名，避免过去 N:项目名 / F:编号 两套键永不相等。
    """
    num = clean_display(number)
    matched = re.match(r"^0*(\d{1,6})", num)
    if matched:
        return "N:" + (matched.group(1) or "0")
    if name:
        key = compare_key(name)
        if key:
            return "P:" + key
    if fallback:
        stem = os.path.splitext(os.path.basename(fallback))[0]
        key = compare_key(stem)
        if key:
            return "F:" + key
    return "F:unknown"


def probe(values) -> dict:
    """只报告不修改的清洗探针：列出每处原文、清洗后、比对键。

    供「确认无误伤再开自动」的流程使用，绝不写盘、绝不改材料。
    """
    rows = []
    for raw in values:
        cleaned = clean_display(raw)
        rows.append({
            "原文": str(raw),
            "清洗后": cleaned,
            "比对键": compare_key(raw),
            "手机号": norm_phone(raw),
            "拆分": split_values(raw),
            "有变化": cleaned != str(raw),
        })
    return {
        "总数": len(rows),
        "有变化数": sum(1 for r in rows if r["有变化"]),
        "明细": rows,
    }
