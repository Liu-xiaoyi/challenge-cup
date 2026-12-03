# -*- coding: utf-8 -*-
"""按正文内容判断材料类型，文件名只作低置信度兜底。

目标：学校交上来的文件名乱七八糟时，查重 / 自动填汇总表 / 脱敏词表
仍然能正常工作。所有需要判断类型的地方都走本模块，禁止各模块自行 if 文件名。

2026-12-02 改造要点：
- 文件名不再有「一票否决权」：只有程序自己生成的产物才按精确命名排除，
  内容确认为汇总表时「…汇总报告.xlsx」也必须认出来。
- 正文完全没有结构信号（扫描件只吐出页码/乱码）时，允许文件名做低置信度兜底，
  而不是直接判「其他」把材料静默丢掉。
- 缓存改 LRU，且区分「调用方传入 text」与「自行读取」，避免结果互相污染。
- 项目归并键统一走 textclean.project_key（编号优先，单一命名空间）。
"""
from __future__ import annotations

import hashlib
import os
import re
import threading
from collections import OrderedDict

from . import extractor, normalizer, textclean

_CACHE = OrderedDict()
_CACHE_LOCK = threading.Lock()
_MAX_CACHE = 1024

_STRONG_FORM_RE = re.compile(r"(?:作品|项目|大学生创业)\s*申报\s*(?:书|表)|申报者\s*[（(]?\s*代表")
_MEMBER_ROW_RE = re.compile(r"姓名.{0,40}学号.{0,40}(?:电话|联系方式)", re.S)
_PHONE_RE = re.compile(r"1[3-9]\d{9}")
_PLAN_RE = re.compile(r"项目策划书|项目计划书|创业计划书|作品策划书|策划书|计划书|方案书")
_REPORT_RE = re.compile(r"竞赛报告|研究报告|设计报告|项目书|技术文档|论文")

# 只有「程序自己生成的产物」才按文件名排除。
# 过去这里放了泛化的「报告」，导致学院交来的「…汇总报告.xlsx」被一票否决：
# 内容完全合规却查重归零且无告警。现在只列精确产物标记。
_ARTIFACT_MARKS = (
    "汇总表核对报告", "核对报告_", "检查报告_", "整理对照表", "累计高亮_",
    "差异对照", "多报通知名单", "规则快照", "脱敏规则_", "汇总表_自动填写",
    "人工核查_", "纸质核查清单", "编号对照表",
)

# 表头识别从「固定白名单」升级为「归一化后的角色词集合」，
# 学院换一种叫法（作品标题、学生姓名、手机号码）也能认出来。
_TITLE_WORDS = ("作品名称", "项目名称", "作品标题", "项目标题", "课题名称",
                "参赛作品", "申报作品", "作品", "项目名")
_PERSON_WORDS = ("负责人", "申报者", "申报人", "第一作者", "合作者", "队员",
                 "姓名", "学生姓名", "成员", "团队成员", "学号", "联系电话",
                 "电话", "手机", "联系方式", "指导教师", "指导老师")


def _clean_text(text):
    return re.sub(r"[ \t\u3000]+", " ", text or "")


def _form_score(text, filename=""):
    """给一段正文打「像不像申报表」的分。策划书封面不会被误判。"""
    value = textclean.clean_display(text)
    score = 0
    reasons = []
    if _STRONG_FORM_RE.search(value):
        score += 6
        reasons.append("正文出现'申报书/申报者'")
    if _MEMBER_ROW_RE.search(value):
        score += 6
        reasons.append("存在姓名+学号+电话成员表")
    if "学号" in value and _PHONE_RE.search(value):
        score += 3
        reasons.append("同时出现学号和手机号")
    weak = [k for k in ("作品名称", "项目名称", "项目负责人", "团队负责人",
                        "团队成员", "所属学院", "指导教师", "联系电话")
            if k in value]
    score += min(len(weak), 2)
    if weak:
        reasons.append("出现申报表常见字段：" + "、".join(weak[:4]))
    if _PLAN_RE.search(value):
        score -= 5
        reasons.append("正文出现'策划书/计划书'，判定为非申报表")
    if _REPORT_RE.search(value):
        score -= 2
    return score, reasons


def _filename_hint(filename):
    """正文读不出有效结构时，按文件名给一个低置信度类型提示。"""
    fn = os.path.basename(filename or "")
    if any(k in fn for k in ("申报表", "报名表", "申报书", "报名登记表")):
        return "申报表"
    if any(k in fn for k in ("策划书", "计划书", "方案书")):
        return "策划书"
    if any(k in fn for k in ("作品文档", "论文", "PPT", "ppt", "研究报告", "项目书")):
        return "报告书"
    return None


def _cache_key(path, text_given, text):
    try:
        st = os.stat(path)
    except Exception:
        return None
    digest = "-"
    if text_given:
        digest = hashlib.md5((text or "").encode("utf-8", "replace")).hexdigest()
    return (os.path.abspath(path), st.st_mtime_ns, st.st_size, digest)


def _cache_get(key):
    if key is None:
        return None
    with _CACHE_LOCK:
        if key in _CACHE:
            _CACHE.move_to_end(key)
            return _CACHE[key]
    return None


def _cache_put(key, value):
    if key is None:
        return
    with _CACHE_LOCK:
        _CACHE[key] = value
        _CACHE.move_to_end(key)
        while len(_CACHE) > _MAX_CACHE:
            _CACHE.popitem(last=False)


def analyze(path, text=None):
    """返回 {kind, confidence, reasons, text}。kind: 申报表/汇总表/策划书/报告书/其他"""
    text_given = text is not None
    key = _cache_key(path, text_given, text)
    cached = _cache_get(key)
    if cached is not None:
        return cached

    ext = os.path.splitext(path)[1].lower()
    fn = os.path.basename(path)
    if ext in (".xlsx", ".xls"):
        is_sum, reasons = _looks_like_summary(path, fn)
        result = {
            "kind": "汇总表" if is_sum else "其他",
            "confidence": "高" if is_sum and any("内容" in r for r in reasons) else "低",
            "reasons": reasons, "text": "",
        }
        _cache_put(key, result)
        return result

    if ext not in extractor.SUPPORTED:
        result = {"kind": "其他", "confidence": "低", "reasons": ["不支持的格式"], "text": ""}
        _cache_put(key, result)
        return result

    if not text_given:
        try:
            text = extractor.extract_text(path) or ""
        except Exception:
            text = ""
    text = text or ""

    score, reasons = _form_score(text, fn)
    cleaned = textclean.clean_display(text)
    strong_form = bool(_STRONG_FORM_RE.search(cleaned))
    plan_hit = bool(_PLAN_RE.search(cleaned))
    report_hit = bool(_REPORT_RE.search(cleaned))

    if strong_form and score >= 5:
        kind, conf = "申报表", "高"
    elif plan_hit and not strong_form:
        kind, conf = "策划书", "高"
    elif report_hit and not strong_form:
        kind, conf = "报告书", "高"
    elif score >= 5:
        kind, conf = "申报表", "高"
    elif score >= 3:
        kind, conf = "申报表", "中"
    elif score >= 2:
        kind, conf = "申报表", "低"
    else:
        # 正文没有可用结构信号（扫描件只剩页码/OCR 噪声）：文件名低置信度兜底，
        # 明确标注，绝不冒充高置信度结论。
        hint = _filename_hint(fn)
        if hint:
            kind, conf = hint, "低"
            reasons.append("正文无有效结构信号，仅凭文件名低置信度兜底")
        else:
            typ, typ_conf = normalizer.classify(text, "")
            kind = typ if typ in ("策划书", "报告书") else "其他"
            conf = typ_conf if kind != "其他" else "低"
    reasons.append("正文判定：" + kind + "（" + conf + "）")

    result = {"kind": kind, "confidence": conf, "reasons": reasons, "text": text}
    _cache_put(key, result)
    return result


def is_form(path, text=None):
    if os.path.basename(path).startswith("~$"):
        return False
    return analyze(path, text)["kind"] == "申报表"


def is_summary(path):
    return analyze(path)["kind"] == "汇总表"


def is_material(path, text=None):
    return analyze(path, text)["kind"] in ("申报表", "策划书", "报告书")


def is_anonymizable(path, text=None):
    """是否属于需要脱敏的材料，返回 (bool, 完整判定)。

    脱敏接口必须调用这里，禁止再用 `if "策划书" in 文件名` 自行筛选。

    2026-12-02 二次加固（隐私优先安全默认）：
    正文与文件名都读不出类型线索的文件，典型是扫描版 PDF / 图片（正文只有
    页码或英文标题），过去直接判「其他」→ 静默跳过、不脱敏。文件名规范时
    还能靠低置信兜底救回来，文件名一乱就必然漏挡，而策划书恰恰最可能是
    扫描件。现在这类文件一律纳入脱敏并标低置信度交人确认：脱敏只写副本、
    原件不动，多挡一份的代价远小于漏挡一份个人信息。
    """
    item = analyze(path, text)
    kind = item["kind"]
    if kind in ("策划书", "报告书"):
        return True, item
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pptx":
        # 用户 2026-12-03 12:04 确认「PPT 算脱敏范围」。答辩 PPT 不可能是
        # 申报表，正文里偶尔出现"负责人/指导教师"也不该让它被跳过。
        item = dict(item)
        item["reasons"] = list(item["reasons"]) + [
            "PPT 按用户确认纳入脱敏范围（图片内文字无法自动处理，需人工核对）"]
        return True, item
    if ext not in extractor.SUPPORTED:
        return False, item
    # 「申报表·低」也要看依据：如果只凭正文里零散出现「负责人/联系电话/
    # 指导教师」这类常见词就猜成申报表（策划书正文同样会有这些词），
    # 这依然属于「无法确认」。只有出现申报书抬头或姓名+学号+电话成员表
    # 这种强结构，才敢确定它真的是申报表、可以跳过脱敏。
    weak = item["confidence"] == "低" and kind in ("其他", "申报表")
    if kind == "申报表" and weak:
        strong = any(("申报书" in r or "成员表" in r) for r in item["reasons"])
        if strong:
            return False, item
    if weak:
        item = dict(item)
        item["reasons"] = list(item["reasons"]) + [
            "安全默认：正文与文件名均无可靠类型线索，按可能含隐私纳入脱敏（请人工复核）"]
        item["safety_default"] = True
        return True, item
    return False, item


def _looks_like_summary(path, filename=""):
    """读 Excel 表头/前几行内容判断是否为汇总表。内容说了算。"""
    from openpyxl import load_workbook

    fn = os.path.basename(filename or path)
    if any(mark in fn for mark in _ARTIFACT_MARKS):
        return False, ["命中程序产物命名，排除（避免把核对报告当汇总表）"]
    try:
        wb = load_workbook(path, data_only=True, read_only=True)
    except Exception as e:
        return "汇总" in fn, ([f"Excel 打不开，仅凭文件名兜底：{e}"] if "汇总" in fn else ["Excel 打不开"])

    header_hit = False
    no_header_hit = False
    product_hit = False
    for ws in wb.worksheets:
        sample = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= 30:
                break
            sample.append([str(v).strip() if v is not None else "" for v in row])
        if not sample:
            continue
        joined = textclean.clean_display("".join("".join(r) for r in sample[:8]))
        # 程序产物表（整理归一化生成的「整理对照表」）必须按内容排除。
        # 过去只认文件名标记，文件名一乱，这张 31 行的表就被当成汇总表读进
        # 查重，项目数从 13 膨胀到 45、多报从 6 人膨胀到 19 人，且毫无告警。
        head_text = textclean.clean_display("".join("".join(r) for r in sample[:3]))
        head_key = textclean.compare_key(head_text)
        product_marks = ("整理后路径", "原文件名", "判定类型", "置信度", "整理后文件名")
        if sum(1 for k in product_marks if textclean.compare_key(k) in head_key) >= 2:
            product_hit = True
            continue
        keys = textclean.compare_key(joined)
        if (any(textclean.compare_key(k) in keys for k in _TITLE_WORDS)
                and any(textclean.compare_key(k) in keys for k in _PERSON_WORDS)):
            header_hit = True
            break
        try:
            from . import tablemap
            if tablemap.infer_columns(ws) is not None:
                no_header_hit = True
                break
        except Exception:
            pass
    try:
        wb.close()
    except Exception:
        pass

    reasons = []
    if product_hit and not (header_hit or no_header_hit):
        try:
            wb.close()
        except Exception:
            pass
        return False, ["内容：命中程序产物表结构（整理后路径/原文件名/判定类型），排除"]
    if header_hit:
        reasons.append("内容：表头含作品名+人员列")
    elif no_header_hit:
        reasons.append("内容：无表头但列内容符合汇总表特征")
    elif "汇总" in fn:
        reasons.append("内容不兼容，仅凭文件名兜底（低置信度）")
    else:
        reasons.append("内容不像汇总表")
    return header_hit or no_header_hit or "汇总" in fn, reasons


def project_name(text):
    """从正文提取作品/项目名称，作为不依赖文件名的项目归并键。"""
    cleaned = textclean.clean_display(text)
    patterns = (
        r"(?:作品名称|项目名称|作品标题|项目标题)\s*[:：]?\s*(?:\|\s*)?([^\n|]{2,80})",
        r"(?:项目策划书|作品策划书|项目计划书)\s*[:：]?\s*(?:\|\s*)?([^\n|]{2,80})",
    )
    for pattern in patterns:
        matched = re.search(pattern, cleaned)
        if not matched:
            continue
        name = matched.group(1).strip(" \u3000_-—：:|")
        name = re.sub(r"^(?:挑战杯|大学生创业计划竞赛)\s*", "", name)
        name = re.sub(r"\s*(?:申报表|申报书|策划书|计划书|作品文档)$", "", name)
        if len(name) >= 2 and not re.fullmatch(r"[\d\s\-_.]+", name):
            return name[:60]
    return ""


def _number_from_path(path):
    """从文件名或父目录名取纸质编号（整理后目录通常是 001_项目名）。"""
    matched = re.match(r"^(\d{1,6})", os.path.basename(path))
    if matched:
        return matched.group(1)
    matched = re.match(r"^(\d{1,6})", os.path.basename(os.path.dirname(path)))
    return matched.group(1) if matched else ""


def project_key(path, text=None, info=None):
    """全模块唯一的项目归并键：编号优先，其次正文项目名，最后文件名。

    过去「正文读出名字 → N:xxx」与「没读出 → F:001」是两套命名空间，
    同一项目会被拆成两个；整理后的文件都叫「申报表.pdf」，文件名兜底还会
    把全部申报表挤进同一个键。现在统一编号优先，并从父目录补取编号。
    """
    if info and info.get("project"):
        name = str(info["project"]).strip()
    else:
        if text is None:
            text = analyze(path)["text"]
        name = project_name(text)
    return textclean.project_key(name=name, number=_number_from_path(path),
                                fallback=os.path.basename(path))
