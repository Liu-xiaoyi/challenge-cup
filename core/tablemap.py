# -*- coding: utf-8 -*-
"""汇总表结构识别公共层：表头行 + 列角色，dedup / summary_form / docclass 共用。

过去查重与核对各写一套表头白名单，改一处漏一处；无表头推断还假设
「成员列在电话左边、作品列在负责人左边」，学院换个列顺序就整表读 0 行。
这里统一收口：
- 表头识别：归一化后的角色词 + 排除词，支持学院自定义叫法。
- 无表头：先走已验证的老推断（保 391/154 基线），失败再用「不假设位置」的打分推断。
- 全部输出统一的列角色字典，读取逻辑只有一份。
"""
from __future__ import annotations

import re

from . import textclean

# 角色 → 别名（按优先级）。匹配时用 compare_key，忽略空格/标点/全半角差异。
ROLE_ALIASES = {
    "作品名称": ("作品名称", "项目名称", "作品标题", "项目标题", "课题名称",
                 "参赛作品", "申报作品", "作品名", "项目名"),
    "负责人": ("申报者代表姓名", "申报者姓名", "申报者代表", "项目负责人",
              "团队负责人", "负责人", "第一作者", "申报者", "申报人",
              "学生姓名", "姓名", "代表姓名"),
    "联系电话": ("申报者联系方式", "负责人电话", "联系电话", "联系方式",
                 "手机号码", "手机号", "手机", "电话"),
    "学院": ("所属学院", "院系", "学院", "所在学院"),
    "指导教师": ("指导教师", "指导老师", "导师"),
    "合作者": ("合作者", "团队成员", "全部成员", "成员"),
}
# 认姓名/成员列时必须排除这些词，否则「负责人电话」会被当成姓名列
EXCLUDE_FOR_PERSON = ("电话", "手机", "联系方式", "班级", "学号", "学院", "地址")
TITLE_ROLES = ("作品名称",)
PERSON_ROLES = ("负责人", "合作者", "队员", "联系电话", "指导教师", "姓名")


def _cell(row, col):
    """取单元格并统一清洗：Excel 数字/日期单元格是 int/float/datetime，
    直接 .strip() 会崩；NFKC 顺带把全角数字转半角。"""
    if col is None or col >= len(row) or row[col] is None:
        return ""
    return textclean.clean_display(row[col])


def infer_legacy(ws):
    """原 dedup._infer_columns_no_header，逐字保留以维持已验证基线。

    返回 (作品列, 负责人列, 电话列, 学院列, 教师列, 成员列) 或 None。
    """
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = [str(v).strip() if v is not None else "" for v in row]
        if any(vals):
            rows.append(vals)
    if len(rows) < 3:
        return None
    ncol = max(len(r) for r in rows)
    sample = rows[:60]

    def nonempty(c):
        return [r[c] for r in sample if c < len(r) and r[c].strip()]

    def phone_score(c):
        vals = nonempty(c)
        if not vals:
            return 0
        return sum(1 for v in vals if re.fullmatch(r"1[3-9]\d{9}", re.sub(r"\s+", "", v))) / len(vals)

    def person_score(c):
        vals = nonempty(c)
        if not vals:
            return 0
        return sum(1 for v in vals if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", v)) / len(vals)

    def partner_score(c):
        vals = nonempty(c)
        if not vals:
            return 0
        hit = 0
        for v in vals:
            parts = [p.strip() for p in re.split(r"[、,，;；]+", v) if p.strip()]
            if len(parts) >= 2 and all(re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", p) for p in parts):
                hit += 1
        return hit / len(vals)

    c_phone = max(range(ncol), key=phone_score)
    if phone_score(c_phone) < 0.4:
        return None
    c_partners = max(range(ncol), key=partner_score)
    if partner_score(c_partners) < 0.3 or c_partners >= c_phone:
        c_partners = None
    anchor = c_partners if c_partners is not None else c_phone
    heads = [c for c in range(c_phone) if c != c_partners and person_score(c) >= 0.5]
    if not heads:
        return None
    c_head = min(heads, key=lambda c: (abs(c - anchor), -person_score(c)))
    c_teacher = None
    if c_partners is not None:
        teachers = [c for c in range(c_partners + 1, c_phone) if person_score(c) >= 0.4]
        if teachers:
            c_teacher = teachers[0]

    def college_score(c):
        vals = nonempty(c)
        return sum(1 for v in vals if "学院" in v) / max(1, len(vals))

    c_college = max(range(ncol), key=college_score)
    if college_score(c_college) < 0.3:
        c_college = None
    left = [c for c in range(c_head) if c != c_college]
    if not left:
        return None

    def avg_len(c):
        vals = nonempty(c)
        return sum(len(v) for v in vals) / max(1, len(vals))

    c_project = max(left, key=avg_len)
    if avg_len(c_project) < 4:
        return None
    return c_project, c_head, c_phone, c_college, c_teacher, c_partners


def infer_by_score(ws):
    """备用推断：按列内容特征互斥分配角色，完全不假设列的前后位置。"""
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = [str(v).strip() if v is not None else "" for v in row]
        if any(vals):
            rows.append(vals)
    if len(rows) < 2:
        return None
    ncol = max(len(r) for r in rows)
    sample = rows[:80]
    junk = {"集体", "个人", "团队", "集体项目", "个人项目", "是", "否", "有", "无"}

    def values(c):
        return [r[c] for r in sample if c < len(r) and r[c].strip()]

    def rate(c, predicate):
        vals = values(c)
        return sum(1 for v in vals if predicate(v)) / len(vals) if vals else 0.0

    phone = [rate(c, lambda v: bool(textclean.norm_phone(v))) for c in range(ncol)]
    partners = [rate(c, lambda v: len(textclean.split_people(v)) >= 2) for c in range(ncol)]
    person = [rate(c, lambda v: textclean.is_person(v) and v not in junk) for c in range(ncol)]
    college = [rate(c, lambda v: "学院" in v or "系" in v) for c in range(ncol)]
    avg_len = []
    for c in range(ncol):
        vals = values(c)
        avg_len.append(sum(len(v) for v in vals) / len(vals) if vals else 0)

    used = set()

    def pick(scores, threshold):
        cand = [(scores[c], c) for c in range(ncol)
                if c not in used and scores[c] >= threshold]
        if not cand:
            return None
        col = max(cand, key=lambda x: (x[0], -x[1]))[1]
        used.add(col)
        return col

    c_phone = pick(phone, 0.4)
    if c_phone is None:
        return None
    c_partners = pick(partners, 0.3)
    c_head = pick(person, 0.4)
    if c_head is None:
        return None
    c_college = pick(college, 0.3)
    left = [c for c in range(ncol) if c not in used]
    if not left:
        return None
    c_project = max(left, key=lambda c: avg_len[c])
    if avg_len[c_project] < 2:
        return None
    return c_project, c_head, c_phone, c_college, None, c_partners


def infer_columns(ws):
    """公开入口：老推断优先（保已验证基线），但它返回「成员列=None」时
    不能直接采纳 —— 老规则硬性假设「成员列在电话列左边」，学院把成员
    放最后一列就会把成员整列丢掉，结果项目数看着正常、多报却是 0。

    这一列恰恰是多报查重的关键。此时改用不假设列位置的打分推断补齐；
    只有核心列（作品/负责人/电话）一致时才替换，避免误伤基线。
    """
    legacy = infer_legacy(ws)
    if legacy is None:
        return infer_by_score(ws)
    if legacy[5] is not None:
        return legacy
    scored = infer_by_score(ws)
    if scored and scored[5] is not None and scored[:3] == legacy[:3]:
        return (legacy[0], legacy[1], legacy[2],
                scored[3] or legacy[3], scored[4] or legacy[4], scored[5])
    return legacy


def _match_role(cell_key, aliases):
    for alias in aliases:
        if textclean.compare_key(alias) in cell_key:
            return True
    return False


def _role_of(cell):
    """单元格归一化后属于哪个角色；返回角色名或 None。"""
    key = textclean.compare_key(cell)
    if not key:
        return None
    # 明显不是人员/作品列的辅助列，先挡掉，避免「作品类别」「成员人数」抢角色
    if any(x in key for x in ("类别", "人数", "数量", "序号", "编号", "备注", "是否", "序号", "等级")):
        return None
    # 顺序敏感：先判断电话/联系方式，避免被「负责人」抢走
    if _match_role(key, ROLE_ALIASES["联系电话"]):
        return "联系电话"
    if _match_role(key, ROLE_ALIASES["指导教师"]):
        return "指导教师"
    if _match_role(key, ROLE_ALIASES["学院"]):
        return "学院"
    if any(x in key for x in ("电话", "手机", "联系方式", "班级", "学号")):
        return None
    if "队员" in key:
        return "队员"
    if _match_role(key, ROLE_ALIASES["合作者"]):
        return "合作者"
    if _match_role(key, ROLE_ALIASES["负责人"]):
        return "负责人"
    if _match_role(key, ROLE_ALIASES["作品名称"]):
        return "作品名称"
    return None


def detect(ws):
    """识别一张工作表的结构。

    返回 {"header_row": 1-based 行号(0 表示无表头), "cols": {角色: 列号},
          "mode": "header"/"inferred"/"none", "confidence": "高"/"低", "reasons": [...]}
    """
    sample = []
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if i > 30:
            break
        sample.append((i, [textclean.clean_display(v) for v in row]))
    for row_no, cells in sample:
        roles = {}
        for idx, cell in enumerate(cells):
            role = _role_of(cell)
            if not role:
                continue
            if role == "队员":
                matched = re.search(r"\d+", textclean.compare_key(cell))
                roles.setdefault("队员", []).append((int(matched.group()) if matched else 99, idx))
            else:
                roles.setdefault(role, idx)
        if "作品名称" in roles and ("负责人" in roles or "合作者" in roles or "队员" in roles):
            cols = {k: v for k, v in roles.items() if k != "队员"}
            if "队员" in roles:
                for n, (_, idx) in enumerate(sorted(roles["队员"]), start=1):
                    cols["队员%d" % n] = idx
            return {
                "header_row": row_no, "cols": cols, "mode": "header",
                "confidence": "高", "reasons": ["表头含作品名与人员列"],
            }

    inferred = infer_columns(ws)
    if inferred is None:
        return {"header_row": 0, "cols": {}, "mode": "none",
                "confidence": "低", "reasons": ["表头不识别，列内容特征也不足"]}
    c_project, c_head, c_phone, c_college, c_teacher, c_partners = inferred
    cols = {"作品名称": c_project, "负责人": c_head, "联系电话": c_phone}
    if c_college is not None:
        cols["学院"] = c_college
    if c_teacher is not None:
        cols["指导教师"] = c_teacher
    if c_partners is not None:
        cols["合作者"] = c_partners
    return {"header_row": 0, "cols": cols, "mode": "inferred",
            "confidence": "低", "reasons": ["无表头，按列内容特征推断（请人工核对列对应关系）"]}


def read_rows(ws, layout=None):
    """按统一布局读数据行。返回 ([{project, head, phone, college, teacher, members}], 说明列表)。"""
    layout = layout or detect(ws)
    cols = layout.get("cols") or {}
    if layout["mode"] == "none" or "作品名称" not in cols:
        return [], layout["reasons"]
    rows = []
    member_cols = [cols[k] for k in sorted(cols, key=lambda k: int(k[2:]) if k.startswith("队员") else 99)
                   if k.startswith("队员")]
    header_names = {textclean.compare_key(x)
                    for x in ("作品名称", "项目名称", "作品标题", "项目标题", "课题名称")}
    for row in ws.iter_rows(min_row=layout["header_row"] + 1, values_only=True):
        def get(role):
            return textclean.clean_display(_cell(row, cols.get(role)))

        project = get("作品名称")
        if not project or textclean.compare_key(project) in header_names:
            continue
        raw_phone = get("联系电话")
        phone = textclean.norm_phone(raw_phone) or raw_phone
        members = []
        for c in member_cols:
            val = textclean.clean_display(_cell(row, c))
            if val:
                # 「队员1」「队员2」这类列也可能把多人挤在一格里（"王五、赵六"），
                # 整串当成一个人会让多报查重静默归零。统一按分隔符拆。
                parts = textclean.split_people(val)
                members.extend(parts if len(parts) > 1 else [val])
        if "合作者" in cols:
            members.extend(textclean.split_people(_cell(row, cols["合作者"])))
        rows.append({
            "project": project,
            "head": get("负责人"),
            "phone": phone,
            "phone_raw": raw_phone,   # 保留原文写法，供权威词表双收录
            "college": get("学院"),
            "teacher": get("指导教师"),
            "members": [m for m in members if m],
        })
    return rows, layout["reasons"]
