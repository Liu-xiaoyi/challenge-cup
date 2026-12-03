# -*- coding: utf-8 -*-
"""按申报表自动填写汇总表。

输入：材料文件夹里的每个申报表（Word/PDF/图片）
输出：一份标准格式的汇总表 Excel，一行一个项目，列与 dedup 查重兼容
      （作品名称 / 负责人 / 负责人电话 / 学院 / 指导教师 / 队员1..N / 来源文件）

设计原则：
- 只读原始材料，绝不改动申报表本身；
- 生成新文件到输出目录，不覆盖已有汇总表（避免占用/误改）；
- 提取优先级：Word 表格 > Word 段落文字 > PDF 文字层 > OCR；
- 每个字段都能空着交给人工补，不臆造。
"""
import os
import re

from . import extractor, docclass, textclean
from . import registry as registry_mod

# 汇总表标准列（与 dedup._read_summary 的列识别兼容）
STANDARD_COLUMNS = [
    "序号", "作品名称", "负责人", "负责人电话", "所属学院", "指导教师",
    "队员1", "队员2", "队员3", "队员4", "队员5",
    "队员6", "队员7", "队员8", "队员9", "队员10", "来源文件",
]

# 标签别名：把各种写法归一
_LABELS = {
    "project": ("作品名称", "项目名称", "作品题目", "项目题目"),
    "head": ("项目负责人", "团队负责人", "负责人", "项目负责人姓名", "申请人"),
    "phone": ("联系电话", "负责人电话", "联系方式", "电话", "手机号"),
    "college": ("所属学院", "所在学院", "学院"),
    "teacher": ("指导教师", "指导老师", "指导老师姓名"),
    "member": ("团队成员", "成员", "队员", "项目组成员"),
    "sid": ("学号",),
}


# 值里若紧跟着下一个字段标签，就在那里截断（"负责人：张三 学号：2023"）
_FIELD_STOP = re.compile(
    r"(?:项目名称|作品名称|项目负责人|团队负责人|指导老师姓名|指导教师姓名|"
    r"指导老师|指导教师|联系电话|负责人电话|负责人|学号|学院|专业|电话|"
    r"手机|姓名|申请人|作品|项目|成员|队员|联系方式|签字|签名)\s*[:：]"
)


def _first_match(text, labels):
    """在文本里找"标签：值"，返回值。

    三个必须处理的坑：
    1. "负责人电话"里含"负责人"，短标签会误命中 → 长标签优先 + 负向先行；
    2. "负责人姓名：张三"这类写法要吞掉"姓名"后缀；
    3. 值里可能接着下一个字段 → 遇到下一个标签就截断。
    """
    for lab in sorted(labels, key=len, reverse=True):
        m = re.search(
            re.escape(lab) + r"(?:姓名)?(?!电话|手机|联系方式|签字|签名)\s*[:：]?\s*([^\n\r，,；;]+)",
            text,
        )
        if not m:
            continue
        v = m.group(1).strip(" :：\t\u3000")
        cut = _FIELD_STOP.search(v)
        if cut:
            v = v[:cut.start()].strip(" :：\t\u3000")
        if v:
            return v
    return ""


def _is_person(s):
    """2-4 字中文人名。"""
    return bool(re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", str(s).strip()))


def _clean_phone(s):
    m = re.search(r"1[3-9]\d{9}", str(s))
    return m.group(0) if m else ""


def _split_members(s):
    """把"张三、李四、王五"拆成单人列表，去掉人数/职称括号。"""
    if not s:
        return []
    s = re.sub(r"[（(].*?[）)]", "", str(s))
    s = re.sub(r"共\s*\d+\s*人", "", s)
    parts = re.split(r"[、,，;；/\s]+", s)
    out = []
    for p in parts:
        p = p.strip()
        if _is_person(p) and p not in out:
            out.append(p)
    return out


def _extract_from_docx(path, cfg):
    """从 Word 申报表提取字段：先表格（最可靠），再段落兜底。"""
    from docx import Document
    info = {"project": "", "head": "", "phone": "", "college": "",
            "teacher": "", "members": [], "来源文件": os.path.basename(path)}
    # 打不开的损坏文件交给 collect_forms 统一标注"读取失败"，
    # 不能在这里返回空字典，否则会静默生成一行空白数据。
    doc = Document(path)

    # 段落文字：项目名/负责人/电话/学院/教师
    para_text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    info["project"] = _first_match(para_text, _LABELS["project"])
    info["head"] = _first_match(para_text, _LABELS["head"])
    info["phone"] = _clean_phone(_first_match(para_text, _LABELS["phone"]))
    info["college"] = _first_match(para_text, _LABELS["college"])
    info["teacher"] = _first_match(para_text, _LABELS["teacher"])

    # 表格：键值行 + 成员明细表
    for table in doc.tables:
        rows = [[c.text.strip() for c in row.cells] for row in table.rows]
        for row in rows:
            for i, cell in enumerate(row):
                if i + 1 >= len(row):
                    continue
                value = row[i + 1].strip()
                if not value:
                    continue
                key = cell.strip()
                if key in _LABELS["project"] and not info["project"]:
                    info["project"] = value
                elif (any(k in key for k in _LABELS["head"])
                      and not any(x in key for x in ("电话", "手机", "联系方式"))
                      and not info["head"]):
                    # "负责人电话"必须留给下面的电话分支，不能在这里被 elif 吞掉
                    if _is_person(value):
                        info["head"] = value
                elif any(k in key for k in _LABELS["phone"]) and not info["phone"]:
                    info["phone"] = _clean_phone(value)
                elif key in _LABELS["college"] and not info["college"]:
                    info["college"] = value
                elif any(k in key for k in _LABELS["teacher"]) and not info["teacher"]:
                    for part in _split_members(value):
                        info["teacher"] = part
                        break
                elif any(k in key for k in _LABELS["member"]):
                    for m in _split_members(value):
                        if m not in info["members"]:
                            info["members"].append(m)

        # 成员明细表：表头含 姓名/学号/电话，逐行是成员
        header_idx = None
        col = {}
        for ri, row in enumerate(rows):
            if any("姓名" in c for c in row) and any("学号" in c for c in row):
                header_idx = ri
                for ci, c in enumerate(row):
                    if c:
                        col[c] = ci
                break
        if header_idx is not None:
            def cix(*keys):
                for k in keys:
                    for name, idx in col.items():
                        if k in name:
                            return idx
                return None
            c_name = cix("姓名")
            c_phone = cix("电话", "联系电话")
            for row in rows[header_idx + 1:]:
                def get(c):
                    return row[c].strip() if c is not None and c < len(row) else ""
                name = get(c_name)
                if not _is_person(name):
                    continue
                if name not in info["members"]:
                    info["members"].append(name)
                if not info["phone"]:
                    info["phone"] = _clean_phone(get(c_phone))
                if not info["head"]:
                    # 明细表里第一个人常是负责人，但不确定，先留空让人工判断更保险
                    pass
    return info


# 表格式申报表（学校 PDF）里的非人名词：表头、性别、职称、单位后缀
_NOT_PERSON = {
    "姓名", "性别", "电话", "职称", "单位", "学院", "学院、班级", "申报者",
    "合作者", "集体作品", "个人作品", "指导老师", "指导教师", "联系电话",
    "联系方式", "男", "女", "类别", "作品名称", "项目名称", "申报者姓名",
}
_TITLE_WORDS = ("讲师", "副教授", "教授", "助教", "研究员", "工程师", "高级")
_ORG_SUFFIX = ("大学", "学院", "学校", "研究院", "公司", "中心")


def _extract_table_text(text):
    """解析表格式申报表文本（标签独占一行、值在下一行）。

    学校 PDF 申报表不是"姓名：张三"，而是：
        姓名 / 性别 / 学院、班级 / 电话
        申报者
        张三
        男
        示例学院信息2602
        13800138000
        合作者
        李四
        ...
    用手机号当锚点往前找人名，能稳定区分申报者/合作者，并自动跳过
    指导教师表里的职称/单位词。返回 None 表示不像这种表格式，交给旧逻辑。
    """
    lines = [re.sub(r"\s+", " ", x).strip() for x in (text or "").splitlines() if x.strip()]
    phones = [i for i, line in enumerate(lines) if re.search(r"1[3-9]\d{9}", line)]
    if len(phones) < 2:
        return None

    info = {"project": "", "head": "", "phone": "", "college": "",
            "teacher": "", "members": []}

    # 项目名：作品名称/项目名称 后面第一个不像表头的非空行
    # .doc 提取后"作品名称"可能粘在上一行长尾（"...申报表作品名称"），用 endswith
    for i, line in enumerate(lines):
        if line in ("作品名称", "项目名称") or line.endswith(("作品名称", "项目名称")):
            for nxt in lines[i + 1:i + 4]:
                if nxt and nxt not in _NOT_PERSON and not re.match(r"^[（(]", nxt):
                    info["project"] = nxt
                    break
            break

    # 指导教师表起点：出现"指导老师/指导教师"且其后 5 行内有"职称"
    teacher_start = None
    for i, line in enumerate(lines):
        if line in ("指导老师", "指导教师") and "职称" in lines[i + 1:i + 6]:
            teacher_start = i
            break

    seen = set()
    for i in phones:
        phone = re.search(r"1[3-9]\d{9}", lines[i]).group(0)
        name, role = "", ""
        for j in range(i - 1, max(-1, i - 10), -1):
            s = lines[j]
            if len(s) > 4 or any(s.endswith(x) for x in _ORG_SUFFIX):
                continue
            if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", s) and s not in _NOT_PERSON \
                    and not any(t in s for t in _TITLE_WORDS):
                name = s
                for k in range(j - 1, max(-1, j - 5), -1):
                    if lines[k] in ("申报者", "合作者"):
                        role = lines[k]
                        break
                break
        if not name or name in seen:
            continue
        if teacher_start is not None and i > teacher_start:
            if not info["teacher"]:
                info["teacher"] = name
            continue
        seen.add(name)
        if role == "申报者" and not info["head"]:
            info["head"], info["phone"] = name, phone
        elif info["head"] and name not in info["members"]:
            info["members"].append(name)

    if not info["head"] and not info["members"]:
        return None
    return info


def _extract_from_text(path, cfg, ext, text=None):
    """从 PDF / 图片提取：文字层优先，否则 OCR。text 可复用识别阶段的缓存。"""
    info = {"project": "", "head": "", "phone": "", "college": "",
            "teacher": "", "members": [], "来源文件": os.path.basename(path)}
    if text is None:
        text = extractor.extract_text(path) or ""
    if not text.strip():
        return info
    # 学校表格式 PDF 优先（能拿到成员，普通"标签：值"匹配拿不到）
    table = _extract_table_text(text)
    if table:
        for k, v in table.items():
            if v:
                info[k] = v
        return info
    info["project"] = _first_match(text, _LABELS["project"])
    info["head"] = _first_match(text, _LABELS["head"])
    info["phone"] = _clean_phone(_first_match(text, _LABELS["phone"]))
    info["college"] = _first_match(text, _LABELS["college"])
    info["teacher"] = _first_match(text, _LABELS["teacher"])
    return info


def extract_form(path, cfg, text=None):
    """提取单个申报表的结构化字段。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return _extract_from_docx(path, cfg)
    return _extract_from_text(path, cfg, ext, text=text)


def is_form(path, text=None):
    """是否申报表。内容优先，文件名只在正文读不出时兜底。"""
    return docclass.is_form(path, text)


def _quality_of(info, item=None):
    """申报表字段质量门槛：正文碎片 / 低置信且无人员字段，一律不得进汇总表。

    2026-12-03 真实样本实测：策划书正文被误判「申报表·低」后，
    抽出 project='、参与时间、个人职责…'、teacher='时间、案例维护…'。
    若放任，① 会生成一张看着正常的垃圾汇总表，污染 ② 查重与 ③ 词表。
    """
    reasons = []
    conf = (item or {}).get("confidence", "")
    project = str(info.get("project") or "").strip()
    head = str(info.get("head") or "").strip()
    phone = str(info.get("phone") or "").strip()
    members = info.get("members") or []
    if info.get("error"):
        reasons.append(str(info["error"]))
    if len(project) < 2:
        reasons.append("未提取到作品名称")
    if project[:1] in "、，,；;：:。|" or project.count("、") >= 3:
        reasons.append("作品名称疑似正文碎片")
    if any(w in project for w in ("个人职责", "参与时间", "使用工具",
                                  "效益评估", "服务平台管理")):
        reasons.append("作品名称疑似正文碎片")
    if head and not textclean.is_person(head):
        reasons.append("负责人不像人名")
    if conf == "低" and not (head or phone or members):
        reasons.append("低置信申报表且没有任何人员字段")
    return {"valid": not reasons, "reasons": reasons}


def collect_forms(folder, output_root=None, progress=None, reg=None, rejected=None):
    """扫描文件夹里所有申报表，返回结构合格的提取结果。

    内容判定为准，文件名乱也能进汇总表；读取统一走 registry，避免重复 OCR。
    rejected：可选列表，收集被质量门槛拦下的文件，供前端显式提示人工确认。
    """
    reg = reg or registry_mod.build(folder, output_root)
    forms = []
    files = []
    candidates = reg.supported
    total = len(candidates)
    for i, path in enumerate(candidates):
        if progress:
            progress(f"识别文件类型 {i + 1}/{total}：{os.path.basename(path)}")
        try:
            item = reg.analyze(path)
        except Exception:
            continue
        if item["kind"] == "申报表":
            files.append((path, item["text"], item))

    cfg = {}
    for i, (path, text, aitem) in enumerate(sorted(files, key=lambda x: x[0])):
        if progress:
            progress(f"读取申报表 {i + 1}/{len(files)}：{os.path.basename(path)}")
        try:
            info = extract_form(path, cfg, text=text)
        except Exception as e:
            # 单个损坏文件不能中断整批，也不能静默变成一行空白数据
            info = {"project": "", "head": "", "phone": "", "college": "",
                    "teacher": "", "members": [], "来源文件": os.path.basename(path),
                    "error": f"读取失败：{e}"}
        # 项目名兜底：先读正文，再退到文件名
        if not info["project"]:
            info["project"] = docclass.project_name(text or "")
        if not info["project"]:
            base = os.path.splitext(os.path.basename(path))[0]
            info["project"] = re.sub(r"^\d+[_.\s-]*", "", base).replace("申报表", "").replace("报名表", "").strip(" \u3000_-")
        if info.get("error"):
            info["project"] = "【读取失败，请人工填写】" + info["project"]
        q = _quality_of(info, aitem)
        if not q["valid"]:
            if rejected is not None:
                rejected.append({"文件": os.path.basename(path),
                                 "项目": str(info.get("project", ""))[:60],
                                 "原因": "；".join(q["reasons"])})
            continue
        forms.append(info)
    return forms


def build_summary(forms, out_path, template=None, overflow=None):
    """生成汇总表 Excel。template 为已有汇总表路径时，在其副本上追加填写。

    overflow: 可选列表，收集因列数不足没写进去的成员，交给前端提示人工补。
    """
    # 防御：调用方即使绕过了 collect_forms 的门槛，也不许拿正文碎片生成汇总表
    usable = []
    for f in forms:
        p = str(f.get("project") or "").strip()
        if f.get("error") or len(p) < 2 or p[:1] in "、，,；;：:。|" or p.count("、") >= 3:
            continue
        if any(w in p for w in ("个人职责", "参与时间", "使用工具",
                                "效益评估", "服务平台管理")):
            continue
        usable.append(f)
    if not usable:
        raise ValueError("没有结构完整的申报表可用于生成汇总表"
                         "（字段疑似正文碎片或类型低置信）；请人工确认申报表，"
                         "或先执行「整理归一化」")
    forms = usable
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    if template and os.path.isfile(template):
        wb = load_workbook(template)
        ws = wb.worksheets[0]
        # 找表头行与列映射
        header_row, colmap = None, {}
        for ri, row in enumerate(ws.iter_rows(values_only=True), start=1):
            vals = [str(v).strip() if v is not None else "" for v in row]
            if "负责人" in vals and ("作品名称" in vals or "项目名称" in vals):
                header_row = ri
                for i, v in enumerate(vals):
                    if v:
                        colmap[v] = i
                break
        if header_row is None:
            wb = None  # 模板没识别到表头，退回标准表
            header_row = 1
        else:
            def find_col(*keys):
                # 先精确匹配，再包含匹配，避免"负责人"误命中"负责人电话"
                for k in keys:
                    for name, idx in colmap.items():
                        if name == k:
                            return idx
                for k in keys:
                    for name, idx in colmap.items():
                        if k in name:
                            return idx
                return None
            # 键用表单字段名（英文），值与模板列序号对应
            # 负责人列要排除"负责人电话"，否则会把电话列当姓名列
            head_col = None
            for name, idx in colmap.items():
                if "负责人" in name and "电话" not in name and "手机" not in name:
                    head_col = idx
                    break
            mapping = {
                "project": find_col("作品名称", "项目名称"),
                "head": head_col,
                "phone": find_col("负责人电话", "联系电话", "电话"),
                "college": find_col("学院"),
                "teacher": find_col("指导教师", "指导老师"),
                "_seq": find_col("序号"),
            }
            member_pairs = [
                (int(re.search(r"\d+", name).group()) if re.search(r"\d+", name) else 99, idx)
                for name, idx in colmap.items() if "队员" in name
            ]
            member_cols = [idx for _, idx in sorted(member_pairs)]
    else:
        wb = None

    source_col = None
    if wb is None:
        header_row = 1
        wb = Workbook()
        ws = wb.active
        ws.title = "汇总表"
        ws.append(STANDARD_COLUMNS)
        head_font = Font(bold=True, color="FFFFFF")
        head_fill = PatternFill("solid", fgColor="4472C4")
        for c in ws[1]:
            c.font = head_font
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        std = {name: i for i, name in enumerate(STANDARD_COLUMNS)}
        mapping = {
            "project": std["作品名称"],
            "head": std["负责人"],
            "phone": std["负责人电话"],
            "college": std["所属学院"],
            "teacher": std["指导教师"],
        }
        member_cols = [std[f"队员{i}"] for i in range(1, 11)]
        source_col = std["来源文件"]
        mapping["_seq"] = std["序号"]
    else:
        # 模板里若有"来源"列也填上，没有就跳过
        for name, idx in colmap.items():
            if "来源" in name or "文件" in name:
                source_col = idx
                break

    # 追加每个项目一行（不覆盖模板里已有的数据行）
    seq_start = max(0, ws.max_row - header_row)
    for n, form in enumerate(forms, start=1):
        row = {}
        for field, col_idx in mapping.items():
            if col_idx is None or field == "_seq":
                continue
            row[col_idx] = form.get(field, "")
        # 序号：标准表和带序号列的模板都续着已有行填，不从 1 覆盖旧数据
        if mapping.get("_seq") is not None:
            row[mapping["_seq"]] = seq_start + n
        # 来源文件
        if source_col is not None:
            row[source_col] = form.get("来源文件", "")
        members = form.get("members", [])
        for mi, member in enumerate(members):
            if mi < len(member_cols):
                row[member_cols[mi]] = member
        if overflow is not None and len(members) > len(member_cols):
            overflow.append({
                "项目": form.get("project", ""), "来源": form.get("来源文件", ""),
                "未写入成员": members[len(member_cols):],
            })
        if not row:
            continue
        max_col = max(row.keys())
        values = [row.get(i, "") for i in range(max_col + 1)]
        ws.append(values)

    # 列宽美化
    for col in ws.columns:
        letter = col[0].column_letter
        ws.column_dimensions[letter].width = 18
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------------------
# 已有汇总表：核对模式（绝不覆盖原件）
# ---------------------------------------------------------------------------

def find_summary(folder, output_root=None):
    """找材料文件夹里已有的汇总表 Excel，返回路径；没有返回空串。

    规则与 dedup._read_summary 保持一致：文件名含“汇总”，排除申报表/报名表、
    临时文件和我们自己的核对报告。优先根目录、优先名为“汇总表”的文件。
    """
    candidates = []
    for root, _, files in extractor.source_walk(folder, output_root):
        for fn in files:
            if not fn.lower().endswith((".xlsx", ".xls")) or fn.startswith("~$"):
                continue
            path = os.path.join(root, fn)
            # 表头/内容说了算；文件名带"汇总"只是内容不兼容时的兜底
            if not docclass.is_summary(path):
                continue
            candidates.append(path)
    if not candidates:
        return ""

    def score(p):
        rel = os.path.relpath(p, folder)
        fn = os.path.basename(p)
        return (rel.count(os.sep), 0 if "汇总表" in fn else 1, -os.path.getmtime(p))

    return sorted(candidates, key=score)[0]


def find_all_summaries(folder, output_root=None):
    """找所有汇总表（主表 + 附加汇总表），供权威词表一次收全。"""
    found = []
    for root, _, files in extractor.source_walk(folder, output_root):
        for fn in files:
            if not fn.lower().endswith((".xlsx", ".xls")) or fn.startswith("~$"):
                continue
            path = os.path.join(root, fn)
            if docclass.is_summary(path):
                found.append(path)
    return found


def read_summary_rows(path):
    """读汇总表数据行：[{project, head, phone, college, teacher, members}]。

    统一走 tablemap：有表头、无表头、学院自定义表头、列顺序变化都支持，
    与查重模块共用同一套规则，不再各写一份白名单。
    """
    from openpyxl import load_workbook
    from . import tablemap

    rows = []
    wb = load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        layout = tablemap.detect(ws)
        if layout["mode"] == "none":
            continue
        part, _ = tablemap.read_rows(ws, layout)
        rows.extend(part)
    try:
        wb.close()
    except Exception:
        pass
    return rows


def _norm(s):
    """项目名归一化：统一走清洗层的比对键（兼容旧调用）。"""
    return textclean.compare_key(s)


def check_summary(forms, summary_path, out_report=None):
    """逐项核对“申报表 → 已有汇总表”，返回差异结果，不改动汇总表原件。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    result = {
        "mode": "check", "summary": summary_path, "form_count": len(forms),
        "summary_count": 0, "rows": [], "missing": [], "extra": [],
        "issue_count": 0, "report": "", "error": "",
    }
    try:
        srows = read_summary_rows(summary_path)
    except Exception as e:
        result["error"] = "汇总表读取失败：" + str(e)
        if out_report:
            write_check_report(result, out_report)
            result["report"] = out_report
        return result
    if not srows:
        result["error"] = ("汇总表一行都没读出来：表头或列格式不兼容（也尝试了按列内容推断）。"
                           "本次核对结果不可信，请人工确认列对应关系或先用「整理归一化」规范材料。")
        if out_report:
            write_check_report(result, out_report)
            result["report"] = out_report
        return result

    result["summary_count"] = len(srows)
    used = set()
    for form in forms:
        fp = form.get("project", "")
        key = _norm(fp)
        idx = None
        if key:
            for i, r in enumerate(srows):
                if i not in used and _norm(r["project"]) == key:
                    idx = i
                    break
        if idx is None and form.get("head"):
            head_key = textclean.norm_name(form["head"])
            for i, r in enumerate(srows):
                if i not in used and r["head"] and textclean.norm_name(r["head"]) == head_key:
                    idx = i
                    break
        if idx is None:
            result["missing"].append(fp)
            result["rows"].append({
                "项目": fp, "状态": "汇总表缺失", "差异": [],
                "来源": form.get("来源文件", ""), "汇总表项目": "",
            })
            continue

        used.add(idx)
        r = srows[idx]
        diffs = []
        for field, label in (("head", "负责人"), ("phone", "负责人电话"),
                             ("college", "所属学院"), ("teacher", "指导教师")):
            exp = textclean.clean_display(form.get(field, "") or "")
            act = textclean.clean_display(r.get(field, "") or "")
            if field == "phone":
                exp = textclean.norm_phone(exp) or exp
                act = textclean.norm_phone(act) or act
            # 比对用归一化键（空格/全半角/标点差异不算错误），报告里仍展示原文。
            # 错别字不会因此被「修好」，仍会作为差异交人确认。
            if exp and act and textclean.compare_key(exp) != textclean.compare_key(act):
                diffs.append({"字段": label, "申报表": exp, "汇总表": act, "说明": ""})
            elif exp and not act:
                diffs.append({"字段": label, "申报表": exp, "汇总表": "（空）", "说明": "汇总表漏填"})

        exp_members = [m for m in form.get("members", []) if m]
        act_members = r["members"]
        exp_keys = {textclean.norm_name(m) for m in exp_members}
        act_keys = {textclean.norm_name(m) for m in act_members}
        miss_m = [m for m in exp_members if textclean.norm_name(m) not in act_keys]
        extra_m = [m for m in act_members if exp_keys and textclean.norm_name(m) not in exp_keys]
        if miss_m or extra_m:
            note = []
            if miss_m:
                note.append("汇总表缺少：" + "、".join(miss_m))
            if extra_m:
                note.append("汇总表多出：" + "、".join(extra_m))
            diffs.append({
                "字段": "团队成员", "申报表": "、".join(exp_members),
                "汇总表": "、".join(act_members) or "（空）", "说明": "；".join(note),
            })
        result["rows"].append({
            "项目": fp, "状态": "有差异" if diffs else "一致", "差异": diffs,
            "来源": form.get("来源文件", ""), "汇总表项目": r["project"],
        })

    result["extra"] = [r["project"] for i, r in enumerate(srows) if i not in used]
    result["issue_count"] = (len(result["missing"]) + len(result["extra"])
                             + len([r for r in result["rows"] if r["差异"]]))
    if out_report:
        write_check_report(result, out_report)
        result["report"] = out_report
    return result


def write_check_report(result, out_path):
    """把核对结果写成 Excel：总览 + 差异明细，差异行标红。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = Workbook()
    ws = wb.active
    ws.title = "核对总览"
    ws.append(["作品名称", "状态", "差异字段", "来源申报表", "汇总表项目"])
    red = PatternFill("solid", fgColor="FEE2E2")
    green = PatternFill("solid", fgColor="DCFCE7")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center")
    for row in result.get("rows", []):
        ws.append([row["项目"], row["状态"],
                   "、".join(d["字段"] for d in row["差异"]),
                   row["来源"], row["汇总表项目"]])
        fill = green if row["状态"] == "一致" else red
        for c in ws[ws.max_row]:
            c.fill = fill
    for name in result.get("missing", []):
        ws.append([name, "汇总表缺失", "", "", ""])
        for c in ws[ws.max_row]:
            c.fill = red
    for name in result.get("extra", []):
        ws.append([name, "汇总表多出", "", "", ""])
        for c in ws[ws.max_row]:
            c.fill = red
    if result.get("error"):
        ws.append([result["error"], "读取失败", "", "", ""])
        for c in ws[ws.max_row]:
            c.fill = red

    detail = wb.create_sheet("差异明细")
    detail.append(["作品名称", "字段", "申报表", "汇总表", "说明"])
    for c in detail[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
    for row in result.get("rows", []):
        for d in row["差异"]:
            detail.append([row["项目"], d["字段"], d["申报表"], d["汇总表"], d["说明"]])
            for c in detail[detail.max_row]:
                c.fill = red
    for sheet in (ws, detail):
        for col in sheet.columns:
            sheet.column_dimensions[col[0].column_letter].width = 22
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    wb.save(out_path)
    return out_path
