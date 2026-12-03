# -*- coding: utf-8 -*-
"""材料整理归一化：把命名混乱的材料整理成统一结构，供后续查重/脱敏直接使用。

设计原则：
- 只复制，绝不修改或删除原件。
- 类型判定以「正文开头」为准，文件名只做兜底 —— 群里发的文件名毫无规律。
- 整理后的命名兼容下游：申报类统一叫「申报表」，策划/计划/报告类统一叫「策划书」。
- 低置信度（只能靠文件名猜）的文件单独标出，人工核对，不冒充准确结果。
"""
import os
import re
import shutil
import tempfile
import difflib
import zipfile

from . import extractor

# 2026-12-03 入口重构（第 15 节实测）：类型判定统一走 docclass，老正则只兜底；
# 项目/负责人/成员/电话等字段优先用已有汇总表校准，不从正文句子里瞎猜。

# 正文类型标记（按优先级），只要出现在开头 1500 字内就算。
# 注意：学校文档里「项 目 书」「技 术 文 档」常在字间夹空格，先去空格再匹配。
TYPE_RULES = [
    ("申报表", re.compile(r"作品申报书|作品申报表|项目申报书|项目申报表|申报者(?:（代表）|\(代表\))?姓名|挑战杯.*申报书")),
    ("策划书", re.compile(r"项目计划书|项目策划书|创业计划书|策划书|计划书|方案书")),
    ("报告书", re.compile(r"竞赛报告|研究报告书|项目研究报告|作品报告|设计报告|项目书|作品文档|技术文档|论文")),
]

# 文件名兜底标记（置信度=低）
FILENAME_TYPE_RULES = [
    ("申报表", re.compile(r"申报表|申报书")),
    ("策划书", re.compile(r"策划书|计划书|方案书|策划")),
    ("报告书", re.compile(r"报告书|作品文档|项目书|研究报告|论文|技术文档")),
]

# 通用院系名词典：用于识别任意院校的材料，与任何具体学校无关
COLLEGE_RE = re.compile(
    r"人工智能学院|自动化学院|人工智能院|自动化院|自院|通院|函院|"
    r"计算机学院|通信学院|电子学院|机械学院|理学院|管理学院|外国语学院|"
    r"人文学院|马克思主义学院|经济学院|xx学院"
)
PHONE_RE = re.compile(r"1[3-9]\d{9}")
NAME_RE = r"([\u4e00-\u9fa5]{2,4})"


def _clean_value(v):
    """清理提取出的字段值：去引号、书名号、尾部标点、多余空白。"""
    if not v:
        return ""
    v = str(v).strip()
    v = v.strip("：: \t　")
    v = re.sub(r"^[《\"'“”‘’\s]+|[《\"'“”‘’\s]+$", "", v)
    v = re.sub(r"[，,。；;：:]+$", "", v)
    return v.strip()


def classify(text, filename):
    """返回 (类型, 置信度)。类型：申报表/策划书/报告书/汇总表/其他。"""
    fn = os.path.basename(filename)
    raw = (text or "")[:1500]
    # 去空白后匹配（应对「项 目 书」「技 术 文 档」这种字间空格）
    compact = re.sub(r"\s+", "", raw)
    for typ, rx in TYPE_RULES:
        if rx.search(compact):
            return typ, "高"
    # 正文没命中再看文件名（低置信度）
    fn_compact = re.sub(r"\s+", "", fn)
    for typ, rx in FILENAME_TYPE_RULES:
        if rx.search(fn_compact):
            return typ, "低"
    if "汇总" in fn:
        return "汇总表", "低"
    # 完全没标记但正文有实质内容：按作品文档（报告书）处理，标低置信度提醒核对
    if len(compact) > 100:
        return "报告书", "低"
    return "其他", "低"


def extract_fields(text, filename):
    """从正文提取项目名/负责人/成员/学院/电话，失败时用文件名兜底。"""
    text = text or ""
    info = {"project": "", "head": "", "members": [], "college": "", "phone": ""}

    # 项目名：正文优先（兼容字间空格「项 目 名 称」）
    compact = re.sub(r"(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5])", "", text[:3000])
    m = re.search(r"(?:作品名称|项目名称|项目全称)\s*[:：]\s*([^\n\r，,；;]{2,80})", compact)
    if m:
        info["project"] = _clean_value(m.group(1))

    # 负责人：兼容 项目负责人/申报者姓名/申报者(代表)姓名/负责人
    m = re.search(r"(?:项目负责人|申报者姓名|申报者\s*（代表）\s*姓名|负责人姓名|项目主持人)\s*[:：]?\s*" + NAME_RE, text)
    if not m:
        m = re.search(r"(?:申报者|申报人|负责人)\s*[:：]\s*" + NAME_RE, text)
    if m:
        info["head"] = m.group(1)

    # 成员：项目成员 / 团队成员 / 申报成员 / 成员名称 / 合作者
    m = re.search(r"(?:项目成员|团队成员|申报成员|成员名称|成员|合作者)\s*[:：]\s*([^\n\r]{2,250})", text)
    if m:
        parts = re.split(r"[、,，;；\s]{1,}", m.group(1).strip())
        parts = [_clean_value(p) for p in parts]
        info["members"] = [p for p in parts if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", p)]

    # 电话：出现最多的那个（负责人电话通常在前面）
    phones = PHONE_RE.findall(text)
    if phones:
        info["phone"] = phones[0]

    # 学院：正文或文件名
    m = COLLEGE_RE.search(text[:800]) or COLLEGE_RE.search(filename)
    if m:
        info["college"] = m.group(0)

    # 项目名兜底：文件名清理
    if not info["project"]:
        info["project"] = project_from_filename(filename)
    return info


def project_from_filename(filename):
    """从混乱文件名里猜项目名：去掉附件前缀、学院、类型词、人名、编号等。"""
    base = os.path.splitext(os.path.basename(filename))[0]
    base = re.sub(r"^\d+[_\-.\s]*", "", base)
    base = re.sub(r"^(?:附件\s*[2二]?\s*[:：_\-]?\s*)", "", base)
    base = re.sub(r"科技发明制作类\s*[+＋]\s*(?:集体|个人)\s*[+＋]\s*", "", base)
    base = re.sub(r"\s*[+＋]\s*", "_", base)
    parts = [p.strip() for p in re.split(r"_|\s{2,}|[—–-]{2,}|[，,]\s*", base) if p.strip()]
    # 去掉纯人名、学院、类型词、作品文档等噪音
    junk = re.compile(r"^(?:[\u4e00-\u9fa5]{2,4}|.*学院.*|.*院$|申报书|申报表|策划书|计划书|作品文档|挑战杯|副本|\(1\)|（1）)$")
    parts = [p for p in parts if not junk.fullmatch(p)]
    parts = [p for p in parts if not COLLEGE_RE.fullmatch(p)]
    if not parts:
        return os.path.splitext(os.path.basename(filename))[0][:40]
    # 取最长的一段（通常就是项目名）
    return max(parts, key=len)[:60]


def project_key(name):
    """项目归并键：去标点空白，全角转半角，用于把同项目的多份材料分到一组。"""
    s = str(name or "").lower()
    s = re.sub(r"[\s《》“”‘’\"'（）()\[\]【】_—–\-+＋.,，。:：;；!！?？]", "", s)
    return s


def safe_extract(zip_path, dst):
    """解压 zip，防目录穿越。返回解压出的根目录。

    注意：zip 里可能只有一份文件（群里常见"就压一个申报书"），
    这时不能把那个文件名当成"顶层目录"返回，否则后续 isdir() 会失败。
    """
    with zipfile.ZipFile(zip_path) as zf:
        names = [n for n in zf.namelist() if not n.endswith("/")]
        for n in names:
            if n.startswith("/") or ".." in n.split("/"):
                raise ValueError(f"压缩包内路径不安全：{n}")
        tops = set(n.split("/")[0] for n in names)
        only = next(iter(tops)) if len(tops) == 1 else None
        # 只有"顶层确实是个目录"（存在 顶层/xxx 这种条目）才算单一顶层目录
        if only and any(n.startswith(only + "/") for n in names):
            zf.extractall(dst)
            result = os.path.join(dst, only)
            if os.path.isdir(result):
                return result
        zf.extractall(dst)
        return dst


def _summary_rank(path, root):
    """汇总表排序：越靠外层、数据行越多越像主汇总表。数值越小越优先。"""
    rel = os.path.relpath(path, root)
    depth = rel.count(os.sep)
    try:
        from . import summary_form
        rows = len(summary_form.read_summary_rows(path))
    except Exception:
        rows = 0
    return (depth, -rows)


def _summary_index(source, note=None):
    """读主汇总表，建「项目名 → 权威字段」索引，供整理时校准文件归属。

    真实样本实测：17 个项目名能匹配 12/13 份正文，远好于从正文句子里
    猜项目名（老规则会把「项目成员：张三」也截进项目名）。
    """
    from . import summary_form, textclean
    cands = []
    for root, dirs, names in os.walk(source):
        dirs[:] = [d for d in dirs if d not in extractor.ARTIFACT_DIRS]
        for fn in names:
            if fn.startswith("~$"):
                continue
            if os.path.splitext(fn)[1].lower() in (".xlsx", ".xls"):
                cands.append(os.path.join(root, fn))
    cands.sort(key=lambda p: _summary_rank(p, source))
    rows, used = [], ""
    for p in cands:
        try:
            part = summary_form.read_summary_rows(p)
        except Exception:
            continue
        if part:
            rows, used = part, p
            break
    index = []
    for r in rows:
        key = textclean.compare_key(r.get("project", ""))
        if not key:
            continue
        segs = [textclean.compare_key(s) for s in
                re.split(r"[—–\-－_、，,；;：:（）()]+", str(r.get("project", "")))]
        index.append((key, [s for s in segs if len(s) >= 8], r))
    if note and rows:
        note("已读取主汇总表 %d 行，用于校准项目与负责人" % len(rows))
    return {"rows": rows, "index": index, "path": used}


def _match_summary(candidate, idx):
    """把文件名 / 正文项目名匹配到汇总表某一行；歧义时宁可不匹配。"""
    from . import textclean
    if not candidate or not idx.get("index"):
        return None
    k = textclean.compare_key(str(candidate))
    if not k:
        return None
    best, second, best_score = None, 0.0, 0.0
    for key, segs, row in idx["index"]:
        if key in k or k in key:
            score = 1.0
        elif any(s and s in k for s in segs):
            score = 0.9
        else:
            m = difflib.SequenceMatcher(None, k, key).find_longest_match(
                0, len(k), 0, len(key))
            score = 0.75 if m.size >= 12 else 0.0
        if score > best_score:
            second, best_score, best = best_score, score, row
        elif score > second:
            second = score
    if best is None or best_score < 0.6 or best_score <= second:
        return None
    return best


def normalize(folder, out_root, progress=None, by_college=False):
    """整理材料。folder 可以是文件夹或 zip 文件；out_root 是输出根目录。

    返回 {"dir": 整理目录, "report": 对照表, "items": [...], "projects": N,
          "unclear": N, "extracted": 解压目录或""}
    """
    def note(msg):
        if progress:
            progress(msg)

    source = os.path.abspath(folder)
    input_path = source
    is_zip = os.path.isfile(source) and source.lower().endswith(".zip")
    extracted = ""
    if is_zip:
        note("检测到压缩包，正在解压…")
        # 解压缓存放系统临时目录，绝不放 out_root ——
        # 否则会被 source_walk 的"跳过输出目录"逻辑整个过滤，整理出 0 份。
        target = tempfile.mkdtemp(prefix="tzb_norm_")
        extracted = safe_extract(source, target)
        source = extracted
    if not os.path.isdir(source):
        raise ValueError("文件夹路径无效（也不是可解压的 zip）")

    items = []
    # 整理功能不传 out_root：材料本身可能就在输出目录里（用户自由指定），
    # 这时不能因为"在输出目录内"就跳过。产物目录名过滤（ARTIFACT_DIRS）仍然生效。
    files = extractor.scan_files(source, None)
    # 汇总表（Excel）单独纳入
    for root, _, names in extractor.source_walk(source, None):
        for fn in names:
            p = os.path.join(root, fn)
            if fn.startswith("~$"):
                continue
            if fn.lower().endswith((".xlsx", ".xls")):
                # 所有 Excel 都纳入，后面按内容认汇总表；名字乱也不漏
                files.append(p)
    # P0-2（第 15 节实测）：文件夹里散落的 .zip 必须在入口展开，
    # 旧版只在脱敏接口展开，按设计流程填「整理目录」时压缩包早已被丢弃。
    # 落到本次专属临时目录，整理时复制进 tidy，避免跨批次串味。
    pack_tmp = tempfile.mkdtemp(prefix="tzb_norm_pack_")
    from . import pack
    expand_root, pack_report = pack.expand_archives(source, pack_tmp, progress=note)
    if expand_root:
        files.extend(extractor.scan_files(expand_root, None))
        for root, _, names in extractor.source_walk(expand_root, None):
            for fn in names:
                if not fn.startswith("~$") and fn.lower().endswith((".xlsx", ".xls")):
                    files.append(os.path.join(root, fn))
    # 无法解析的 .rar 原样保留进整理目录，让下游「未支持格式」清单能列出它，
    # 人工解压时不必回头翻原始包
    for p in pack.find_archives(source, None):
        if os.path.splitext(p)[1].lower() == ".rar":
            files.append(p)
    files = sorted(set(files))
    # P0-1：主汇总表是项目名/负责人/电话的权威来源，先建索引再逐份校准
    summary_idx = _summary_index(source, note)
    if expand_root:
        idx2 = _summary_index(expand_root, note)
        if len(idx2["rows"]) > len(summary_idx["rows"]):
            summary_idx = idx2
    calibrated = 0
    note(f"共发现 {len(files)} 个文件，开始逐个识别…")

    for i, path in enumerate(files, 1):
        fn = os.path.basename(path)
        ext = os.path.splitext(path)[1].lower()
        item = {
            "源文件": path, "原文件名": fn, "类型": "其他", "置信度": "低",
            "项目": "", "负责人": "", "成员": [], "学院": "", "电话": "",
            "新路径": "", "备注": "",
        }
        try:
            if ext in (".xlsx", ".xls"):
                from . import docclass
                if docclass.is_summary(path):
                    item["类型"] = "汇总表"
                    item["置信度"] = "高"
                    item["备注"] = "按 Excel 表头/内容识别为汇总表"
                else:
                    item["类型"] = "其他"
                    item["置信度"] = "低"
                    item["备注"] = "Excel 内容不像汇总表，请核对"
                item["项目"] = fn
            else:
                from . import docclass
                text = extractor.extract_text(path) or ""
                # P0-1：类型判定统一走 docclass（正文结构打分 + 文件名低置信兜底），
                # 老 TYPE_RULES 只在判不出时兜底。实测高置信 2/13 → 6/13。
                a = docclass.analyze(path, text)
                typ, conf = a["kind"], a["confidence"]
                old_typ, old_conf = classify(text, fn)
                reasons = list(a["reasons"])
                if typ == "申报表" and conf == "低":
                    # 真实样本实测：策划书正文擦边打分会被误判「申报表·低」，
                    # 进而被 ① 当成申报表生成垃圾汇总表。低置信一律不采信。
                    typ = old_typ if old_typ in ("策划书", "报告书") else "报告书"
                    reasons.append("低置信申报表不予采信，按正文归类")
                if typ == "其他":
                    typ, conf = old_typ, old_conf
                    reasons.append("内容判定未识别，老规则兜底")
                elif old_conf == "高" and conf != "高" and old_typ == typ:
                    conf = "高"
                fields = extract_fields(text, fn)
                # 用主汇总表校准项目名/负责人/成员/学院/电话（文件名 + 正文双尝试）
                hit = (_match_summary(fn, summary_idx)
                       or _match_summary(fields.get("project", ""), summary_idx))
                if not hit and summary_idx.get("index"):
                    # 第三候选：正文里出现完整项目名（文件名乱、也没有「作品名称：」标签时）。
                    # 只在唯一命中时采用，避免参考文献里提到别的项目导致错归并。
                    from . import textclean as _tc
                    tkey = _tc.compare_key(text[:1500])
                    cand = [row for key, _segs, row in summary_idx["index"]
                            if len(key) >= 8 and key in tkey]
                    if cand and all(x is cand[0] for x in cand):
                        hit = cand[0]
                if hit:
                    calibrated += 1
                    for key in ("project", "head", "members", "college", "phone"):
                        if hit.get(key):
                            fields[key] = hit[key]
                    reasons.append("项目与负责人来自主汇总表校准")
                item["类型"] = typ
                item["置信度"] = conf
                item["项目"] = fields["project"]
                item["负责人"] = fields["head"]
                item["成员"] = fields["members"]
                item["学院"] = fields["college"]
                item["电话"] = fields["phone"]
                if ext == ".doc":
                    reasons.append("老式 .doc 无法读取正文，请另存为 .docx")
                if ext == ".rar":
                    reasons.append("RAR 无法解析（本机无 unrar / 7-Zip），请人工解压后重新审核")
                if conf == "低":
                    reasons.append("低置信度，请人工核对类型")
                item["备注"] = "；".join(dict.fromkeys(reasons))[:220]
        except Exception as e:
            item["备注"] = f"读取失败：{e}"
        items.append(item)
        if i % 10 == 0 or i == len(files):
            note(f"已识别 {i}/{len(files)}")

    # 按项目归并：项目名相同视为同一项目
    groups = {}
    order = []
    for item in items:
        if item["类型"] == "汇总表":
            key = "__summary__"
        else:
            key = project_key(item["项目"]) or project_key(item["原文件名"])
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(item)

    # 项目排序（汇总表放最后）
    order.sort(key=lambda k: (k == "__summary__", k))

    stamp = datetime_stamp()
    # 整理目录放在「材料文件夹旁边」，不是输出目录里。
    # 原因：下游查重/脱敏会把输出目录当历史产物跳过；放输出目录里整理完就扫不到了。
    parent = os.path.dirname(input_path) if is_zip else os.path.dirname(os.path.abspath(folder))
    base_name = (os.path.splitext(os.path.basename(input_path))[0] if is_zip
                 else os.path.basename(os.path.abspath(folder).rstrip(os.sep)))
    tidy = os.path.join(parent, f"{base_name}_已整理_{stamp}")
    os.makedirs(tidy, exist_ok=True)

    seq = 0
    for key in order:
        group = groups[key]
        if key == "__summary__":
            # 一个 zip 里可能出现“学院总表 + 某项目自己的申报汇总表”。
            # 只能有一份当汇总表.xlsx，否则后者会把总表覆盖掉。
            best = min(group, key=lambda x: _summary_rank(x["源文件"], source))
            for item in group:
                if item is best:
                    dst = os.path.join(tidy, "汇总表.xlsx")
                    item["备注"] = "选为主汇总表（按位置和数据行数）"
                else:
                    base = os.path.splitext(os.path.basename(item["源文件"]))[0]
                    dst = os.path.join(tidy, "附加汇总表", safe_name(base) + ".xlsx")
                    item["备注"] = "附加汇总表，已保留但不参与查重"
                _copy(item, dst)
                item["新路径"] = dst
            continue
        seq += 1
        rep = group[0]
        college = safe_name(rep["学院"] or "未分学院")
        proj = safe_name(rep["项目"])
        head = safe_name(rep["负责人"])
        projdir = safe_name(f"{seq:03d}_{proj}" + (f"_{head}" if head else ""))
        base = os.path.join(tidy, college if by_college else "", projdir)
        os.makedirs(base, exist_ok=True)
        used = {}
        for item in group:
            typ = item["类型"]
            if typ == "申报表":
                newname = "申报表"
            elif typ in ("策划书", "报告书"):
                newname = "策划书"  # 兼容脱敏：策划/计划/报告统一按策划书处理
            else:
                newname = safe_name(os.path.splitext(item["原文件名"])[0])
            ext = os.path.splitext(item["原文件名"])[1]
            used[newname] = used.get(newname, 0) + 1
            if used[newname] > 1:
                newname = f"{newname}_{used[newname]}"
            dst = os.path.join(base, safe_name(newname) + ext)
            _copy(item, dst)
            item["新路径"] = dst

    report = os.path.join(tidy, "整理对照表.xlsx")
    write_report(items, report, pack_report=pack_report)
    unclear = sum(1 for x in items if x["置信度"] == "低" and x["类型"] not in ("汇总表",))
    # 展开出来的文件已全部复制进 tidy，临时目录用完即清，不占用户磁盘
    shutil.rmtree(pack_tmp, ignore_errors=True)
    return {
        "dir": tidy, "report": report, "items": items,
        "projects": seq, "unclear": unclear, "extracted": extracted,
        "pack_report": pack_report,
        "pack_warnings": [x["文件"] + "：" + x["原因"]
                          for x in pack_report["无法解析"]],
        "summary_used": summary_idx.get("path", ""),
        "calibrated": calibrated,
    }


def datetime_stamp():
    import datetime
    return datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]


def safe_name(s, fallback="未命名"):
    """清理 Windows 文件名/目录名里的非法字符与首尾空白。"""
    s = str(s or "").strip().strip(". ")
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", s)
    s = re.sub(r"_+", "_", s).strip("_ .")
    return (s or fallback)[:60]


def _copy(item, dst):
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    if os.path.abspath(item["源文件"]) != os.path.abspath(dst):
        shutil.copy2(item["源文件"], dst)


def write_report(items, path, pack_report=None):
    """整理对照表：每个文件一行，低置信度标黄，失败标红；压缩包告警单独一页。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook()
    ws = wb.active
    ws.title = "整理对照表"
    headers = ["序号", "判定类型", "置信度", "项目名", "负责人", "团队成员", "学院", "电话",
               "原文件名", "整理后路径", "备注"]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2563EB")
        c.alignment = Alignment(vertical="center")
    yellow = PatternFill("solid", fgColor="FEF3C7")
    red = PatternFill("solid", fgColor="FEE2E2")
    for i, item in enumerate(items, 1):
        ws.append([
            i, item["类型"], item["置信度"], item["项目"], item["负责人"],
            "、".join(item["成员"]), item["学院"], item["电话"],
            item["原文件名"], item["新路径"], item["备注"],
        ])
        row = ws[i + 1]
        if item["备注"].startswith("读取失败") or item["备注"].startswith("老式"):
            for c in row:
                c.fill = red
        elif item["置信度"] == "低":
            for c in row:
                c.fill = yellow
    widths = [6, 10, 8, 34, 12, 30, 18, 14, 46, 60, 36]
    from openpyxl.utils import get_column_letter
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    if pack_report and (pack_report["已展开"] or pack_report["无法解析"]
                        or pack_report["跳过条目"]):
        ws2 = wb.create_sheet("压缩包与告警")
        ws2.append(["类别", "文件 / 条目", "说明"])
        for c in ws2[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="2563EB")
        for a in pack_report["已展开"]:
            ws2.append(["已展开", a["压缩包"], "展开 %d 个文件" % a["条目数"]])
        for a in pack_report["无法解析"]:
            ws2.append(["需人工处理", a["文件"], a["原因"]])
            for c in ws2[ws2.max_row]:
                c.fill = red
        for a in pack_report["跳过条目"]:
            ws2.append(["已跳过", a.get("条目", ""), a.get("原因", "")])
        ws2.column_dimensions["A"].width = 14
        ws2.column_dimensions["B"].width = 46
        ws2.column_dimensions["C"].width = 60
    wb.save(path)
