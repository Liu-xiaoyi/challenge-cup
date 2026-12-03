# -*- coding: utf-8 -*-
"""隐私脱敏：Word 替换成 XXX；PDF / 图片 用白框遮挡并栅格化。

关键设计：
- Word：在段落和表格的 run 级别做整段重建替换，保证跨 run 的姓名也能被替换掉。
- PDF：先用 search_for 找到每个敏感词的位置画白矩形，再把页面渲染成图片重建 PDF，
  这样底层文字层被彻底抹掉，评委复制/搜索都读不到 —— 解决"贴白框仍能复制"的坑。
- 图片：OCR 拿到每个词的坐标框，命中敏感词画白矩形。
"""
import os
import re

from . import extractor
from .config import load_config, collect_fixed_words


def _build_patterns(cfg):
    """返回 (关键词列表, 正则列表) —— 关键词用于定位遮挡，正则用于兜底识别。"""
    words = collect_fixed_words(cfg)
    regexes = []
    for key in ("电话正则", "学号正则", "邮箱正则"):
        raw = cfg.get(key, "")
        if raw:
            try:
                regexes.append(re.compile(raw))
            except re.error:
                pass
    # 姓名不做全局遮挡（会误伤正文），只在字段处处理，这里交给调用方决定
    return words, regexes


def _authority_words(authority):
    """把权威词表里的精确个人信息合并成待遮挡词列表。

    注意：作品名称/项目名称不是个人信息，不在此列 —— 项目名被遮挡会破坏
    正文可读性，也容易被误认为脱敏出错。项目名只在规则快照里留档。
    """
    if not authority:
        return []
    out = []
    # 这里不要加入 "项目"：项目名参与评审，不属于需要脱敏的隐私。
    for k in ("姓名", "学号", "电话", "专业班级", "学院", "教师"):
        for w in authority.get(k, []):
            w = str(w).strip()
            if w:
                out.append(w)
    return out


def _default_regexes(cfg):
    """构造兜底正则：电话、学号（纯数字，不依赖标签）、邮箱。"""
    regexes = []
    for key in ("电话正则", "邮箱正则"):
        raw = cfg.get(key, "")
        if raw:
            try:
                regexes.append(re.compile(raw))
            except re.error:
                pass
    # 学号兜底：任何 8-12 位连续数字（正文里"学号 202301000010"没冒号也能挡）
    regexes.append(re.compile(r"\d{8,12}"))
    return regexes


def _sorted_words(words):
    """长词优先，避免短词先替换把长词切断（如“示例”先于“示例学院”）。"""
    return sorted(set(w for w in words if w), key=len, reverse=True)


def _match_term(m):
    """取正则中真正要遮挡的部分：有捕获组时只取第一个捕获组（保留“学号：”这类标签），否则取整串。"""
    if m.re.groups >= 1 and m.lastindex:
        return m.group(1)
    return m.group(0)


def _find_spans(text, words, regexes):
    """找出 text 中所有需要脱敏的 (start, end)。"""
    spans = []
    for w in words:
        start = 0
        while True:
            idx = text.find(w, start)
            if idx == -1:
                break
            spans.append((idx, idx + len(w)))
            start = idx + len(w)
    for rx in regexes:
        for m in rx.finditer(text):
            term = _match_term(m)
            pos = m.start() + m.group(0).find(term)
            spans.append((pos, pos + len(term)))
    return spans


def _make_replacer(rx):
    """生成替换函数：只替换捕获组内容，保留字段标签。"""
    def repl(m):
        term = _match_term(m)
        whole = m.group(0)
        pos = whole.find(term)
        return whole[:pos] + "XXX" + whole[pos + len(term):]
    return repl


def _cover_split(body):
    """找封面/正文分界：返回"封面最后一个 body 元素"的索引。

    Word 的"下一页"有三种真实写法，缺一就会切错导致正文泄露或封面被误挡：
    1. Ctrl+Enter 插入的分页符 w:br[@w:type=page] —— 分页符在该段内/段尾，
       该段仍属封面，返回 i；
    2. 段落属性"段前分页" w:pPr/w:pageBreakBefore —— 该段已是正文第一段，
       返回 i-1（封面到上一段为止）；
    3. 分节符 w:pPr/w:sectPr[@w:type=nextPage] —— 该段是前一节末段，
       仍属封面，返回 i。

    返回索引 i 表示 body[0..i] 是封面、body[i+1..] 是正文；找不到返回 None。
    脱敏与自检共用此函数，确保两边判定一致。
    """
    from docx.oxml.ns import qn

    for i, el in enumerate(body):
        if not el.tag.endswith("}p"):
            continue
        # 1) 段内分页符（Ctrl+Enter）：本段属封面
        if any(b.get(qn("w:type")) == "page" for b in el.findall(".//" + qn("w:br"))):
            return i
        ppr = el.find(qn("w:pPr"))
        if ppr is not None:
            # 2) 段前分页：本段属正文，封面截止到上一段
            if ppr.find(qn("w:pageBreakBefore")) is not None:
                return i - 1 if i > 0 else None
            # 3) 分节符（换页型）：本段是前一节末段，属封面
            sect = ppr.find(qn("w:sectPr"))
            if sect is not None:
                typ = sect.find(qn("w:type"))
                if typ is None or typ.get(qn("w:val")) != "continuous":
                    return i
    # body 末尾的 sectPr 是最后一节属性，不构成封面分界
    return None


def _cover_field_words(doc, split, managed=None):
    """从封面表格里提取正文专用补充词（负责人 / 成员 / 教师 / 学院）。

    为什么要单独做：正文里出现的姓名未必都在申报表/汇总表里（比如材料不齐、
    表格格式特殊），只靠权威词表会漏挡。封面表格是同一份策划书里最可靠的
    人员信息源，用它来补正文词表，既能挡全，又不会误伤别的文档。

    返回的词只用于正文，不会用于封面 —— 封面仍只挡指导教师。

    managed: 用户可控类别的白名单，形如 {"教师": [...], "学院": [...] }。
             教师、学院属于用户能在词表里手动增删的类别，必须以用户词表为准：
             用户删掉了某指导老师，就不能再从封面表格把它偷偷加回来。传 None
             表示不限制（兼容旧调用）。负责人/成员是学生姓名，用户一般不手动
             维护，仍自动提取，避免正文漏挡。
    """
    from docx.table import Table

    managed = managed or {}
    teacher_allow = managed.get("教师", None)
    college_allow = managed.get("学院", None)
    out = []
    if split is None:
        return out
    body = doc.element.body
    for el in list(body)[:split + 1]:
        if not el.tag.endswith("}tbl"):
            continue
        try:
            table = Table(el, doc)
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells]
                for i, label in enumerate(cells):
                    for value in cells[i + 1:]:
                        value = value.strip()
                        if not value:
                            continue
                        if label in ("指导教师", "指导老师"):
                            # 教师：用户词表说了算，删掉就不挡
                            if teacher_allow is not None and value not in teacher_allow:
                                continue
                            v = re.sub(r"[（(].*?[）)]", "", value)
                            for part in re.split(r"[、,，;；\s]+", v):
                                part = part.strip()
                                if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", part):
                                    out.append(part)
                        elif label in ("团队负责人", "项目负责人", "负责人",
                                       "团队成员", "成员", "姓名"):
                            v = re.sub(r"[（(].*?[）)]", "", value)
                            v = re.sub(r"共\s*\d+\s*人", "", v)
                            for part in re.split(r"[、,，;；\s]+", v):
                                part = part.strip()
                                if re.fullmatch(r"[\u4e00-\u9fa5]{2,4}", part):
                                    out.append(part)
                        elif label in ("所属学院", "学院"):
                            # 学院：用户词表说了算，删掉就不挡
                            if college_allow is not None and value not in college_allow:
                                continue
                            out.append(value)
        except Exception:
            pass
    return out


# ---------- Word ----------
def anonymize_docx(src, dst, cfg, extra_words=None, progress=None,
                   cover_words=None, graded=False, authority=None):
    """Word 脱敏。

    graded=True 时启用分级脱敏（针对策划书）：
    - 封面（第一个分页符之前，含表格）：只遮挡指导教师姓名，团队成员/学院等保留；
    - 正文（分页符之后）：严格遮挡全部敏感词。
    graded=False 时全文统一严格脱敏。
    authority: 权威词表（来自申报表/汇总表），提供精确姓名/学号/电话/专业等。
    """
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    all_words = _sorted_words(
        collect_fixed_words(cfg)
        + [w for w in (extra_words or []) if w]
        + _authority_words(authority)
    )
    # 封面只挡指导教师：固定词表里的指导老师 + 自动收集到的指导教师
    teacher_fixed = [str(w).strip() for w in cfg.get("指导老师姓名", []) if str(w).strip()]
    cover_teachers = list(teacher_fixed) + [w for w in (cover_words or []) if w]
    if authority:
        cover_teachers += authority.get("教师", [])
    # 用户手动补的"额外词"也要在封面生效：典型场景是封面有个姓名没被自动认出，
    # 用户补进额外词表，结果只挡正文、封面原样留着 —— 这里并入封面词表修掉。
    extra_terms = [str(w).strip() for w in (extra_words or []) if str(w).strip()]
    cover = _sorted_words(cover_teachers + extra_terms)

    regexes = _default_regexes(cfg)

    doc = Document(src)
    stats = {"hits": 0}

    def _replace_text(text, words, rxs):
        """返回 (替换后文本, 真实命中次数)。按词出现次数计，不按段落计。"""
        new_text = text
        n = 0
        for w in words:
            if w and w in new_text:
                n += new_text.count(w)
                new_text = new_text.replace(w, "XXX")
        for rx in rxs:
            found = rx.findall(new_text)
            if found:
                n += len(found)
                new_text = rx.sub(_make_replacer(rx), new_text)
        return new_text, n

    def para_nodes(p_el):
        """返回归属该段落的 w:t 节点：含普通 run、超链接、域；
        排除嵌套文本框里的节点（那些归属文本框自己的段落）。
        判据：节点最近的 w:p 祖先恰好是 p_el —— 保证每个 w:t 只被处理一次，
        既不会漏掉超链接文字，也不会把内层文本框内容搬到外层首节点。"""
        nodes = []
        for node in p_el.iter(qn("w:t")):
            cur = node.getparent()
            owner = None
            while cur is not None:
                if cur.tag == qn("w:p"):
                    owner = cur
                    break
                cur = cur.getparent()
            if owner is p_el:
                nodes.append(node)
        return nodes

    def replace_paragraphs_in(el, words, rxs):
        """处理 el 下所有段落：表格单元格、超链接、文本框内段落全覆盖。"""
        for p_el in el.iter(qn("w:p")):
            nodes = para_nodes(p_el)
            if not nodes:
                continue
            full = "".join(n.text or "" for n in nodes)
            if not full.strip():
                continue
            new_text, n = _replace_text(full, words, rxs)
            if n:
                stats["hits"] += n
                nodes[0].text = new_text
                for node in nodes[1:]:
                    node.text = ""

    def replace_all(words, rxs):
        replace_paragraphs_in(doc.element.body, words, rxs)
        for section in doc.sections:
            replace_paragraphs_in(section.header._element, words, rxs)
            replace_paragraphs_in(section.footer._element, words, rxs)

    if graded:
        # 找第一个分页符所在 body 元素索引
        body = doc.element.body
        split = _cover_split(body)
        if split is None:
            replace_all(all_words, regexes)  # 没有分页符就全文严格
        else:
            # 正文专用补充词：从本文档封面表格提取负责人/成员/学院/教师。
            # 教师/学院按用户词表白名单过滤，用户删掉的名字不再从封面偷偷加回。
            managed = {
                "教师": [str(w).strip() for w in cfg.get("指导老师姓名", []) if str(w).strip()],
                "学院": [str(w).strip() for w in cfg.get("学院名称", []) if str(w).strip()],
            }
            body_words = _sorted_words(all_words + _cover_field_words(doc, split, managed))
            for i, el in enumerate(body):
                in_cover = i <= split
                # 封面保留团队成员/学院等文字，但电话/学号/邮箱这类兜底正则必须同样生效，
                # 否则封面上的手机号会原样留在交付副本里。
                words, rxs = (cover, regexes) if in_cover else (body_words, regexes)
                replace_paragraphs_in(el, words, rxs)
            # 页眉页脚按严格处理（正文词表，含封面补充词）
            for section in doc.sections:
                replace_paragraphs_in(section.header._element, body_words, regexes)
                replace_paragraphs_in(section.footer._element, body_words, regexes)
    else:
        replace_all(all_words, regexes)

    doc.save(dst)
    if progress:
        progress(f"已脱敏：{os.path.basename(src)}")
    return stats


# ---------- PDF ----------
def _ocr_hit_text(text, words, regexes):
    """一段 OCR 文本是否命中敏感词/兜底正则。"""
    if any(w and w in text for w in words):
        return True
    for rx in regexes:
        m = rx.search(text)
        if m and _match_term(m) in text:
            return True
    return False


def anonymize_pdf(src, dst, cfg, extra_words=None, progress=None, rasterize=True,
                  authority=None):
    """白框遮挡敏感词，默认栅格化以抹掉文字层。

    关键：扫描/拍照版 PDF 没有文字层，search_for/get_text 全空。
    这种情况必须走 OCR 定位，否则一个白框都不画、原样栅格化，
    交付副本看似"已核验"实则敏感信息仍在 —— 绝不允许。
    """
    import fitz

    words = _sorted_words(
        collect_fixed_words(cfg)
        + [w for w in (extra_words or []) if w]
        + _authority_words(authority)
    )
    regexes = _default_regexes(cfg)

    doc = fitz.open(src)
    total = [0]
    scanned_pages = 0

    for page in doc:
        # 同一处可能被关键词和正则同时命中，按坐标去重，避免命中次数虚高
        marked = set()

        def mark_rect(rect):
            key = (round(rect.x0, 1), round(rect.y0, 1),
                   round(rect.x1, 1), round(rect.y1, 1))
            if key in marked:
                return
            marked.add(key)
            page.draw_rect(rect, color=None, fill=(1, 1, 1), overlay=True)
            total[0] += 1

        text = page.get_text("text")
        if text.strip():
            # 有文字层：走原来的精确 search_for 定位
            for w in words:
                if not w:
                    continue
                for rect in page.search_for(w):
                    mark_rect(rect)
            for rx in regexes:
                for m in rx.finditer(text):
                    term = _match_term(m)
                    if not term:
                        continue
                    for rect in page.search_for(term):
                        mark_rect(rect)
        else:
            # 无文字层（扫描/拍照）：渲染成图 → OCR → 命中词画白框
            scanned_pages += 1
            ocr = extractor.get_ocr()
            if not ocr:
                doc.close()
                raise RuntimeError(
                    "该 PDF 是扫描/图片版（无文字层），需要 OCR 才能遮挡敏感信息，"
                    "但 OCR 引擎不可用。请安装 rapidocr_onnxruntime 后重试。"
                )
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            import numpy as np
            from PIL import Image
            from io import BytesIO
            arr = np.array(Image.open(BytesIO(pix.tobytes("png"))).convert("RGB"))
            ocr_result, _ = ocr(arr)
            if ocr_result:
                sx, sy = page.rect.width / pix.width, page.rect.height / pix.height
                for box, ocr_text, score in ocr_result:
                    if not _ocr_hit_text(str(ocr_text), words, regexes):
                        continue
                    pts = [(float(p[0]), float(p[1])) for p in box]
                    xs = [p[0] for p in pts]
                    ys = [p[1] for p in pts]
                    rect = fitz.Rect(min(xs) * sx - 2, min(ys) * sy - 2,
                                     max(xs) * sx + 2, max(ys) * sy + 2)
                    mark_rect(rect)
    total_hits = total[0]

    if rasterize:
        # 渲染成图片重建 PDF：文字层消失，白框变成真正的像素遮挡
        out = fitz.open()
        for page in doc:
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            img = pix.tobytes("png")
            new_page = out.new_page(width=page.rect.width, height=page.rect.height)
            new_page.insert_image(new_page.rect, stream=img)
        out.save(dst, garbage=4, deflate=True)
        out.close()
    else:
        doc.save(dst, garbage=4, deflate=True)
    doc.close()
    if progress:
        extra_note = "（扫描版已走OCR）" if scanned_pages else ""
        progress(f"已脱敏：{os.path.basename(src)}（遮挡 {total_hits} 处）{extra_note}")
    return {"hits": total_hits, "scanned_pages": scanned_pages}


# ---------- 图片 ----------
def anonymize_image(src, dst, cfg, extra_words=None, progress=None, authority=None):
    from PIL import Image, ImageDraw

    ocr = extractor.get_ocr()
    if not ocr:
        raise RuntimeError("OCR 引擎未安装，图片无法自动遮挡。请安装 rapidocr_onnxruntime。")

    words = _sorted_words(
        collect_fixed_words(cfg)
        + [w for w in (extra_words or []) if w]
        + _authority_words(authority)
    )
    regexes = _default_regexes(cfg)

    img = Image.open(src).convert("RGB")
    result, _ = ocr(src)
    draw = ImageDraw.Draw(img)
    hits = 0
    if result:
        for box, text, score in result:
            hit = any(w and w in text for w in words)
            if not hit:
                for rx in regexes:
                    m = rx.search(text)
                    if m and _match_term(m) in text:
                        hit = True
                        break
            if hit:
                pts = [(int(p[0]), int(p[1])) for p in box]
                xs = [p[0] for p in pts]
                ys = [p[1] for p in pts]
                pad = 2
                draw.rectangle(
                    [min(xs) - pad, min(ys) - pad, max(xs) + pad, max(ys) + pad],
                    fill=(255, 255, 255),
                )
                hits += 1
    img.save(dst)
    if progress:
        progress(f"已脱敏：{os.path.basename(src)}（遮挡 {hits} 处）")
    return {"hits": hits}


def anonymize_file(src, dst, cfg, extra_words=None, progress=None,
                   cover_words=None, graded=False, authority=None):
    ext = os.path.splitext(src)[1].lower()
    if ext == ".docx":
        return anonymize_docx(src, dst, cfg, extra_words, progress,
                              cover_words=cover_words, graded=graded, authority=authority)
    if ext == ".pdf":
        return anonymize_pdf(src, dst, cfg, extra_words, progress, authority=authority)
    if ext == ".pptx":
        # 延迟导入：pptx_safe 复用本模块的 _sorted_words / 正则，避免顶层循环依赖
        from . import pptx_safe
        return pptx_safe.anonymize_pptx(src, dst, cfg, extra_words, authority=authority)
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
        return anonymize_image(src, dst, cfg, extra_words, progress, authority=authority)
    if progress:
        progress(f"跳过（不支持）：{os.path.basename(src)}")
    return {"hits": 0}


# ---------- 脱敏后自检 ----------
def verify_docx(dst, authority, graded=False, extra=None, cover_words=None):
    """检查脱敏后的 Word 里是否还有敏感信息残留。

    返回 (是否通过, 残留项列表)。封面允许保留团队成员/学院，只查指导教师、
    封面专用词（cover_words，含自动提取的教师名）和用户手动补进来的额外词。
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(dst)
    texts = []

    if graded:
        body = doc.element.body
        # 与脱敏共用同一个分界函数，避免"脱敏按 A 切、自检按 B 切"导致误判
        split = _cover_split(body)
        cover_text = []
        for i, el in enumerate(body):
            if el.tag.endswith("}p"):
                t = "".join(n.text or "" for n in el.findall(".//" + qn("w:t")))
            elif el.tag.endswith("}tbl"):
                t = " ".join(n.text or "" for n in el.findall(".//" + qn("w:t")))
            else:
                continue
            if split is not None and i <= split:
                cover_text.append(t)
            else:
                texts.append(t)
        # 封面只检查指导教师 + 用户额外词（这两类在封面也会遮挡，必须能自检出来）
        cover_check = (list(authority.get("教师", []))
                       + [str(w).strip() for w in (cover_words or []) if str(w).strip()]
                       + [str(w).strip() for w in (extra or []) if str(w).strip()])
        for t in cover_text:
            for w in cover_check:
                if w and w in t:
                    return False, ["封面残留：" + w]
    else:
        for p in doc.paragraphs:
            texts.append(p.text)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    texts.append(cell.text)
    # 页眉页脚也要覆盖文本框：Paragraph.text 读不到 w:txbxContent 里的 w:t
    for section in doc.sections:
        for el in (section.header._element, section.footer._element):
            t = " ".join(n.text or "" for n in el.findall(".//" + qn("w:t")))
            if t:
                texts.append(t)

    full = "\n".join(texts)
    residuals = []
    # 精确词检查（正文）：权威词表 + 本文档封面表格提取的补充词
    check_words = []
    for kind in ("姓名", "学号", "电话", "专业班级", "学院", "教师"):
        check_words += [str(w).strip() for w in authority.get(kind, []) if str(w).strip()]
    # 用户手动补的额外词同样要纳入自检（封面、正文都查）
    check_words += [str(w).strip() for w in (extra or []) if str(w).strip()]
    if graded:
        managed = {
            "教师": [str(w).strip() for w in authority.get("教师", []) if str(w).strip()],
            "学院": [str(w).strip() for w in authority.get("学院", []) if str(w).strip()],
        }
        check_words += _cover_field_words(doc, split, managed)
    for w in sorted(set(check_words), key=len, reverse=True):
        if w and w in full:
            residuals.append("正文残留：" + w)
    # 长数字兜底（学号残留）
    for m in re.finditer(r"\d{8,12}", full):
        residuals.append("疑似学号：" + m.group(0))
    # 去重
    residuals = sorted(set(residuals))
    return (len(residuals) == 0), residuals[:20]


# ---------- 反向自检：检测过度脱敏 ----------
def verify_no_overredaction(src, dst, authority=None, graded=False):
    """检查有没有"不该挡的被挡了"（过度脱敏）。

    逐块对比原文与脱敏后：凡是被替换成 XXX 的文字，若命中项目名、
    章节标题、固定栏目名等非隐私内容，就报出来。

    返回 (是否通过, 疑似过度脱敏项列表)。
    """
    blocks_old = extractor.blocks_from(src)
    blocks_new = extractor.blocks_from(dst)
    if len(blocks_new) < len(blocks_old):
        blocks_new += [{"kind": "p", "text": "", "rows": []}] * (len(blocks_old) - len(blocks_new))

    projects = [str(w).strip() for w in (authority or {}).get("项目", []) if str(w).strip()]
    # 章节标题：一、二、... / 1. / （一）开头
    chapter_re = re.compile(r"^\s*(?:[一二三四五六七八九十百]+[、.．]|\d+[.．、]|（[一二三四五六七八九十]+）)")
    # 这些栏目名本身不该被遮挡
    safe_labels = ("作品名称", "项目名称", "项目类别", "作品类别", "团队负责人",
                   "团队成员", "指导教师", "所属学院", "编制日期", "项 目 策 划 书")
    issues = []

    for i, ob in enumerate(blocks_old):
        nb = blocks_new[i] if i < len(blocks_new) else None
        if ob.get("kind") == "table":
            old_rows = ob.get("rows", [])
            new_rows = (nb or {}).get("rows", [])
            for ri, row in enumerate(old_rows):
                for ci, cell in enumerate(row):
                    new_cell = ""
                    if ri < len(new_rows) and ci < len(new_rows[ri]):
                        new_cell = new_rows[ri][ci]
                    if "XXX" in new_cell and cell and cell != new_cell:
                        if cell.strip() in safe_labels:
                            issues.append("第%s页 表格：栏目名「%s」被误挡" % (ob.get("page", "?"), cell.strip()))
        else:
            old_text = ob.get("text", "")
            new_text = (nb or {}).get("text", "")
            if not old_text or "XXX" not in new_text:
                continue
            # 逐句定位：原文里哪些内容变成了 XXX
            import difflib
            sm = difflib.SequenceMatcher(None, old_text, new_text, autojunk=False)
            for tag, i1, i2, j1, j2 in sm.get_opcodes():
                if tag != "replace":
                    continue
                a = old_text[i1:i2].strip()
                b = new_text[j1:j2]
                if not a or "XXX" not in b:
                    continue
                # 项目名比对走归一化：材料里可能写成 “安钛储能”/——/En Dash，
                # 权威词表里是清洗后的写法，精确字符串比不上就会误报"过度脱敏"。
                from . import textclean
                a_key = textclean.compare_key(a)
                if any(p and (textclean.compare_key(p) == a_key
                              or textclean.compare_key(p) in a_key)
                       for p in projects):
                    issues.append("第%s页：项目名「%s」被误挡" % (ob.get("page", "?"), a[:40]))
                elif chapter_re.match(a):
                    issues.append("第%s页：章节标题「%s」被误挡" % (ob.get("page", "?"), a[:40]))
                elif a in safe_labels:
                    issues.append("第%s页：栏目名「%s」被误挡" % (ob.get("page", "?"), a))

    issues = sorted(set(issues))
    return (len(issues) == 0), issues[:20]
