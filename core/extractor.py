# -*- coding: utf-8 -*-
"""信息提取：从 Word / PDF / 图片 中抽取纯文本，再提取姓名、电话、学号、敏感词。

设计要点：
- 纯文本提取与字段识别分离，方便分别调试。
- 图片和扫描版 PDF 用 OCR；原生 PDF/Word 直接读文本层，速度快且零误差。
- OCR 引擎做懒加载，避免没装 OCR 时整个程序都打不开。
"""
import os
import re

SUPPORTED = (".docx", ".doc", ".pdf", ".pptx",
             ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff")


# ---------- 纯文本提取 ----------
def text_from_docx(path):
    from docx import Document
    doc = Document(path)
    parts = []
    for p in doc.paragraphs:
        if p.text.strip():
            parts.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            parts.append(" | ".join(cell.text for cell in row.cells))
    # 页眉页脚
    for section in doc.sections:
        for p in section.header.paragraphs:
            if p.text.strip():
                parts.append(p.text)
        for p in section.footer.paragraphs:
            if p.text.strip():
                parts.append(p.text)
    return "\n".join(parts)


def text_from_pdf(path, ocr_if_empty=True):
    import fitz
    text_parts = []
    doc = fitz.open(path)
    for page in doc:
        t = page.get_text("text")
        if t.strip():
            text_parts.append(t)
    doc.close()
    text = "\n".join(text_parts)
    # 扫描版 PDF 没有文字层，逐页 OCR
    if not text.strip() and ocr_if_empty:
        ocr = get_ocr()
        if ocr:
            doc = fitz.open(path)
            for page in doc:
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                img_bytes = pix.tobytes("png")
                import numpy as np
                from PIL import Image
                from io import BytesIO
                arr = np.array(Image.open(BytesIO(img_bytes)).convert("RGB"))
                lines, _ = ocr(arr)
                if lines:
                    text_parts.append("\n".join(item[1] for item in lines))
            doc.close()
            text = "\n".join(text_parts)
    return text


_ocr_instance = None
_ocr_tried = False


def get_ocr():
    """懒加载 OCR，返回 None 表示不可用。"""
    global _ocr_instance, _ocr_tried
    if _ocr_tried:
        return _ocr_instance
    _ocr_tried = True
    try:
        from rapidocr_onnxruntime import RapidOCR
        _ocr_instance = RapidOCR()
    except Exception:
        _ocr_instance = None
    return _ocr_instance


def text_from_image(path):
    ocr = get_ocr()
    if not ocr:
        return ""
    result, _ = ocr(path)
    if not result:
        return ""
    return "\n".join(item[1] for item in result)


def text_from_doc(path):
    """读老式 .doc（OLE2）正文。

    纯 Python 方案（olefile + WordDocument 流 FIB 的 fcMin/fcMac），
    不依赖本机装 Word/WPS，能打进 exe。文本多为 UTF-16LE，控制字符（\\x07
    单元格结束、\\r 段落结束）转成换行，供下游表格式解析器逐行读取。
    打不开或解不出中文时返回空串，由调用方标低置信度，绝不臆造。
    """
    try:
        import olefile
        import struct
        if not olefile.isOleFile(path):
            return ""
        ole = olefile.OleFileIO(path)
        try:
            wd = ole.openstream("WordDocument").read()
        finally:
            ole.close()
        if len(wd) < 0x20:
            return ""
        fc_min, fc_mac = struct.unpack("<II", wd[0x18:0x20])
        if fc_mac <= fc_min or fc_mac > len(wd):
            return ""
        seg = wd[fc_min:fc_mac]
        # 判断编码：UTF-16LE 解出的中文应远多于 GBK
        try:
            u = seg.decode("utf-16-le", errors="replace")
        except Exception:
            u = ""
        cn_u = sum(1 for c in u if "\u4e00" <= c <= "\u9fff")
        if cn_u < 10:
            try:
                g = seg.decode("gbk", errors="replace")
            except Exception:
                g = ""
            if sum(1 for c in g if "\u4e00" <= c <= "\u9fff") > cn_u:
                u = g
        # 控制字符 → 换行/分隔，去掉文档标记
        u = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "\n", u)
        u = re.sub(r"\n{2,}", "\n", u)
        u = "".join(c for c in u if c == "\n" or c >= " ")
        return u.strip()
    except Exception:
        return ""


def text_from_pptx(path):
    """读 .pptx 的文字层（a:t 节点），不依赖 python-pptx / Office。

    只用于分类与词表比对；图片里的文字读不到，因此 PPT 脱敏后
    必须标「需人工核对」，不能报「已核验」。
    """
    import html
    import re
    import zipfile
    try:
        z = zipfile.ZipFile(path)
    except Exception:
        return ""
    parts = []
    try:
        pat = re.compile(r"ppt/(?:slides|notesSlides)/[^/]+\.xml$")
        tpat = re.compile(r"<a:t>(.*?)</a:t>", re.S)
        for name in z.namelist():
            if not pat.match(name):
                continue
            xml = z.read(name).decode("utf-8", "ignore")
            parts += [html.unescape(t) for t in tpat.findall(xml)]
    except Exception:
        return "\n".join(parts)
    finally:
        z.close()
    return "\n".join(p for p in parts if p.strip())


def extract_text(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return text_from_docx(path)
    if ext == ".doc":
        return text_from_doc(path)
    if ext == ".pdf":
        return text_from_pdf(path)
    if ext == ".pptx":
        return text_from_pptx(path)
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
        return text_from_image(path)
    return ""


# ---------- 按原始顺序提取（供差异对照用） ----------
def blocks_from_docx_styled(path):
    """按原始顺序提取块，并带上排版信息（对齐/标题级别/首行缩进），供"像原文件"的对照视图用。

    与 blocks_from_docx 的差别：多返回 align / style / indent 字段；
    表格单元格保留行列结构。不改动原函数，避免影响其他调用方。
    """
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    doc = Document(path)
    blocks = []
    page = 1
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            para = Paragraph(el, doc)
            has_break = any(
                b.get(qn("w:type")) == "page" for b in el.findall(".//" + qn("w:br"))
            )
            align = ""
            try:
                a = str(para.alignment or "")
                if "CENTER" in a:
                    align = "center"
                elif "RIGHT" in a:
                    align = "right"
            except Exception:
                pass
            style = ""
            try:
                s = (para.style.name or "").lower()
                if "heading 1" in s or "标题 1" in s:
                    style = "h1"
                elif "heading 2" in s or "标题 2" in s:
                    style = "h2"
                elif "heading 3" in s or "标题 3" in s:
                    style = "h3"
                elif "title" in s or "标题" in s:
                    style = "title"
            except Exception:
                pass
            indent = ""
            try:
                if para.paragraph_format.first_line_indent and para.paragraph_format.first_line_indent > 0:
                    indent = "indent"
            except Exception:
                pass
            blocks.append({
                "page": page, "kind": "p", "text": para.text,
                "align": align, "style": style, "indent": indent,
            })
            if has_break:
                page += 1
        elif el.tag == qn("w:tbl"):
            table = Table(el, doc)
            rows = [[cell.text for cell in row.cells] for row in table.rows]
            blocks.append({"page": page, "kind": "table", "rows": rows})
    return blocks


def blocks_from_docx(path):
    """按文档真实顺序返回块列表；段落与表格交错，保留分页符与页码。

    返回 [{"page": 页码, "kind": "p"/"table", "text"/"rows": ...}, ...]
    与 text_from_docx 的区别：后者把所有段落排前面、表格排后面，
    会造成"封面表格跑到最后"的假象 —— 差异对照必须用这个函数。
    """
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    doc = Document(path)
    blocks = []
    page = 1
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            para = Paragraph(el, doc)
            has_break = any(
                b.get(qn("w:type")) == "page" for b in el.findall(".//" + qn("w:br"))
            )
            blocks.append({"page": page, "kind": "p", "text": para.text})
            if has_break:
                page += 1
        elif el.tag == qn("w:tbl"):
            table = Table(el, doc)
            rows = [[cell.text for cell in row.cells] for row in table.rows]
            blocks.append({"page": page, "kind": "table", "rows": rows})
    # 页眉页脚放在最后，单独标注，避免打乱正文顺序
    for section in doc.sections:
        for p in section.header.paragraphs:
            if p.text.strip():
                blocks.append({"page": "页眉", "kind": "p", "text": p.text})
        for p in section.footer.paragraphs:
            if p.text.strip():
                blocks.append({"page": "页脚", "kind": "p", "text": p.text})
    return blocks


def blocks_from_pdf(path, ocr_if_empty=True):
    """按 PDF 物理页返回文本块，页码即真实页码。"""
    import fitz
    doc = fitz.open(path)
    blocks = []
    for i, page in enumerate(doc, start=1):
        blocks.append({"page": i, "kind": "p", "text": page.get_text("text")})
    doc.close()
    if ocr_if_empty and all(not b["text"].strip() for b in blocks):
        ocr = get_ocr()
        if ocr:
            import numpy as np
            from PIL import Image
            from io import BytesIO
            doc = fitz.open(path)
            for i, page in enumerate(doc, start=1):
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
                arr = np.array(Image.open(BytesIO(pix.tobytes("png"))).convert("RGB"))
                lines, _ = ocr(arr)
                blocks[i - 1]["text"] = "\n".join(item[1] for item in lines) if lines else ""
            doc.close()
    return blocks


def blocks_from_image(path):
    """图片只有一页。"""
    return [{"page": 1, "kind": "p", "text": text_from_image(path)}]


def blocks_from(path):
    """按文件类型分发，返回按原始顺序排列的块。"""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return blocks_from_docx(path)
    if ext == ".pdf":
        return blocks_from_pdf(path)
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
        return blocks_from_image(path)
    return []


# ---------- 字段识别 ----------
def find_contacts(text, cfg):
    """返回去重后的电话、学号、姓名、邮箱。"""
    phone = re.findall(cfg.get("电话正则", "1[3-9]\\d{9}"), text)
    sid = re.findall(cfg.get("学号正则", "(?:学号|编号)[:：]?\\s*(\\d{8,12})"), text)
    name = re.findall(cfg.get("姓名正则", "(?:姓名|负责人|项目负责人|申请人)\\s*[:：]\\s*([\\u4e00-\\u9fa5]{2,4})"), text)
    email = re.findall(cfg.get("邮箱正则", "[\\w.+-]+@[\\w-]+\\.[\\w.-]+"), text)
    # 过滤掉把标签词本身当成姓名的情况（如“姓名”被当成值）
    junk = {"姓名", "负责人", "申请人", "项目", "名称", "电话", "学号"}
    names = [n.strip() for n in name if n.strip() not in junk]
    return {
        "电话": sorted(set(x.strip() for x in phone)),
        "学号": sorted(set(x.strip() for x in sid)),
        "姓名": sorted(set(names)),
        "邮箱": sorted(set(x.strip() for x in email)),
    }


# 工具自己生成的产物目录：任何扫描原始材料的逻辑都要跳过，
# 否则输出目录放在材料文件夹里时，历史副本会被当成新材料二次处理。
ARTIFACT_DIRS = {"已脱敏", "已忽略", "差异对照", "人工核查", "规则快照", "已排序", "附加汇总表"}


def source_walk(folder, output_root=None):
    """os.walk 的替代版：跳过产物目录与输出目录子树。

    边界修复（2026-12-02）：输出目录若是材料目录的**祖先**或就是材料目录
    本身，不能再按「输出子树」整棵跳过 —— 那会把待审核材料全部静默滤掉，
    表现为「0 项目 / 0 份脱敏」且毫无告警。此时只靠 ARTIFACT_DIRS 排除
    真正由程序生成的产物子目录。
    """
    folder_abs = os.path.abspath(folder)
    out_abs = os.path.abspath(output_root) if output_root else None
    out_covers_folder = bool(out_abs) and (
        folder_abs == out_abs or folder_abs.startswith(out_abs + os.sep))
    skip_out = bool(out_abs) and not out_covers_folder
    for root, dirs, files in os.walk(folder):
        root_abs = os.path.abspath(root)
        if skip_out and (root_abs == out_abs or root_abs.startswith(out_abs + os.sep)):
            dirs[:] = []
            continue
        dirs[:] = [d for d in dirs if d not in ARTIFACT_DIRS]
        yield root, dirs, files


def scan_files(folder, output_root=None):
    """递归扫描文件夹，返回支持格式的文件绝对路径列表（排除历史产物）。"""
    found = []
    for root, _, files in source_walk(folder, output_root):
        for fn in files:
            if fn.startswith("~$"):
                continue
            if os.path.splitext(fn)[1].lower() in SUPPORTED:
                found.append(os.path.join(root, fn))
    return sorted(found)
