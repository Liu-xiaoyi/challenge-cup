# -*- coding: utf-8 -*-
"""PPT(.pptx) 脱敏：文字层用 XXX 替换 + 文档属性清理。

用户 2026-12-03 12:04 确认「PPT 算脱敏范围」。真实样本实测：
- 39 页答辩稿里「示例学院 / 示例大学」出现 80 次；
- 154.8MB 那份 `docProps/core.xml` 的 lastModifiedBy 是真实人名；
- 且 PPT 全部藏在 .zip 里，旧版连扫描都扫不到（由 core/pack.py 展开）。

**能力边界（必须显式告警，绝不假装处理完）**：
- `ppt/media/*` 里的图片：图片内文字无法自动遮挡，状态一律「需人工核对」；
- 图表 / SmartArt / 艺术字内的文本不处理，只处理 `a:t` 文本节点；
- 因此 PPT 永远不判「无风险」，也不报「已核验」。

实现用 Python 标准库 zipfile + 正则改写 OPC 包，不需要 python-pptx，
不需要装 Office，可以直接打进 exe。
"""
import html
import os
import re
import zipfile

from .anonymize import (_authority_words, _default_regexes, _make_replacer,
                        _sorted_words)
from .config import collect_fixed_words

_T = re.compile(r"(<a:t>)(.*?)(</a:t>)", re.S)
_P = re.compile(r"<a:p(?:\s[^>]*)?>.*?</a:p>", re.S)
_TEXT_XML = re.compile(
    r"ppt/(?:slides|notesSlides|slideMasters|slideLayouts)/[^/]+\.xml$")
_SLIDE_XML = re.compile(r"ppt/slides/slide\d+\.xml$")
_META_TAGS = ("dc:creator", "cp:lastModifiedBy", "dc:lastModifiedBy",
              "Company", "Manager", "dc:title")


def _replace_text(text, words, rxs):
    new, n = text, 0
    for w in words:
        if w and w in new:
            n += new.count(w)
            new = new.replace(w, "XXX")
    for rx in rxs:
        found = rx.findall(new)
        if found:
            n += len(found)
            new = rx.sub(_make_replacer(rx), new)
    return new, n


def _redact_xml(xml, words, rxs):
    """按 a:p 段落拼接所有 a:t，整段替换后写回首个 a:t —— 跨 run 的姓名也不会漏。"""
    total = [0]

    def on_para(m):
        block = m.group(0)
        nodes = list(_T.finditer(block))
        if not nodes:
            return block
        full = "".join(html.unescape(x.group(2)) for x in nodes)
        new_text, n = _replace_text(full, words, rxs)
        if not n:
            return block
        total[0] += n
        first = [True]

        def on_t(_m):
            if first[0]:
                first[0] = False
                return "<a:t>" + html.escape(new_text, quote=False) + "</a:t>"
            return "<a:t></a:t>"

        return _T.sub(on_t, block)

    out = _P.sub(on_para, xml)
    # 兜底：某些模板没有 a:p 包裹，直接逐个 a:t 替换
    if not total[0] and _T.search(xml):
        def on_single(m):
            new_text, n = _replace_text(html.unescape(m.group(2)), words, rxs)
            total[0] += n
            return "<a:t>" + html.escape(new_text, quote=False) + "</a:t>"
        out = _T.sub(on_single, xml)
    return out, total[0]


def _clean_meta(xml, words, rxs):
    """清空作者/最后修改者/公司；标题若命中敏感词也一起挡。"""
    cleaned = []
    for tag in _META_TAGS:
        pat = re.compile(r"<%s>(.*?)</%s>" % (tag, tag), re.S)
        m = pat.search(xml)
        if not m:
            continue
        value = html.unescape(m.group(1)).strip()
        if not value:
            continue
        if tag == "dc:title":
            new_value, n = _replace_text(value, words, rxs)
            if n:
                cleaned.append("标题命中敏感词，已替换")
                xml = pat.sub("<%s>%s</%s>" % (tag, html.escape(new_value, quote=False), tag),
                              xml, count=1)
        else:
            cleaned.append(tag + "：" + value[:20])
            xml = pat.sub("<%s></%s>" % (tag, tag), xml, count=1)
    return xml, cleaned


def pptx_stats(path):
    """只读统计：幻灯片数、图片数、文档属性（供前端告警与规则快照）。"""
    z = zipfile.ZipFile(path)
    names = z.namelist()
    meta = {}
    for n in ("docProps/core.xml", "docProps/app.xml"):
        if n in names:
            x = z.read(n).decode("utf-8", "ignore")
            for tag in _META_TAGS:
                m = re.search(r"<%s>(.*?)</%s>" % (tag, tag), x, re.S)
                if m and m.group(1).strip():
                    meta[tag] = html.unescape(m.group(1)).strip()[:40]
    out = {
        "slides": len([n for n in names if _SLIDE_XML.match(n)]),
        "images": len([n for n in names if n.startswith("ppt/media/") and not n.endswith("/")]),
        "meta": meta,
    }
    z.close()
    return out


def anonymize_pptx(src, dst, cfg, extra_words=None, authority=None):
    """生成脱敏副本；返回 {hits, slides, images, meta_cleaned}。"""
    words = _sorted_words(
        collect_fixed_words(cfg)
        + [str(w).strip() for w in (extra_words or []) if str(w).strip()]
        + _authority_words(authority))
    rxs = _default_regexes(cfg)
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    zin = zipfile.ZipFile(src, "r")
    zout = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
    stats = {"hits": 0, "slides": 0, "images": 0, "meta_cleaned": []}
    try:
        for item in zin.infolist():
            name = item.filename
            data = zin.read(name)
            if _TEXT_XML.match(name):
                xml = data.decode("utf-8", "ignore")
                xml, n = _redact_xml(xml, words, rxs)
                stats["hits"] += n
                data = xml.encode("utf-8")
                if _SLIDE_XML.match(name):
                    stats["slides"] += 1
            elif name in ("docProps/core.xml", "docProps/app.xml"):
                xml, cleaned = _clean_meta(data.decode("utf-8", "ignore"), words, rxs)
                stats["meta_cleaned"] += cleaned
                data = xml.encode("utf-8")
            elif name.startswith("ppt/media/") and not name.endswith("/"):
                stats["images"] += 1
            # 保留原 ZipInfo（时间戳、属性），让 PowerPoint 正常识别
            zout.writestr(item, data)
    finally:
        zout.close()
        zin.close()
    return stats


def verify_pptx(dst, cfg, authority=None, extra=None):
    """回读脱敏副本，检查文字层与文档属性是否还有残留。"""
    words = _sorted_words(
        collect_fixed_words(cfg)
        + [str(w).strip() for w in (extra or []) if str(w).strip()]
        + _authority_words(authority))
    residuals = []
    z = zipfile.ZipFile(dst)
    try:
        for name in z.namelist():
            if _TEXT_XML.match(name):
                xml = z.read(name).decode("utf-8", "ignore")
                texts = [html.unescape(m.group(2)) for m in _T.finditer(xml)]
                text = "\n".join(texts)
                for w in words:
                    if w and w in text:
                        residuals.append("文字层残留：" + w)
                        break
            if name in ("docProps/core.xml", "docProps/app.xml"):
                xml = z.read(name).decode("utf-8", "ignore")
                for tag in _META_TAGS:
                    if tag == "dc:title":
                        continue
                    m = re.search(r"<%s>(.*?)</%s>" % (tag, tag), xml, re.S)
                    if m and m.group(1).strip():
                        residuals.append("文档属性未清理：" + tag)
    finally:
        z.close()
    return (not residuals), residuals[:20]
