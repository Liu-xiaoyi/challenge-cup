# -*- coding: utf-8 -*-
"""脱敏前后差异对照：按文档原始顺序逐块并排对比，保留排版与页码。

关键设计：
- 用 extractor.blocks_from() 按 body 顺序提取块（段落/表格交错），
  再优先用 blocks_from_docx_styled() 带出对齐/标题/缩进，做成"像原文件"的视图。
- 原文块与脱敏块按位置一一对应，不重新排序；只在每个块内部做字符级高亮。
- 每个块都标注页码；表格保留行列结构，逐单元格对比。
- 差异点加 data-hit 序号，前端"下一个/上一个"按钮逐个定位。
- PDF / 图片栅格化后没有文字层，右侧明确提示直接打开文件核对。
"""
import datetime
import difflib
import html
import os

from . import extractor


class HitCounter:
    """跨块递增的差异点编号，左右两侧共用同一个编号。"""
    def __init__(self):
        self.n = 0

    def next(self):
        self.n += 1
        return self.n


def _mark(text, cls, counter=None, hit=None):
    if not text:
        return ""
    attr = ' data-hit="%d"' % hit if (hit is not None and counter is not None) else ""
    return '<span class="%s"%s>%s</span>' % (cls, attr, html.escape(text))


def _inline_diff(old, new, counter=None):
    """同一段文字内的字符级差异高亮（只在块内部，不跨块重排）。"""
    sm = difflib.SequenceMatcher(None, old or "", new or "", autojunk=False)
    left, right = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        a, b = old[i1:i2], new[j1:j2]
        if tag == "equal":
            left.append(html.escape(a))
            right.append(html.escape(b))
        elif tag == "replace":
            hit = counter.next() if counter else None
            left.append(_mark(a, "del", counter, hit))
            right.append(_mark(b, "add", counter, hit))
        elif tag == "delete":
            hit = counter.next() if counter else None
            left.append(_mark(a, "del", counter, hit))
        elif tag == "insert":
            hit = counter.next() if counter else None
            right.append(_mark(b, "add", counter, hit))
    return "".join(left), "".join(right)


def _page_label(page):
    if isinstance(page, int):
        return "第 %d 页" % page
    return str(page)


def _para_style(block):
    """按原段落的对齐/标题/缩进返回 CSS class。"""
    cls = []
    if block.get("align"):
        cls.append(block["align"])
    if block.get("style"):
        cls.append(block["style"])
    if block.get("indent"):
        cls.append("indent")
    return " ".join(cls)


def _render_block(old_b, new_b, is_docx, counter):
    """渲染一个块（段落或表格），返回 HTML 片段。"""
    page = old_b.get("page", "?")
    kind = old_b.get("kind", "p")

    if kind == "table":
        old_rows = old_b.get("rows", [])
        new_rows = new_b.get("rows", []) if new_b else []
        # 每个单元格只做一次 diff，左右两侧共用同一份高亮与 hit 编号。
        # （之前左右各做一次会分配重复编号，"下一个"按钮会跳乱）
        cell_cache = {}
        max_rows = max(len(old_rows), len(new_rows))
        for ri in range(max_rows):
            arow = old_rows[ri] if ri < len(old_rows) else []
            brow = new_rows[ri] if ri < len(new_rows) else []
            max_cols = max(len(arow), len(brow))
            for ci in range(max_cols):
                a = arow[ci] if ci < len(arow) else ""
                b = brow[ci] if ci < len(brow) else ""
                cell_cache[(ri, ci)] = _inline_diff(a, b, counter)
        out = ['<div class="block"><div class="block-head">%s · 表格（%d 行）</div>' % (
            _page_label(page), max_rows)]
        out.append('<div class="grid">')
        for side in ("old", "new"):
            rows = old_rows if side == "old" else new_rows
            panel_cls = "panel old" if side == "old" else "panel new"
            side_idx = 0 if side == "old" else 1
            out.append('<div class="%s"><div class="panel-title">%s</div><div class="doc-page"><table>' % (
                panel_cls, "原文" if side == "old" else "脱敏后"))
            for ri, row in enumerate(rows):
                out.append("<tr>")
                for ci in range(len(row)):
                    pair = cell_cache.get((ri, ci))
                    content = pair[side_idx] if pair else html.escape(row[ci])
                    out.append("<td>%s</td>" % content)
                out.append("</tr>")
            out.append("</table></div></div>")
        out.append("</div></div>")
        return "".join(out)

    old_text = old_b.get("text", "")
    new_text = new_b.get("text", "") if new_b else ""
    pstyle = _para_style(old_b)
    cls_attr = (' class="%s"' % pstyle) if pstyle else ""
    if is_docx:
        l, r = _inline_diff(old_text, new_text, counter)
        new_html = '<p%s>%s</p>' % (cls_attr, r)
    else:
        l, r = html.escape(old_text), ""
        new_html = ('<div class="note-inline">输出文件已栅格化，底层文字层被抹掉，'
                    '无文字级对比。请直接打开文件核对遮挡效果。</div>')
    return (
        '<div class="block"><div class="block-head">%s · 段落</div>'
        '<div class="grid">'
        '<div class="panel old"><div class="panel-title">原文</div><div class="doc-page"><p%s>%s</p></div></div>'
        '<div class="panel new"><div class="panel-title">脱敏后</div><div class="doc-page">%s</div></div>'
        '</div></div>'
    ) % (_page_label(page), cls_attr, l, new_html)


def build_diff_html(src, dst, rel, risk="低", reasons=None, out_path=None,
                    over_redactions=None):
    """生成单文件差异对照页：按原始顺序逐块并排，标页码，带"下一个"导航。"""
    ext = os.path.splitext(src)[1].lower()
    is_docx = (ext == ".docx")
    if is_docx:
        try:
            old_blocks = extractor.blocks_from_docx_styled(src)
        except Exception:
            old_blocks = extractor.blocks_from_docx(src)
    else:
        old_blocks = extractor.blocks_from(src)
    new_blocks = extractor.blocks_from_docx_styled(dst) if is_docx else [None] * len(old_blocks)
    if is_docx and len(new_blocks) < len(old_blocks):
        new_blocks += [None] * (len(old_blocks) - len(new_blocks))

    counter = HitCounter()
    blocks_html = "".join(
        _render_block(ob, new_blocks[i] if i < len(new_blocks) else None, is_docx, counter)
        for i, ob in enumerate(old_blocks)
    )
    total_hits = counter.n

    reason_html = ""
    if reasons:
        reason_html = "<ul>" + "".join(
            "<li>%s</li>" % html.escape(str(r)) for r in reasons) + "</ul>"
    over_html = ""
    if over_redactions:
        items = "".join("<li>%s</li>" % html.escape(str(x)) for x in over_redactions)
        over_html = ('<div class="over"><b>⚠ 疑似过度脱敏（反向自检）：</b><ul>%s</ul></div>') % items
    risk_cls = "risk-high" if risk == "高" else "risk-low"

    doc = """<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8">
<title>差异对照 - %s</title>
<style>
body{font-family:"Microsoft YaHei",sans-serif;background:#f1f5f9;color:#1e293b;margin:0;padding:0 0 40px;}
.wrap{max-width:1600px;margin:0 auto;padding:20px 24px;}
h1{font-size:20px;margin:0 0 6px;}
.meta{font-size:12px;color:#64748b;margin-bottom:12px;}
.badge{display:inline-block;padding:3px 10px;border-radius:20px;font-size:12px;font-weight:700;margin-right:8px;}
.risk-high{background:#fee2e2;color:#991b1b;}
.risk-low{background:#dcfce7;color:#166534;}
.nav{position:sticky;top:0;z-index:50;background:#fff;border:1px solid #e2e8f0;border-radius:10px;
  padding:10px 14px;margin:12px 0;display:flex;align-items:center;gap:10px;box-shadow:0 2px 8px rgba(15,23,42,.08);}
.nav button{font:inherit;font-size:13px;padding:6px 14px;border:1px solid #cbd5e1;border-radius:6px;
  background:#f8fafc;color:#334155;cursor:pointer;}
.nav button:hover{background:#eef2f7;}
.nav .count{font-size:13px;font-weight:700;color:#b45309;min-width:96px;text-align:center;}
.nav .hint{font-size:12px;color:#64748b;margin-left:auto;}
.note{background:#fffbeb;border-left:3px solid #f59e0b;padding:8px 12px;border-radius:0 6px 6px 0;font-size:13px;margin:10px 0;}
.over{background:#fef2f2;border-left:3px solid #dc2626;padding:8px 12px;border-radius:0 6px 6px 0;font-size:13px;margin:10px 0;}
.over ul{margin:6px 0 0 18px;padding:0;}
.block{margin:14px 0;border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;background:#fff;}
.block-head{font-size:12px;font-weight:700;padding:7px 14px;background:#eef2f7;color:#475569;border-bottom:1px solid #e2e8f0;}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:0;}
.panel{min-width:0;border-right:1px solid #e2e8f0;background:#e9eef5;}
.panel:last-child{border-right:none;}
.panel-title{font-size:12px;padding:6px 14px;background:#f8fafc;color:#64748b;border-bottom:1px solid #e2e8f0;}
.doc-page{background:#fff;margin:12px;padding:18px 22px;min-height:60px;border:1px solid #e2e8f0;
  box-shadow:0 1px 3px rgba(15,23,42,.06);font-size:14px;line-height:1.9;}
.doc-page p{margin:0 0 6px;}
.doc-page p.center{text-align:center;}
.doc-page p.right{text-align:right;}
.doc-page p.indent{text-indent:2em;}
.doc-page p.title{font-size:22px;font-weight:700;text-align:center;}
.doc-page p.h1{font-size:18px;font-weight:700;}
.doc-page p.h2{font-size:16px;font-weight:700;}
.doc-page p.h3{font-size:14px;font-weight:700;}
.del{background:#fed7aa;color:#9a3412;padding:1px 2px;border-radius:3px;}
.add{background:#bbf7d0;color:#14532d;padding:1px 2px;border-radius:3px;}
.hit.current{outline:3px solid #2563eb;outline-offset:1px;box-shadow:0 0 0 3px rgba(37,99,235,.25);}
.hit.dim{opacity:.45;}
table{border-collapse:collapse;width:100%%;font-size:13px;}
td{border:1px solid #94a3b8;padding:6px 8px;word-break:break-word;vertical-align:top;}
.note-inline{background:#fffbeb;color:#92400e;font-size:12px;padding:12px 14px;}
</style></head><body><div class="wrap">
<h1>脱敏差异对照：%s</h1>
<div class="meta">生成时间：%s ｜ 原文件：%s ｜ 按文档原始顺序展示，左侧原文、右侧脱敏后</div>
<span class="badge %s">风险等级：%s</span>
<div class="nav">
  <button onclick="gotoHit(-1)">← 上一个</button>
  <span class="count" id="hitCount">0 / %d</span>
  <button onclick="gotoHit(1)">下一个 →</button>
  <span class="hint">橙色=原文被改动，绿色=脱敏后；点按钮逐个跳到敏感处</span>
</div>
%s
<div class="note">左右并排模拟原文件页面：保留段落对齐、标题、缩进与表格行列。页码与原文顺序一致。</div>
%s
%s
</div>
<script>
(function(){
  var all = Array.prototype.slice.call(document.querySelectorAll('[data-hit]'));
  var ids = [];
  all.forEach(function(el){ var n=el.getAttribute('data-hit'); if(ids.indexOf(n)<0) ids.push(n); });
  ids.sort(function(a,b){return Number(a)-Number(b);});
  var cur = -1;
  window.gotoHit = function(step){
    if(!ids.length){ document.getElementById('hitCount').textContent='无敏感点'; return; }
    cur = (cur + step + ids.length) %% ids.length;
    var id = ids[cur];
    all.forEach(function(el){ el.classList.remove('current'); el.classList.add('dim'); });
    all.forEach(function(el){ if(el.getAttribute('data-hit')===String(id)){
      el.classList.remove('dim'); el.classList.add('current');
      if(el.classList.contains('add')) el.scrollIntoView({behavior:'smooth',block:'center'});
    }});
    document.getElementById('hitCount').textContent=(cur+1)+' / '+ids.length;
  };
  if(ids.length) gotoHit(1);
})();
</script>
</body></html>""" % (
        html.escape(rel), html.escape(rel),
        datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        html.escape(src), risk_cls, html.escape(risk), total_hits,
        reason_html, over_html, blocks_html,
    )

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(doc)
    return out_path


def build_fallback_diff_html(src, dst, rel, risk, reasons, out_path, error=""):
    """正常对照生成失败时的降级页：至少保留可看的原文/脱敏后全文。"""
    def text_of(path):
        try:
            return extractor.extract_text(path)
        except Exception as e:
            return "（读取失败：%s）" % e

    old_text = html.escape(text_of(src))
    new_text = html.escape(text_of(dst))
    reason_html = "".join("<li>%s</li>" % html.escape(str(r)) for r in (reasons or []))
    err_html = ("<div class='over'><b>差异对照生成失败，已降级为全文对照：</b>%s</div>"
                % html.escape(str(error))) if error else ""
    cls = "risk-high" if risk == "高" else "risk-low"
    doc = """<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>差异对照 - %s</title>
<style>
body{font-family:"Microsoft YaHei",sans-serif;background:#f8fafc;color:#1e293b;margin:0;padding:20px 24px;}
h1{font-size:20px;margin:0 0 6px;}
.badge{display:inline-block;padding:3px 10px;border-radius:20px;font-size:12px;font-weight:700;margin-right:8px;}
.risk-high{background:#fee2e2;color:#991b1b;}.risk-low{background:#dcfce7;color:#166534;}
.over{background:#fef2f2;border-left:3px solid #dc2626;padding:8px 12px;border-radius:0 6px 6px 0;font-size:13px;margin:10px 0;}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-top:12px;}
.panel{border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;background:#fff;}
.panel-title{font-size:12px;padding:7px 14px;background:#eef2f7;font-weight:700;}
pre{margin:0;padding:12px 14px;white-space:pre-wrap;word-break:break-word;font-family:Consolas,"Microsoft YaHei",monospace;font-size:12px;line-height:1.7;}
</style></head><body>
<h1>脱敏差异对照（降级版）：%s</h1>
<span class="badge %s">风险等级：%s</span>
<ul>%s</ul>
%s
<div class="grid"><div class="panel"><div class="panel-title">原文</div><pre>%s</pre></div>
<div class="panel"><div class="panel-title">脱敏后</div><pre>%s</pre></div></div>
</body></html>""" % (html.escape(rel), html.escape(rel), cls, html.escape(risk),
                     reason_html, err_html, old_text, new_text)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(doc)
    return out_path
