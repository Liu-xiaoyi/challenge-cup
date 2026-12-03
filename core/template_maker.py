# -*- coding: utf-8 -*-
"""标准材料模板生成器（源头治理）。

同学要写策划书/申报表时，填几项基本信息，一键生成：
  1. 标准命名的申报表 .docx（表格结构、字段名与本工具的提取规则完全一致）
  2. 标准命名的策划书 .docx（章节结构统一，正文留空给同学填）
  3. 填写说明.txt（文件名/命名规则/提交要求）

设计目标：生成的文件从"出生"起就能被本工具直接读：
- 文件名含"申报表"/"策划书" → collect_forms / anonymize / sorter 能识别
- 申报表字段名严格用 作品名称/负责人/联系电话/所属学院/指导教师/团队成员
  → summary_form._first_match 和 dedup 能精确提取
- 策划书正文开头写"项目策划书" → normalizer 判类型=策划书，高置信度
- 只生成新副本，绝不改动任何已有文件
"""
import datetime
import os
import re
import shutil
import zipfile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

# 标准章节：策划书统一结构（正文留空）
PLAN_SECTIONS = [
    ("一、项目背景与意义", "（请说明项目要解决什么问题、应用场景、现有方案的不足）"),
    ("二、技术方案与实现", "（请说明核心原理、系统组成、关键技术与实现路径）"),
    ("三、创新点与特色", "（请逐条列出与已有方案相比的创新之处）"),
    ("四、实施计划与进度", "（请按阶段列出时间安排与里程碑）"),
    ("五、预期成果与应用前景", "（请说明可交付成果、应用价值与推广前景）"),
]

# 申报表字段顺序：与本工具提取、汇总表标准列保持一致
FORM_FIELDS = [
    ("作品名称", "project"),
    ("项目负责人", "head"),
    ("联系电话", "phone"),
    ("所属学院", "college"),
    ("指导教师", "teacher"),
    ("团队成员", "members"),
]


def safe_name(s, maxlen=60):
    """文件名安全化：去掉 Windows 非法字符、首尾空格与点。"""
    s = str(s or "").strip()
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "_", s)
    s = re.sub(r"\s+", " ", s).strip(" .")
    return s[:maxlen] or "未命名"


def _set_cn_font(run, name="宋体", size=11, bold=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), name)
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)


def _para(doc, text, size=11, bold=False, align=None, hint=False):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    _set_cn_font(r, size=size)
    r.bold = bold
    if hint:
        r.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)
    return p


def _value(info, key):
    v = info.get(key, "")
    if isinstance(v, (list, tuple)):
        return "、".join(str(x) for x in v if str(x).strip())
    return str(v or "").strip()


def make_form_docx(info, path):
    """生成标准申报表。"""
    doc = Document()
    # 正文开头明确写"作品申报书"，normalizer 据此高置信度判为申报表
    _para(doc, "作品申报书", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _para(doc, "示例大学“挑战杯”大学生课外学术科技作品竞赛", size=11,
          align=WD_ALIGN_PARAGRAPH.CENTER)
    _para(doc, "")

    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    for label, key in FORM_FIELDS:
        row = table.add_row().cells
        r0 = row[0].paragraphs[0].add_run(label)
        _set_cn_font(r0, bold=True)
        r1 = row[1].paragraphs[0].add_run(_value(info, key))
        _set_cn_font(r1)

    _para(doc, "")
    _para(doc, "填写说明", size=12, bold=True)
    _para(doc, "1. 请按实际信息填写上表，团队成员用顿号“、”分隔，最多 10 人。", hint=True)
    _para(doc, "2. 保持蓝色字段名不变，程序按这些字段名读取信息。", hint=True)
    _para(doc, "3. 提交时文件名保持为“编号_项目名_申报表.docx”，不要改动。", hint=True)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    doc.save(path)
    return path


def make_plan_docx(info, path):
    """生成标准策划书。章节统一，正文留空。"""
    doc = Document()
    _para(doc, "项目策划书", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _para(doc, _value(info, "project") or "（请填写作品名称）", size=13,
          bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    _para(doc, "")

    table = doc.add_table(rows=0, cols=2)
    table.style = "Table Grid"
    for label, key in [("作品名称", "project"), ("项目负责人", "head"),
                       ("所属学院", "college"), ("团队成员", "members")]:
        row = table.add_row().cells
        r0 = row[0].paragraphs[0].add_run(label)
        _set_cn_font(r0, bold=True)
        r1 = row[1].paragraphs[0].add_run(_value(info, key))
        _set_cn_font(r1)

    _para(doc, "")
    for title, hint in PLAN_SECTIONS:
        _para(doc, title, size=13, bold=True)
        _para(doc, hint, hint=True)
        for _ in range(4):
            _para(doc, "")
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    doc.save(path)
    return path


def make_readme(info, path, form_name, plan_name):
    lines = [
        "标准材料包 · 填写说明",
        "=" * 32,
        "作品名称：" + _value(info, "project"),
        "项目负责人：" + _value(info, "head"),
        "所属学院：" + _value(info, "college"),
        "",
        "里面有两份文件：",
        "1. " + form_name + "　申报表（信息表）",
        "2. " + plan_name + "　策划书（正文按五个章节写）",
        "",
        "提交要求（很重要）：",
        "· 不要改文件名里的“申报表”“策划书”四个字，也不要改成 .doc。",
        "· 不要改申报表里的蓝色字段名（作品名称、项目负责人…）。",
        "· 团队成员用顿号“、”分隔，例如：张三、李四、王五。",
        "· 两份文件放在同一个文件夹里交上来即可。",
        "",
        "这样交上来的材料，审核时可以直接查重、脱敏、生成汇总表，不用再手工整理。",
    ]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return path


def make_package(info, out_root, number="", zip_it=True):
    """生成一个项目的标准材料包，返回路径清单。"""
    project = safe_name(info.get("project", ""))
    college = safe_name(info.get("college", ""))
    seq = safe_name(number or "001", 20)
    folder = safe_name(f"{seq}_{project}")
    dst_dir = os.path.join(out_root, "标准材料包", folder)
    if os.path.exists(dst_dir):
        stamp = datetime.datetime.now().strftime("%H%M%S_%f")
        dst_dir = os.path.join(out_root, "标准材料包", f"{folder}_{stamp}")
    os.makedirs(dst_dir, exist_ok=True)

    form_name = f"{seq}_{project}_申报表.docx"
    plan_name = f"{seq}_{project}_策划书.docx"
    form_path = make_form_docx(info, os.path.join(dst_dir, form_name))
    plan_path = make_plan_docx(info, os.path.join(dst_dir, plan_name))
    readme_path = make_readme(info, os.path.join(dst_dir, "填写说明.txt"),
                              form_name, plan_name)

    zip_path = ""
    if zip_it:
        zip_path = os.path.join(out_root, "标准材料包", f"{folder}.zip")
        if os.path.exists(zip_path):
            zip_path = os.path.join(out_root, "标准材料包",
                                    f"{folder}_{datetime.datetime.now().strftime('%H%M%S_%f')}.zip")
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for p in (form_path, plan_path, readme_path):
                zf.write(p, arcname=os.path.basename(p))

    return {
        "dir": dst_dir, "files": [form_path, plan_path, readme_path],
        "zip": zip_path, "form": form_path, "plan": plan_path,
        "names": [form_name, plan_name],
    }
