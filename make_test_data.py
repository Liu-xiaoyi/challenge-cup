# -*- coding: utf-8 -*-
"""生成测试材料，仅用于验证工具是否正常工作。"""
import os

BASE = os.path.dirname(os.path.abspath(__file__))
TEST = os.path.join(BASE, "测试数据")

from docx import Document
import fitz


def make_docx(path, name, phone, sid, teacher, college, project):
    doc = Document()
    doc.add_heading("挑战杯项目策划书", 0)
    doc.add_paragraph(f"项目名称：{project}")
    doc.add_paragraph(f"项目负责人姓名：{name}")
    doc.add_paragraph(f"学号：{sid}")
    doc.add_paragraph(f"联系电话：{phone}")
    doc.add_paragraph(f"指导老师：{teacher}")
    doc.add_paragraph(f"所在学院：{college}")
    doc.add_paragraph("一、项目背景")
    doc.add_paragraph("本项目针对校园实际需求展开，具有广阔的应用前景。")
    doc.add_paragraph("二、实施方案")
    doc.add_paragraph("团队将分阶段推进研发工作，确保按期完成既定目标。")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "团队成员"
    table.cell(0, 1).text = f"{name}、王五"
    table.cell(1, 0).text = "联系方式"
    table.cell(1, 1).text = phone
    doc.save(path)


def make_pdf(path, name, phone, sid, teacher, college, project):
    doc = fitz.open()
    page = doc.new_page()
    # PyMuPDF 内置简体中文字体：不依赖系统字体文件、跨平台、不会嵌入整套 TTC
    font = "china-s"
    lines = [
        "挑战杯项目策划书",
        f"项目名称：{project}",
        f"项目负责人姓名：{name}",
        f"学号：{sid}",
        f"联系电话：{phone}",
        f"指导老师：{teacher}",
        f"所在学院：{college}",
        "一、项目背景",
        "本项目针对校园实际需求展开，具有广阔的应用前景。",
    ]
    y = 60
    for line in lines:
        page.insert_text((50, y), line, fontsize=12, fontname=font)
        y += 28
    doc.save(path)
    doc.close()


def main():
    os.makedirs(TEST, exist_ok=True)
    # 张三 报了两个项目（重复），李四 报了一个
    make_docx(os.path.join(TEST, "01_智能小车策划书.docx"), "张三", "13800138001", "20220011", "示例老师", "示例学院", "智能小车")
    make_pdf(os.path.join(TEST, "02_环境监测策划书.pdf"), "张三", "13800138001", "20220011", "示例老师", "示例学院", "环境监测")
    make_docx(os.path.join(TEST, "03_智慧农业策划书.docx"), "李四", "13900139002", "20220022", "示例老师", "示例学院乙", "智慧农业")
    print("测试材料已生成：", TEST)


if __name__ == "__main__":
    main()
