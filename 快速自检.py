# -*- coding: utf-8 -*-
"""一条命令验证所有已固化基线 + 容错回归。

用法：
    cd <仓库目录>
    pip install -r requirements.txt
    python 快速自检.py

默认只跑合成样本回归，不依赖任何本机私有材料，clone 后可直接运行。
若要用自己的真实材料做额外回归，设置环境变量（缺失即跳过）：
    TZB_REAL_DIR=<整理后材料目录>
    TZB_REAL_DATASETS=<目录A>:<项目数>:<多报人数>,<目录B>:...
    TZB_REAL_ZIP / TZB_REAL_TARGET / TZB_REAL_ENTRY    # 原件逐字节守护

不启动服务、不改动任何原始材料。仅在第 [4] 节的系统临时目录里生成
合成样本，跑完立即清理。改完代码后先跑这个，数字对不上再定位原因。

2026-12-02 扩充说明：
  老基线只测「整理后」的规范命名目录，天然测不出文件名依赖与格式硬编码。
  第 [4] 节专门覆盖：改名不变性、脱敏筛选覆盖率、变体表头/列换序/无表头、
  电话与姓名的格式变体、词表双收录、项目归并键统一、未支持格式不静默、
  读 0 行强制告警、覆盖率不额外解析材料、文案与实现一致性。
"""
import os
import sys
import time
import tempfile
import shutil

ROOT = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ROOT)

try:
    from openpyxl import Workbook
    from core import (dedup, summary_form, authority, docclass, textclean,
                      tablemap, registry as registry_mod)
except Exception as e:
    print("导入失败：", e)
    print("请确认在项目根目录运行，且依赖已安装（pip install -r requirements.txt）")
    sys.exit(1)

LIXUE = os.environ.get("TZB_REAL_DIR", "").strip()
DATASETS = []
for _spec in os.environ.get("TZB_REAL_DATASETS", "").split(","):
    _spec = _spec.strip()
    if not _spec:
        continue
    _parts = _spec.rsplit(":", 2)
    if len(_parts) == 3 and _parts[1].isdigit() and _parts[2].isdigit():
        DATASETS.append((_parts[0], int(_parts[1]), int(_parts[2])))

results = []
skipped = []


def check(label, actual, expected, tolerance=0):
    if tolerance:
        ok = abs(actual - expected) <= tolerance
        hint = "%d (预期 %d±%d)" % (actual, expected, tolerance)
    else:
        ok = actual == expected
        hint = "%d (预期 %d)" % (actual, expected)
    print("  %s %-30s %s" % ("PASS" if ok else "FAIL", label, hint))
    results.append((label, ok))
    return ok


def ck(label, ok, detail=""):
    print("  %s %-30s %s" % ("PASS" if ok else "FAIL", label, detail))
    results.append((label, bool(ok)))
    return ok


print("=" * 68)
print("挑战杯审核助手 · 快速自检（基线 + 容错回归）")
print("=" * 68)

# ---------- 1. 本机真实材料查重（可选） ----------
print("\n[1] 本机真实材料查重基线（未配置则跳过）")
if not DATASETS:
    print("  SKIP 未设置 TZB_REAL_DATASETS；公开仓库默认只跑合成回归")
    skipped.append("本机材料查重")
for folder, exp_projects, exp_dups in DATASETS:
    if not os.path.isdir(folder):
        print("  SKIP %s（不存在）" % folder)
        skipped.append(folder)
        continue
    t0 = time.time()
    try:
        projects, dups = dedup.check(folder, progress=lambda s: None)
    except Exception as e:
        print("  FAIL %s 查重异常：%s" % (folder, e))
        results.append((folder, False))
        continue
    print("\n  %s  [%.1fs]" % (folder, time.time() - t0))
    check("项目数", len(projects), exp_projects)
    check("多报人数", len(dups), exp_dups)

# ---------- 2. 本机整理后材料目录（可选） ----------
print("\n[2] 本机整理后材料目录（未配置则跳过）")
print("  注：以下预期值来自一份特定内部样本，换样本请自行调整预期，")
print("      不要把样本内数字当成通用通过率。")
if not LIXUE or not os.path.isdir(LIXUE):
    print("  SKIP 未设置 TZB_REAL_DIR 或目录不存在")
    skipped.append("整理目录细项")
else:
    t0 = time.time()
    forms = summary_form.collect_forms(LIXUE, progress=lambda s: None)
    with_data = sum(1 for f in forms if f.get("head") or f.get("members"))
    print("  申报表提取  [%.1fs]" % (time.time() - t0))
    check("申报表份数", len(forms), 13)
    check("有负责人/成员的份数", with_data, 13)

    t0 = time.time()
    try:
        summary = summary_form.find_summary(LIXUE)
        res = summary_form.check_summary(forms, summary)
        print("  汇总表核对  [%.1fs]" % (time.time() - t0))
        check("missing（申报表有、汇总表无）", len(res["missing"]), 0)
        check("extra（汇总表有、申报表无）", len(res["extra"]), 0)
        print("       注：issues 有 %d 条是字段细节差异（笔误/空栏），不是 BUG" % res["issue_count"])
    except Exception as e:
        print("  FAIL 汇总表核对异常：%s" % e)
        results.append(("汇总表核对", False))

    t0 = time.time()
    projects, dups = dedup.check(LIXUE, progress=lambda s: None)
    print("  查重  [%.1fs]" % (time.time() - t0))
    check("项目数", len(projects), 13)
    check("多报人数", len(dups), 6)

    t0 = time.time()
    auth = authority.collect_authority(LIXUE, progress=lambda s: None)
    print("  权威词表  [%.1fs]" % (time.time() - t0))
    check("姓名", len(auth["姓名"]), 78, tolerance=3)
    check("教师", len(auth["教师"]), 18, tolerance=3)
    check("电话", len(auth["电话"]), 13, tolerance=2)
    check("项目", len(auth["项目"]), 27, tolerance=5)

# ---------- 3. 关键依赖 ----------
print("\n[3] 关键依赖")
for mod in ("docx", "openpyxl", "fitz", "PIL", "olefile", "rapidocr_onnxruntime", "onnxruntime"):
    try:
        __import__(mod)
        print("  PASS 依赖模块：%s" % mod)
        results.append((mod, True))
    except Exception as e:
        print("  FAIL 依赖模块：%s（%s）" % (mod, e))
        results.append((mod, False))

# ---------- 4. 容错回归（合成样本） ----------
print("\n[4] 容错回归（合成样本 · 系统临时目录 · 跑完清理）")
TMP = tempfile.mkdtemp(prefix="tzb_check_")
try:
    form_text = ("挑战杯作品申报书\n作品名称：智能小车控制系统设计\n"
                 "姓名 学号 联系电话\n张三 20220011 13800138000\n指导教师：李四")
    plan_text = ("项目策划书\n第一章 项目背景\n本作品面向智能小车控制。\n"
                 "团队成员：张三、李四")

    def make(fn, sub=""):
        d = os.path.join(TMP, sub) if sub else TMP
        os.makedirs(d, exist_ok=True)
        p = os.path.join(d, fn)
        open(p, "wb").close()
        return p

    def mk_xlsx(case, fname, rows):
        d = os.path.join(TMP, "sum_" + case)
        os.makedirs(d, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        for r in rows:
            ws.append(r)
        wb.save(os.path.join(d, fname))
        wb.close()
        return d

    # 4.1 分类不依赖文件名（空文件 + 直接传正文，不读盘）
    kinds = [docclass.analyze(make(fn, "cls"), form_text)["kind"]
             for fn in ("001_甲项目_申报表.docx", "随便起的名字.docx", "扫描件_no_name.pdf")]
    ck("申报表分类·改名不变", all(k == "申报表" for k in kinds), str(kinds))
    kinds = [docclass.analyze(make(fn, "cls"), plan_text)["kind"]
             for fn in ("003_甲项目_策划书.docx", "附件A.docx", "论文.pdf", "+PPT.pdf")]
    ck("策划书分类·改名不变", all(k == "策划书" for k in kinds), str(kinds))

    # 4.2 脱敏筛选按内容，不按「策划书/计划书/方案书」三个词
    hits = [docclass.is_anonymizable(make(fn, "anon"), plan_text)[0]
            for fn in ("附件A.docx", "论文.pdf", "项目书.pdf", "+PPT.pdf", "无标题.docx")]
    ck("脱敏筛选·不含类型词也命中", all(hits), "%d/5 份" % sum(hits))
    ck("脱敏筛选·申报表不误入",
       not docclass.is_anonymizable(make("申报表.pdf", "anon"), form_text)[0])

    # 4.3 扫描件正文无信号时，文件名只作低置信度兜底
    item = docclass.analyze(make("随便_申报表.pdf", "cls"), "1 2 3 页码")
    ck("扫描件·文件名低置信兜底",
       item["kind"] == "申报表" and item["confidence"] == "低",
       "%s/%s" % (item["kind"], item["confidence"]))

    # 4.4 汇总表格式容错：名字、表头别名、列顺序、无表头、数字单元格
    STD = ["作品名称", "负责人", "联系电话", "合作者"]
    DATA = [
        ["智能小车控制系统设计", "张三", "13800138000", "李四、王五"],
        ["环境监测平台开发", "张三", "13900139000", "赵六、钱七"],
        ["智慧农业物联网方案", "李四", "13700137000", "孙八、周九"],
        ["服务机器人结构设计", "王五", "13600136000", "吴十、郑一"],
    ]
    cases = [
        ("标准表头+名字含汇总", "汇总表.xlsx", [STD] + DATA),
        ("名字不含汇总", "报名统计.xlsx", [STD] + DATA),
        ("名字含「报告」", "挑战杯作品汇总报告.xlsx", [STD] + DATA),
        ("变体表头别名", "汇总表.xlsx",
         [["作品标题", "学生姓名", "手机号码", "团队成员"]] + DATA),
        ("列换序·电话首列", "汇总表.xlsx",
         [["手机号码", "团队成员", "学生姓名", "作品标题"]]
         + [[r[2], r[3], r[1], r[0]] for r in DATA]),
        ("无表头·电话首列", "汇总表.xlsx",
         [[r[2], r[1], r[0], r[3]] for r in DATA]),
        ("电话为数字单元格", "汇总表.xlsx",
         [STD] + [[r[0], r[1], int(r[2]), r[3]] for r in DATA]),
    ]
    for title, fname, rows in cases:
        d = mk_xlsx(title.replace("·", "_").replace("+", "_"), fname, rows)
        try:
            recs, dups, meta = dedup.check_ex(d)
            ok = len(recs) == 4 and not meta["degraded"]
            detail = "项目=%d 多报=%d 退化=%s" % (len(recs), len(dups), meta["degraded"])
        except Exception as e:
            ok, detail = False, "异常：" + str(e)
        ck("汇总表·" + title, ok, detail)

    # 4.5 读 0 行必须显式告警，不能静默归零
    empty = os.path.join(TMP, "empty_case")
    os.makedirs(empty, exist_ok=True)
    _, _, meta = dedup.check_ex(empty)
    ck("读 0 行强制告警", bool(meta["degraded"] and meta["degrade_reason"]),
       meta["degrade_reason"][:36])

    # 4.6 统一清洗层
    phones = ["13800138000", "138-0013-8000", "138 0013 8000",
              "１３８００１３８０００", "+86 13800138000"]
    ck("电话归一·5 种写法",
       all(textclean.norm_phone(p) == "13800138000" for p in phones))
    ck("成员拆分·空格分隔", len(textclean.split_people("张三 李四 王五")) == 3)
    ck("项目名标点归一",
       textclean.compare_key("Blender–Unity 虚拟仿真") ==
       textclean.compare_key("Blender-Unity 虚拟仿真") and
       textclean.compare_key("糖伴（SugarMate）控糖APP") ==
       textclean.compare_key("糖伴(SugarMate)控糖APP"))
    ck("人名·少数民族/生僻与标签词",
       textclean.is_person("阿依古丽·买买提") and textclean.is_person("欧阳明月")
       and not textclean.is_person("作品名称"))

    # 4.7 带格式的电话必须同时以原文/归一写法进权威词表
    d = mk_xlsx("phone_fmt", "汇总表.xlsx",
                [STD] + [["智能小车控制系统设计", "张三", "138-0013-8000", "李四、王五"]])
    au = authority.collect_authority(d)
    ck("词表·带格式电话双收录",
       "138-0013-8000" in au["电话"] and "13800138000" in au["电话"],
       str(au["电话"]))

    # 4.8 项目归并键：编号优先，同一命名空间
    p1 = make("申报表.pdf", "001")
    p2 = make("策划书.docx", "001")
    keys = [docclass.project_key(p1, form_text), docclass.project_key(p2, ""),
            textclean.project_key(name="智能小车控制系统设计", number="001"),
            textclean.project_key(number="001")]
    ck("项目归并键·同一命名空间", len(set(keys)) == 1, str(keys))

    # 4.9 未支持格式与覆盖率不静默、不额外解析
    # 2026-12-03：.pptx 已按用户确认纳入 SUPPORTED，用例改用 .mp4 占位，
    # 并单独断言 PPT 不再被当成「未支持格式」而静默跳过。
    d = os.path.join(TMP, "unsup")
    os.makedirs(d, exist_ok=True)
    open(os.path.join(d, "演示.pptx"), "wb").close()
    open(os.path.join(d, "说明.txt"), "wb").close()
    open(os.path.join(d, "录像.mp4"), "wb").close()
    reg = registry_mod.build(d)
    ck("未支持格式显式报告", reg.unsupported_report()["总数"] == 2,
       str(reg.unsupported_report()["按格式"]))
    ck("PPT 纳入格式白名单", os.path.join(d, "演示.pptx") in reg.supported,
       "supported=%d" % len(reg.supported))
    reg2 = registry_mod.build(mk_xlsx("lazy", "汇总表.xlsx", [STD] + DATA))
    reg2.coverage_report()
    ck("覆盖率不触发全量解析", len(reg2._analysis) == 0,
       "实际解析=%d" % len(reg2._analysis))

    # 4.9b 压缩包只读展开：GBK 名还原、防越界、RAR 显式告警
    from core import config, pack, pptx_safe, anonymize
    import zipfile
    ck("压缩包 GBK 中文名还原",
       pack.fix_name("╔τ╗ß╡≈▓Θ▒¿╕µ_▓╬╚ⁿ┼┼░µ░µ.docx") == "社会调查报告_参赛排版版.docx",
       pack.fix_name("╔τ╗ß╡≈▓Θ▒¿╕µ_▓╬╚ⁿ┼┼░µ░µ.docx"))
    ck("压缩包防 zip-slip",
       pack.safe_rel("C:/evil.docx") is None
       and not pack.safe_rel("../../evil.docx").startswith(".."),
       "%r / %r" % (pack.safe_rel("C:/evil.docx"), pack.safe_rel("../../evil.docx")))
    _pdir = os.path.join(TMP, "pack_case")
    os.makedirs(_pdir, exist_ok=True)
    with zipfile.ZipFile(os.path.join(_pdir, "材料包.zip"), "w") as _z:
        _z.writestr("中文目录/策划书.docx", b"fake-docx")
        _z.writestr("../../越界.txt", b"evil")
    with open(os.path.join(_pdir, "不能读.rar"), "wb") as _f:
        _f.write(b"Rar!")
    _exp, _rep = pack.expand_archives(_pdir, os.path.join(TMP, "pack_out"))
    ck("压缩包展开并纳入扫描", _exp is not None and _rep["展开文件数"] == 2,
       str(_rep["展开文件数"]))
    ck("RAR 不静默跳过", len(_rep["无法解析"]) == 1
       and "人工解压" in _rep["无法解析"][0]["原因"],
       str(_rep["无法解析"]))
    _reg3 = registry_mod.build(_pdir, os.path.join(TMP, "pack_out"),
                               extra_roots=[_exp] if _exp else None)
    ck("展开目录进入共享扫描层",
       any(p.endswith("策划书.docx") for p in _reg3.supported),
       "supported=%d" % len(_reg3.supported))

    # 4.9c PPT 脱敏：文字层 XXX + 文档属性清理 + 残留核验
    _cfg = config.with_defaults({
        "固定敏感词": ["示例学院", "测试作者"],
        "指导老师姓名": ["王老师"], "学院名称": [], "其他需脱敏词": [],
    })
    _ppt = os.path.join(TMP, "demo.pptx")
    _slide = ('<?xml version="1.0"?><p:sld xmlns:a="http://schemas.openxmlformats.org/'
              'drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/'
              'presentationml/2006/main"><p:cSld><p:spTree>'
              '<a:p><a:r><a:t>示例学院 答辩</a:t></a:r></a:p>'
              '<a:p><a:r><a:t>负责人 测试作者</a:t></a:r></a:p>'
              '<a:p><a:r><a:t>指导教师 王老师</a:t></a:r></a:p>'
              '</p:spTree></p:cSld></p:sld>')
    _core = ('<?xml version="1.0"?><cp:coreProperties '
             'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/'
             'core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
             '<dc:creator>测试作者</dc:creator><cp:lastModifiedBy>测试作者</cp:lastModifiedBy>'
             '<dc:title>项目汇报</dc:title></cp:coreProperties>')
    with zipfile.ZipFile(_ppt, "w") as _z:
        _z.writestr("ppt/slides/slide1.xml", _slide)
        _z.writestr("docProps/core.xml", _core)
    _pdst = os.path.join(TMP, "demo_脱敏.pptx")
    _st = pptx_safe.anonymize_pptx(_ppt, _pdst, _cfg)
    with zipfile.ZipFile(_pdst) as _z:
        _sx = _z.read("ppt/slides/slide1.xml").decode("utf-8")
        _cx = _z.read("docProps/core.xml").decode("utf-8")
    ck("PPT 文字层敏感词被替换",
       _st["hits"] >= 3 and "示例学院" not in _sx
       and "测试作者" not in _sx and "王老师" not in _sx and "XXX" in _sx,
       "hits=%d" % _st["hits"])
    ck("PPT 文档属性作者被清理",
       "<dc:creator></dc:creator>" in _cx
       and "<cp:lastModifiedBy></cp:lastModifiedBy>" in _cx,
       str(_st["meta_cleaned"])[:60])
    ck("PPT 残留自检通过", pptx_safe.verify_pptx(_pdst, _cfg)[0],
       str(pptx_safe.verify_pptx(_pdst, _cfg)[1])[:60])
    with open(os.path.join(ROOT, "server.py"), encoding="utf-8") as _f:
        _sv_all = _f.read()
    ck("PPT 一律纳入且需人工核对",
       docclass.is_anonymizable(_ppt, "")[0]
       and "Word/PDF/PPT/图片" in _sv_all,
       "见 is_anonymizable .pptx 分支")

    # 4.9d 用户确认「封面只挡指导老师」：封面教师被挡、成员保留、正文全挡
    from docx import Document as _Doc
    _dw = os.path.join(TMP, "封面.docx")
    _doc = _Doc()
    _doc.add_paragraph("指导教师：王老师")
    _doc.add_paragraph("团队成员：李同学")
    _doc.add_page_break()
    _doc.add_paragraph("正文联系人：李同学，单位：示例学院")
    _doc.save(_dw)
    _auth = {"姓名": ["李同学"], "教师": [], "学院": [], "学号": [],
             "电话": [], "专业班级": [], "项目": []}
    _dd = os.path.join(TMP, "封面_脱敏.docx")
    anonymize.anonymize_docx(_dw, _dd, _cfg, [], graded=True,
                             cover_words=["王老师"], authority=_auth)
    _out = _Doc(_dd)
    _paras = [p.text for p in _out.paragraphs]
    _cover = "\n".join(_paras[:2])
    _body = "\n".join(_paras[2:])
    ck("封面只挡指导教师",
       "王老师" not in _cover and "李同学" in _cover
       and "李同学" not in _body and "示例学院" not in _body,
       "封面=%r 正文=%r" % (_cover[:40], _body[:40]))
    ck("封面教师词参与残留自检",
       anonymize.verify_docx(_dd, _auth, graded=True,
                             cover_words=["王老师"])[0],
       "默认词表为空时封面也应能自检出教师残留")

    # 4.9e 静态回归：服务端不许再把自动教师词覆盖成空表
    with open(os.path.join(ROOT, "server.py"), encoding="utf-8") as f:
        _sv = f.read()
    ck("封面教师词不被空表覆盖",
       "auto_teacher_words = list(auth.get(\"教师\", []))" in _sv
       and "cover_words=auto_teachers" in _sv,
       "见 12-03 真实样本实测")

    # 4.10 静态回归：文案与实现不许再说「文件名需含申报表」
    with open(os.path.join(ROOT, "server.py"), encoding="utf-8") as f:
        src = f.read()
    with open(os.path.join(ROOT, "index.html"), encoding="utf-8") as f:
        html = f.read()
    ck("脱敏不再按文件名三词筛选",
       '策划书" in fn or "计划书" in fn' not in src)
    ck("错误文案不再要求文件名", "文件名需含" not in src)
    ck("前端不再写「非策划书」", "跳过 · 非策划书" not in html)

    # 4.11 纸质核查清单与编号对照（真实流程第一关）
    from core import paper_check
    from openpyxl import load_workbook as _load_wb
    pdir = os.path.join(TMP, "paper_items")
    os.makedirs(pdir, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.append(STD)
    for r_ in DATA:
        ws.append(r_)
    wb.save(os.path.join(pdir, "汇总表.xlsx"))
    wb.close()
    for i in range(1, 5):
        sub = os.path.join(pdir, "%03d_项目%d" % (i, i))
        os.makedirs(sub, exist_ok=True)
        make("申报表.pdf", os.path.relpath(sub, TMP))
    out1 = os.path.join(TMP, "纸质核查清单.xlsx")
    r = paper_check.build_checklist(pdir, out_path=out1)
    ck("纸质清单·预填行数", r["rows"] == 4 and r["missing_number"] == 0,
       "行=%d 缺编号=%d" % (r["rows"], r["missing_number"]))
    _wb = _load_wb(out1)
    _ws = _wb.active
    blank = all(_ws.cell(row=2, column=c).value in (None, "") for c in range(6, 15))
    head_filled = bool(_ws.cell(row=2, column=3).value)
    _wb.close()
    ck("纸质清单·核查列留空", blank)
    ck("纸质清单·负责人预填", head_filled)
    c1 = paper_check.compare_numbers(pdir, paper_numbers="001-003",
                                     out_path=os.path.join(TMP, "编号对照表.xlsx"))
    ck("编号对照·多余电子材料", c1["多余电子材料"] == ["4"], str(c1["多余电子材料"]))
    c2 = paper_check.compare_numbers(pdir, paper_numbers="001-006")
    ck("编号对照·缺失电子材料", c2["缺失电子材料"] == ["5", "6"],
       str(c2["缺失电子材料"]))
    ck("编号对照·区间解析",
       paper_check.normalize_numbers("001-005") == ["1", "2", "3", "4", "5"])

    # 4.12 输出目录是材料目录父级时，不能把待审核材料静默滤掉
    from core import extractor as _ex
    wdir = mk_xlsx("walk", "汇总表.xlsx", [STD] + DATA)
    seen = [f for _, _, fs in _ex.source_walk(wdir, TMP) for f in fs]
    ck("输出目录为父级仍扫描材料", any(f.lower().endswith(".xlsx") for f in seen),
       "%d 个文件" % len(seen))
    prod = os.path.join(wdir, "已脱敏")
    os.makedirs(prod, exist_ok=True)
    open(os.path.join(prod, "不该被扫.docx"), "wb").close()
    seen2 = [f for _, _, fs in _ex.source_walk(wdir, prod) for f in fs]
    ck("产物目录仍被排除", "不该被扫.docx" not in seen2, str(seen2))

    # 4.13 「文件名全乱」实测发现的静默错误回归（2026-12-02 二次加固）
    # 这三类失败的共同点：结果看着正常，实际错得离谱，且没有告警。
    from core import docclass as _dc

    # (1) 程序产物表改名后必须仍被排除。过去 31 行的「整理对照表」被当汇总表
    #     读进查重，项目数 13→45、多报 6→19 人。
    prod_dir = os.path.join(TMP, "prod_renamed")
    os.makedirs(prod_dir, exist_ok=True)
    _wb = Workbook()
    _ws = _wb.active
    _ws.append(["序号", "判定类型", "置信度", "项目名", "负责人", "原文件名", "整理后路径"])
    _ws.append([1, "申报表", "高", "智能小车", "张三", "申报表.pdf", r"D:\x\001\申报表.pdf"])
    _wb.save(os.path.join(prod_dir, "附件A.xlsx"))
    _wb.close()
    ck("产物表改名仍被排除",
       not _dc.is_summary(os.path.join(prod_dir, "附件A.xlsx")))

    # (2) 多张汇总表：去重合并 + 强制告警，不静默逐行累加
    multi = os.path.join(TMP, "multi_sum")
    os.makedirs(multi, exist_ok=True)
    for nm in ("统计表.xlsx", "补报表.xlsx"):
        _wb = Workbook()
        _ws = _wb.active
        _ws.append(STD)
        for r_ in DATA:
            _ws.append(r_)
        _wb.save(os.path.join(multi, nm))
        _wb.close()
    recs, dups, meta = dedup.check_ex(multi)
    ck("多汇总表去重且有告警",
       len(recs) == 4 and meta["multi_summary"] and meta["merged_rows"] == 4
       and any("汇总表" in w for w in meta["warnings"]),
       "项目=%d 合并=%d 告警=%d" % (len(recs), meta["merged_rows"], len(meta["warnings"])))

    # (3) 成员列不能丢：老推断假设「成员列在电话左边」，放右边就静默归零多报
    nohead = mk_xlsx("nohead_right", "汇总表.xlsx",
                     [[r[0], r[1], r[2], r[3]] for r in DATA])
    recs, dups, _ = dedup.check_ex(nohead)
    ck("无表头·成员列在电话右侧", len(recs) == 4 and len(dups) == 3,
       "项目=%d 多报=%d" % (len(recs), len(dups)))
    team = mk_xlsx("team_col", "随便.xlsx",
                   [["课题名称", "第一作者", "联系方式", "队员"]] + DATA)
    recs, dups, _ = dedup.check_ex(team)
    ck("队员列·一格多人可拆分", len(recs) == 4 and len(dups) == 3,
       "项目=%d 多报=%d" % (len(recs), len(dups)))

    # (4) 弱信号扫描件：正文与文件名都无线索时，隐私优先纳入脱敏
    import fitz as _fitz
    weak_dir = os.path.join(TMP, "weak_pdf")
    os.makedirs(weak_dir, exist_ok=True)
    _pdf = _fitz.open()
    _pg = _pdf.new_page()
    _pg.insert_text((60, 90), "Project Plan / Page 1", fontsize=12)
    _wp = os.path.join(weak_dir, "001.pdf")
    _pdf.save(_wp)
    _pdf.close()
    need, verdict = _dc.is_anonymizable(_wp)
    ck("弱信号扫描件改名仍纳入脱敏",
       need and verdict.get("safety_default") and verdict["confidence"] == "低",
       "%s/%s" % (verdict["kind"], verdict["confidence"]))

    # (5) 原件守护（可选）：原始材料必须与 zip 逐字节一致，防止探针写穿原件。
    #     公开仓库不附带任何真实材料，未配置环境变量时明确记为 SKIP。
    import zipfile as _zf
    _zip = os.environ.get("TZB_REAL_ZIP", "")
    _entry = os.environ.get("TZB_REAL_ENTRY", "")
    _target = os.environ.get("TZB_REAL_TARGET", "") or (
        os.path.join(LIXUE, os.environ.get("TZB_REAL_TARGET_NAME", ""))
        if LIXUE else "")
    if _target and _entry and os.path.isfile(_target) and os.path.isfile(_zip):
        with _zf.ZipFile(_zip) as _z:
            _raw = _z.read(_entry)
        ck("原件未被改写（与 zip 一致）", open(_target, "rb").read() == _raw,
           "%d 字节" % len(_raw))
    else:
        ck("原件守护", True, "SKIP 未提供真实材料与 zip")
        skipped.append("原件守护")

    # (6) 2026-12-03 收尾复测：文件名 + 目录名全乱时，脱敏必须端到端 14/14。
    #     昨天最后修的「弱信号 PDF 判申报表·低」修复只做过快速验证，这里把
    #     7 组命名扰动 × 2 份材料（Word 策划书 + 弱信号 PDF）整条链路固化。
    #     铁律：纯 shutil.copyfile + 唯一文件名，禁止 os.link / copy2 回退。
    from core import anonymize as _an
    from core.config import DEFAULT_CONFIG as _DEF
    from docx import Document as _Document
    from io import BytesIO as _BytesIO
    import numpy as _np
    from PIL import Image as _Image

    _cfg = dict(_DEF)
    _cfg.update({"固定敏感词": ["李老师"], "指导老师姓名": ["李老师"],
                 "学院名称": ["示例学院"], "电话正则": r"1[3-9]\d{9}"})
    _auth = {"姓名": [], "学号": [], "电话": ["13800138000"], "专业班级": [],
             "学院": ["示例学院"], "教师": ["李老师"], "项目": []}
    _e2e = os.path.join(TMP, "e2e")
    _out = os.path.join(_e2e, "out")
    os.makedirs(_e2e, exist_ok=True)
    _wsrc = os.path.join(_e2e, "word_src.docx")
    _d = _Document()
    for _line in ("项目策划书", "第一章 项目背景",
                  "指导教师：李老师  联系电话：13800138000",
                  "团队成员：张三、李四  所属学院：示例学院"):
        _d.add_paragraph(_line)
    _d.save(_wsrc)
    # 弱信号 PDF：正文只有两个申报表常见字段 → 判「申报表·低」，正是漏挡的那类
    _psrc = os.path.join(_e2e, "weak_src.pdf")
    _pdf = _fitz.open()
    _pg = _pdf.new_page()
    for _pos, _txt, _font in (((60, 80), "Project Plan / Page 1", None),
                              ((60, 110), "作品名称：智能小车", "china-s"),
                              ((60, 140), "指导教师：李老师", "china-s"),
                              ((60, 170), "Tel 13800138000", None)):
        _pg.insert_text(_pos, _txt, fontsize=11, **({"fontname": _font} if _font else {}))
    _pdf.save(_psrc)
    _pdf.close()

    _cases = [
        ("001_甲项目", "001_甲项目_策划书.docx", "001_乙项目_作品文档.pdf"),
        ("001", "001.docx", "002.pdf"),
        ("材料", "附件A.docx", "附件B.pdf"),
        ("tmp", "x7f3a9.docx", "q2w8e1.pdf"),
        ("新建文件夹 (2)", "扫描件_01.docx", "扫描件_02.pdf"),
        ("2026 挑战杯材料汇总", "附件一.docx", "附件二.pdf"),
        ("001_申报表", "申报表.docx", "汇总表.xlsx.pdf"),   # 误导性命名
    ]
    _need = _done = 0
    for _i, (_sub, _wfn, _pfn) in enumerate(_cases):
        _croot = os.path.join(_e2e, "c%02d" % _i)
        _cdir = os.path.join(_croot, _sub)
        os.makedirs(_cdir, exist_ok=True)
        for _fn, _src in ((_wfn, _wsrc), (_pfn, _psrc)):
            shutil.copyfile(_src, os.path.join(_cdir, _fn))
        _reg = registry_mod.build(_croot, _out)
        for _p in _reg.supported:
            _n, _v = _dc.is_anonymizable(_p, _reg.text(_p))
            if not _n:
                continue
            _need += 1
            _dst = os.path.join(_out, "c%02d" % _i, os.path.basename(_p))
            os.makedirs(os.path.dirname(_dst), exist_ok=True)
            _ext = os.path.splitext(_p)[1].lower()
            _stat = _an.anonymize_file(_p, _dst, _cfg, [], graded=(_ext == ".docx"),
                                       authority=_auth)
            if (os.path.isfile(_dst) and os.path.getsize(_dst) > 0
                    and int(_stat.get("hits", 0)) > 0):
                _done += 1
    ck("文件全乱·脱敏端到端 14/14", _need == 14 and _done == 14,
       "纳管 %d/14 实际遮挡 %d/14" % (_need, _done))

    # 安全默认的护栏：强结构真申报表不能被当成"无法确认"误纳入脱敏
    _fsrc = os.path.join(_e2e, "strong_form.pdf")
    _pdf = _fitz.open()
    _pg = _pdf.new_page()
    _pg.insert_text((60, 80), "挑战杯作品申报书", fontsize=13, fontname="china-s")
    _pg.insert_text((60, 110), "姓名 学号 联系电话", fontsize=11, fontname="china-s")
    _pg.insert_text((60, 140), "张三 20220011 13800138000", fontsize=11)
    _pdf.save(_fsrc)
    _pdf.close()
    ck("安全默认不误伤强结构申报表", not _dc.is_anonymizable(_fsrc)[0],
       _dc.analyze(_fsrc)["kind"] + "·" + _dc.analyze(_fsrc)["confidence"])

    # (7) PDF 白框像素验证：get_drawings() 查不到白框是"整页栅格化"的设计现象，
    #     只能渲染原/输出 PDF 比对像素，才证明确实遮住且没把整页涂白。
    def _ink(page, rect):
        _pix = page.get_pixmap(matrix=_fitz.Matrix(2, 2), clip=rect, alpha=False)
        _arr = _np.array(_Image.open(_BytesIO(_pix.tobytes("png"))).convert("RGB"))
        _white = (_arr >= 250).all(axis=2)
        return float(_white.mean()), int((~_white).sum())

    _op = os.path.join(_out, "c00", _cases[0][2])
    if os.path.isfile(_op):
        _a, _b = _fitz.open(_psrc), _fitz.open(_op)
        _pa, _pb = _a[0], _b[0]
        _hit = _pa.search_for("13800138000")
        if _hit:
            _r = _hit[0]
            _inner = _fitz.Rect(_r.x0 + 1, _r.y0 + 1, _r.x1 - 1, _r.y1 - 1)
            _w0, _i0 = _ink(_pa, _inner)
            _w1, _i1 = _ink(_pb, _inner)
            _safe = _fitz.Rect(50, 65, 260, 95)
            _, _s0 = _ink(_pa, _safe)
            _, _s1 = _ink(_pb, _safe)
            _no_text = not _pb.get_text("text").strip()
            ck("PDF 白框像素验证",
               _w1 >= 0.995 and _w1 > _w0 and _i1 <= 2 and _s1 > 0
               and 0.4 <= _s1 / max(_s0, 1) <= 2.5 and _no_text,
               "敏感区白占比 %.2f→%.2f 非白 %d→%d；非隐私区非白 %d→%d；文字层=%s"
               % (_w0, _w1, _i0, _i1, _s0, _s1, "已抹除" if _no_text else "仍在"))
        _a.close()
        _b.close()

    # ---------- 4.11 入口重构回归（第 15/16 节） ----------
    from core import normalizer as _nm, summary_form as _sf, textclean as _tc
    from openpyxl import Workbook as _WB, load_workbook as _LW

    _idx = {"rows": [], "index": [
        (_tc.compare_key("智慧农业物联网方案--精准灌溉终端融合示范项目"),
         [_tc.compare_key("精准灌溉终端融合示范项目")],
         {"project": "智慧农业物联网方案--精准灌溉终端融合示范项目",
          "head": "张三"}),
        (_tc.compare_key("校园低碳出行激励研究-基于问卷的实证分析"),
         [], {"project": "校园低碳出行激励研究", "head": "李四"}),
    ]}
    _h1 = _nm._match_summary(
        "示例学院-智慧农业物联网方案——精准灌溉终端融合示范项目-张三.docx", _idx)
    _h2 = _nm._match_summary("完全不相干的文件名.docx", _idx)
    ck("汇总表索引匹配且不误匹配",
       bool(_h1) and _h1["head"] == "张三" and not _h2,
       "命中=%s 误匹配=%s" % (bool(_h1), bool(_h2)))

    _e = os.path.join(TMP, "entry")
    os.makedirs(_e, exist_ok=True)
    _mk = os.path.join(_e, "汇总表.xlsx")
    _w = _WB()
    _w.active.append(["序号", "作品名称", "负责人", "联系电话", "学院", "指导教师", "队员1"])
    _w.active.append([1, "智能小车路径规划研究", "张三", "13800138000",
                      "示例学院", "李老师", "王五"])
    _w.save(_mk)
    _w.close()
    _plan = os.path.join(_e, "乱七八糟的名字.docx")
    from docx import Document as _Document
    _d = _Document()
    _d.add_paragraph("项目研究报告")
    _d.add_paragraph("本项目围绕智能小车路径规划研究展开，共分三章。")
    _d.save(_plan)
    import zipfile as _zipfile
    with _zipfile.ZipFile(os.path.join(_e, "附件.zip"), "w") as _z:
        _z.write(_plan, "答辩稿/策划书.docx")
    _res = _nm.normalize(_e, os.path.join(TMP, "entry_out"))
    _hi = sum(1 for i in _res["items"] if i["置信度"] == "高")
    ck("归一化接 docclass 且汇总表校准",
       _res["calibrated"] >= 1 and _hi >= 1
       and any("校准" in i["备注"] for i in _res["items"]),
       "校准=%d 高置信=%d" % (_res["calibrated"], _hi))
    ck("归一化入口展开散落 zip",
       _res["pack_report"]["展开文件数"] >= 1 and bool(_res["pack_report"]["已展开"]),
       "展开=%d" % _res["pack_report"]["展开文件数"])
    _wr = _LW(_res["report"])
    ck("对照表含压缩包告警页", "压缩包与告警" in _wr.sheetnames,
       str(_wr.sheetnames))
    _wr.close()
    ck("归一化返回新字段",
       all(k in _res for k in ("pack_warnings", "summary_used", "calibrated")),
       "calibrated=%d" % _res["calibrated"])

    _q = _sf._quality_of(
        {"project": "、参与时间、个人职责、使用工具与可证明成果",
         "head": "", "phone": "", "members": []},
        {"confidence": "低"})
    ck("申报表正文碎片被拦下", not _q["valid"], "；".join(_q["reasons"])[:52])
    try:
        _sf.build_summary([{"project": "、参与时间、个人职责", "head": ""}],
                          os.path.join(TMP, "bad.xlsx"))
        _blocked = False
    except ValueError:
        _blocked = True
    ck("垃圾字段不生成汇总表", _blocked)
    _sv = open(os.path.join(ROOT, "server.py"), encoding="utf-8").read()
    _ht = open(os.path.join(ROOT, "index.html"), encoding="utf-8").read()
    ck("归一化告警回传前端",
       "pack_warnings" in _sv and "pack_warnings" in _ht and "calibrated" in _sv)
    ck("被拦申报表显式回传", "rejected" in _sv and "rejected" in _ht)

except Exception as e:
    import traceback
    ck("容错用例整体执行", False, "异常：" + str(e))
    traceback.print_exc()
finally:
    shutil.rmtree(TMP, ignore_errors=True)

# ---------- 汇总 ----------
print("\n" + "=" * 68)
passed = sum(1 for _, ok in results if ok)
failed = len(results) - passed
print("结果：%d 项通过，%d 项失败；%d 类本机材料回归未配置（相关检查已跳过）"
      % (passed, failed, len(skipped)))
if failed:
    print("有 FAIL 项：先确认是不是改代码导致的；确实是 BUG 再修。")
    print("设计取舍见 docs/DECISIONS.md，架构见 docs/ARCHITECTURE.md。")
else:
    print("全部基线 + 容错回归正常。可以放心继续优化。")
print("=" * 68)
sys.exit(1 if failed else 0)
