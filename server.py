# -*- coding: utf-8 -*-
"""本地网页服务：把 core 模块的功能包装成网页接口，零 GUI 依赖。"""
import datetime
import json
import math
import os
import random
import re
import shutil
import subprocess
import sys
import threading
import time
import webbrowser
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)

from core import runtime, config, dedup, anonymize, sorter, reporter, extractor, names, authority, audit, diffview, summary_form, normalizer, template_maker, docclass, paper_check
from core import registry as registry_mod
from core import pack, pptx_safe

RES_DIR = runtime.RES_DIR          # 只读资源：index.html
APP_DIR = runtime.APP_DIR          # 可写数据：词表、日志、输出
BASE_DIR = APP_DIR                 # 兼容旧代码里的默认输出路径
PORT = 8765
PID_FILE = os.path.join(APP_DIR, "server.pid")
_html_cache = None

# 人工核查累计高亮状态：按汇总表路径隔离，避免 Excel 占用同一文件导致 Permission denied
_locate_state = {}
_locate_lock = threading.Lock()

# 脱敏人机回环状态：必须先打开查看，才能确认/忽略
_review_files = set()
_review_opened = set()
_review_decided = {}
_review_high_risk = set()
_review_diff_files = set()
_review_diff_of = {}
_review_diff_opened = set()
_review_spot = set()
_review_rel = {}
# 每个 out 固化本批次的输出根目录与 rel：决策时不能用当前请求的 output_dir
# 反推（用户中途改输出目录会移错位置、丢子目录层级）
_review_root_of = {}
# 程序核查通过、确认无需脱敏的文件：可一键批量确认（仍需记录操作人）
_review_no_risk = set()
_review_lock = threading.Lock()


def output_root(body):
    """输出根目录：用户可自由指定，默认仍为项目内 输出/。"""
    p = clean_path(body.get("output_dir", "")) if isinstance(body, dict) else ""
    return p or os.path.join(BASE_DIR, "输出")


def risk_for_file(path, ext, auth, suspicious=False):
    """风险分级：精确词表命中=低；OCR/栅格化、正则兜底、自检残留=高。"""
    reasons = []
    if ext == ".pptx":
        reasons.append("PPT 含图片，图片内文字无法自动遮挡，需人工核对")
        return "高", reasons
    if ext != ".docx":
        reasons.append("PDF/图片依赖 OCR 或栅格化，无法逐字核验")
        return "高", reasons
    if suspicious:
        reasons.append("自动自检发现残留敏感词")
        return "高", reasons
    # 排除权威词表里已知的学号和电话：手机号也是 11 位连续数字，
    # 若不排除会被 \d{8,12} 误判为学号兜底，导致正常文件被标高风险
    exact_ids = set(str(x).strip() for k in ("学号", "电话") for x in auth.get(k, []))
    try:
        text = extractor.extract_text(path)
    except Exception:
        text = ""
    fallback = sorted(set(m.group(0) for m in re.finditer(r"\d{8,12}", text)
                          if m.group(0) not in exact_ids))
    if fallback:
        reasons.append("正文存在非权威词表的连续数字，命中学号兜底正则：" + "、".join(fallback[:5]))
        return "高", reasons
    reasons.append("仅命中申报表/汇总表提取的精确词，未触发兜底规则")
    return "低", reasons


def effective_config(folder=None, provided=None):
    """读取本次生效词表。

    优先级：前端编辑区实时内容（provided）> 磁盘已保存配置。
    自动识别的结果不再在此隐式叠加 —— 它只作为建议填进编辑区，用户删改后
    由前端直接把编辑区内容传进来。这样“删掉老师名”就一定真的不挡。
    """
    if provided is not None:
        return config.with_defaults(provided)
    return config.load_config()


def clean_path(p):
    """去掉从资源管理器复制路径时附带的首尾引号（英文/中文）。"""
    if not isinstance(p, str):
        return p
    s = p.strip()
    for _ in range(3):
        before = s
        s = s.strip('"').strip("'").strip("\u201c").strip("\u201d").strip("\u2018").strip("\u2019").strip()
        if s == before:
            break
    return s


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        # 精简日志，避免刷屏
        if "/api/" in self.path:
            pass

    # ---------- 基础响应 ----------
    def _send(self, status, body, ctype="application/json; charset=utf-8"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _json(self, obj, status=200):
        self._send(status, json.dumps(obj, ensure_ascii=False))

    def _body(self):
        length = int(self.headers.get("Content-Length", 0))
        if not length:
            return {}
        try:
            return json.loads(self.rfile.read(length).decode("utf-8"))
        except Exception:
            return {}

    def _operator(self, body):
        """所有业务操作必须带操作人姓名，否则直接拒绝。"""
        op = str(body.get("operator", "")).strip() if isinstance(body, dict) else ""
        if not op:
            self._json({"error": "请先填写操作人姓名"}, 400)
            return None
        return op

    def _audit(self, action, operator, detail=None, file="", file_sha256=None, output_dir=""):
        return audit.append(action, operator, detail=detail, file=file,
                            file_sha256=file_sha256, output_dir=output_dir)

    # ---------- 路由 ----------
    def do_GET(self):
        global _html_cache
        path = self.path.split("?")[0]
        if path in ("/", "/index.html"):
            if _html_cache is None:
                with open(os.path.join(RES_DIR, "index.html"), "r", encoding="utf-8") as f:
                    _html_cache = f.read()
            self._send(200, _html_cache, "text/html; charset=utf-8")
        elif path == "/api/config":
            self._json(config.load_config())
        elif path == "/api/list":
            # parse_qs 已完成 URL 解码，不要再 unquote（会把路径里的字面 %20 二次解码）
            from urllib.parse import urlparse, parse_qs
            qs = parse_qs(urlparse(self.path).query)
            folder = clean_path(qs.get("folder", [""])[0])
            # 不传 output_dir 时用默认输出根，与 POST /api/list 行为一致
            out_dir = clean_path(qs.get("output_dir", [""])[0]) or os.path.join(BASE_DIR, "输出")
            files = extractor.scan_files(folder, out_dir) if folder and os.path.isdir(folder) else []
            self._json({"files": [os.path.basename(f) for f in files], "count": len(files)})
        else:
            self._json({"error": "not found"}, 404)

    def do_POST(self):
        path = self.path.split("?")[0]
        body = self._body()
        try:
            if path == "/api/config":
                op = self._operator(body)
                if not op:
                    return
                cfg = body.get("config", {})
                config.save_config(cfg)
                global _html_cache
                self._audit("保存词表", op, detail={"词表分类": list(cfg.keys())})
                self._json({"ok": True})
            elif path == "/api/list":
                self._api_list(body)
            elif path == "/api/normalize":
                self._api_normalize(body)
            elif path == "/api/make_template":
                self._api_make_template(body)
            elif path == "/api/dedup":
                self._api_dedup(body)
            elif path == "/api/fill_summary":
                self._api_fill_summary(body)
            elif path == "/api/paper_checklist":
                self._api_paper_checklist(body)
            elif path == "/api/number_compare":
                self._api_number_compare(body)
            elif path == "/api/anonymize":
                self._api_anonymize(body)
            elif path == "/api/anonymize_decision":
                self._api_anonymize_decision(body)
            elif path == "/api/anonymize_batch_confirm":
                self._api_batch_confirm_no_risk(body)
            elif path == "/api/random_audit":
                self._api_random_audit(body)
            elif path == "/api/sort":
                self._api_sort(body)
            elif path == "/api/open":
                self._api_open(body)
            elif path == "/api/locate":
                self._api_locate(body)
            elif path == "/api/locate_reset":
                self._api_locate(body, reset=True)
            elif path == "/api/autofill_terms":
                self._api_autofill_terms(body)
            elif path == "/api/log_action":
                self._api_log_action(body)
            elif path == "/api/audit_verify":
                self._api_audit_verify(body)
            else:
                self._json({"error": "not found"}, 404)
        except Exception as e:
            import traceback
            # 堆栈只写服务端日志，不回传前端（避免把本机路径/内部结构暴露出去）
            traceback.print_exc()
            self._json({"error": str(e)}, 500)

    # ---------- 功能接口 ----------
    def _api_make_template(self, body):
        """标准材料包：填基本信息 → 生成标准命名的申报表+策划书+说明+zip。"""
        op = self._operator(body)
        if not op:
            return
        project = str(body.get("project", "")).strip()
        if not project:
            return self._json({"error": "请先填写作品名称"}, 400)
        members_raw = str(body.get("members", "")).strip()
        members = [m.strip() for m in re.split(r"[、,，;；/\s]+", members_raw) if m.strip()]
        # 汇总表标准列最多到队员10；超出的人不静默丢弃，明确回传让用户补
        member_overflow = members[10:]
        members = members[:10]
        info = {
            "project": project,
            "head": str(body.get("head", "")).strip(),
            "phone": str(body.get("phone", "")).strip(),
            "college": str(body.get("college", "")).strip(),
            "teacher": str(body.get("teacher", "")).strip(),
            "members": members[:10],
        }
        out_root = output_root(body)
        os.makedirs(out_root, exist_ok=True)
        try:
            result = template_maker.make_package(info, out_root,
                                                 number=str(body.get("number", "")).strip())
        except Exception as e:
            return self._json({"error": str(e)}, 500)
        self._audit("生成标准材料包", op, detail={
            "作品名称": project, "负责人": info["head"],
            "成员数": len(members), "材料包": result["dir"],
        }, file=result["zip"], file_sha256=audit.sha256_file(result["zip"]),
            output_dir=out_root)
        self._json({
            "ok": True, "operator": op, "dir": result["dir"], "zip": result["zip"],
            "files": result["files"], "names": result["names"],
            "info": info, "member_overflow": member_overflow,
        })

    def _api_normalize(self, body):
        """整理归一化：乱文件夹/zip → 统一编号分文件夹，复制不覆盖原件。"""
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not (os.path.isdir(folder) or
                              (os.path.isfile(folder) and folder.lower().endswith(".zip"))):
            return self._json({"error": "文件夹路径无效（也支持直接填 zip 文件）"}, 400)
        out_root = output_root(body)
        os.makedirs(out_root, exist_ok=True)
        by_college = bool(body.get("by_college", False))
        try:
            result = normalizer.normalize(folder, out_root, by_college=by_college)
        except Exception as e:
            return self._json({"error": str(e)}, 500)
        self._audit("整理归一化", op, detail={
            "来源": folder, "整理目录": result["dir"], "项目数": result["projects"],
            "低置信度": result["unclear"], "按学院分组": by_college,
            "汇总表校准份数": result.get("calibrated", 0),
            "主汇总表": result.get("summary_used", ""),
            "无法解析压缩包": result.get("pack_warnings", []),
        }, file=result["report"], file_sha256=audit.sha256_file(result["report"]),
            output_dir=out_root)
        self._json({
            "ok": True, "dir": result["dir"], "report": result["report"],
            "projects": result["projects"], "unclear": result["unclear"],
            "extracted": result["extracted"], "operator": op,
            "pack_warnings": result.get("pack_warnings", []),
            "calibrated": result.get("calibrated", 0),
            "summary_used": result.get("summary_used", ""),
            "expanded": result.get("pack_report", {}).get("展开文件数", 0),
            "items": [{
                "类型": i["类型"], "置信度": i["置信度"], "项目": i["项目"],
                "负责人": i["负责人"], "成员": i["成员"], "学院": i["学院"],
                "电话": i["电话"], "原文件名": i["原文件名"],
                "新路径": i["新路径"], "备注": i["备注"],
            } for i in result["items"]],
        })

    def _api_list(self, body):
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        files = extractor.scan_files(folder, output_root(body)) if folder and os.path.isdir(folder) else []
        self._audit("检查文件", op, detail={"文件夹": folder, "文件数": len(files)})
        self._json({"files": [os.path.basename(f) for f in files], "count": len(files)})

    def _api_dedup(self, body):
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        reg = registry_mod.build(folder, output_root(body))
        records, duplicated, meta = dedup.check_ex(
            folder, output_root=output_root(body), reg=reg)
        out_root = output_root(body)
        os.makedirs(out_root, exist_ok=True)
        summary_used = summary_form.find_summary(folder, out_root)
        out = os.path.join(out_root, "多报通知名单.xlsx")
        # 文件被 Excel 打开时无法覆盖，自动换个文件名，避免整个查重失败
        try:
            reporter.export_dedup(duplicated, out)
        except PermissionError:
            stamp = datetime.datetime.now().strftime("%H%M%S_%f")
            out = os.path.join(out_root, f"多报通知名单_{stamp}.xlsx")
            reporter.export_dedup(duplicated, out)
        self._audit("多报查重", op, detail={"项目数": len(records), "多报人数": len(duplicated)},
                    file=out, output_dir=out_root)
        details = []
        for name, info in duplicated.items():
            details.append({
                "name": info["姓名"], "phone": info["电话"],
                "count": info["项目数"], "files": info["涉及文件"],
            })
        # 人机回环：退化原因 / 结构识别告警 / 疑似同项目 / 低置信度 /
        # 未支持格式，全部显式回传，绝不静默给出「0 项目 0 多报」。
        warnings = list(meta.get("warnings", []))
        if meta.get("degraded") and meta.get("degrade_reason"):
            warnings.insert(0, meta["degrade_reason"])
        for group in meta.get("suspect_same_project", []):
            warnings.append("疑似同一项目被拆成多条（仅提示，未自动合并）：" + " / ".join(group[:4]))
        for item in meta.get("low_confidence", [])[:6]:
            warnings.append("低置信度：%s 判为 %s（%s）" % (
                item["文件"], item["判定"], item["置信度"]))
        unsupported = meta.get("coverage", {}).get("未纳入处理", {})
        if unsupported.get("总数"):
            warnings.append("有 %d 个文件未纳入处理（%s），如含需审核材料请人工处理" % (
                unsupported["总数"], "、".join(sorted(unsupported.get("按格式", {})))))
        warnings = list(dict.fromkeys(w for w in warnings if w))
        self._json({
            "ok": True, "total": len(records), "dups": len(duplicated),
            "details": details, "report": out, "summary": summary_used,
            "warning": "；".join(warnings[:4]),
            "warnings": warnings,
            "degraded": meta.get("degraded", False),
            "coverage": meta.get("coverage", {}),
            "low_confidence": meta.get("low_confidence", []),
            "suspect_same_project": meta.get("suspect_same_project", []),
        })

    def _api_paper_checklist(self, body):
        """生成纸质盖章/签字人工核查清单：只预填客观信息，结论列一律留空。"""
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        out_root = output_root(body)
        os.makedirs(out_root, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(out_root, "纸质核查清单_%s.xlsx" % stamp)
        try:
            reg = registry_mod.build(folder, out_root)
            result = paper_check.build_checklist(
                folder, output_root=out_root, out_path=path, reg=reg)
        except Exception as e:
            return self._json({"error": str(e)}, 500)
        self._audit("生成纸质核查清单", op, detail={
            "行数": result["rows"], "项目数": result["projects"],
            "缺编号": result["missing_number"],
        }, file=path, output_dir=out_root)
        result["ok"] = True
        self._json(result)

    def _api_number_compare(self, body):
        """纸质编号清单 vs 电子材料：只报差异，不自动改名、不删文件。"""
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        out_root = output_root(body)
        os.makedirs(out_root, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(out_root, "编号对照表_%s.xlsx" % stamp)
        paper_file = clean_path(body.get("paper_file", "") or "")
        if paper_file and not os.path.isfile(paper_file):
            return self._json({"error": "纸质编号表 Excel 路径不存在：" + paper_file}, 400)
        try:
            reg = registry_mod.build(folder, out_root)
            result = paper_check.compare_numbers(
                folder, output_root=out_root,
                paper_numbers=body.get("numbers", ""),
                paper_file=paper_file, out_path=path, reg=reg)
        except ValueError as e:
            return self._json({"error": str(e)}, 400)
        except Exception as e:
            return self._json({"error": str(e)}, 500)
        self._audit("纸质电子编号对照", op, detail={
            "纸质编号数": result["纸质编号数"],
            "电子编号数": result["电子编号数"],
            "缺失": len(result["缺失电子材料"]),
            "多余": len(result["多余电子材料"]),
            "重号": len(result["重号"]),
        }, file=path, output_dir=out_root)
        result["ok"] = True
        self._json(result)

    def _api_fill_summary(self, body):
        """申报表 → 汇总表：已有汇总表就核对，没有就生成并写回材料文件夹。"""
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        out_root = output_root(body)
        os.makedirs(out_root, exist_ok=True)

        try:
            rejected = []
            forms = summary_form.collect_forms(folder, output_root=out_root,
                                               rejected=rejected)
            if not forms:
                msg = ("没有找到结构完整的申报表（低置信或字段疑似正文碎片已拦下），"
                       "不会生成不可信的汇总表；请先执行「整理归一化」或人工确认材料")
                if rejected:
                    msg += "。被拦下：" + "；".join(
                        x["文件"] + "（" + x["原因"] + "）" for x in rejected[:5])
                return self._json({"error": msg, "rejected": rejected}, 404)
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
            brief = [{"项目": f["project"], "负责人": f["head"], "电话": f.get("phone", ""),
                      "来源": f["来源文件"], "error": f.get("error", ""),
                      "members": f.get("members", [])} for f in forms]

            existing = summary_form.find_summary(folder, out_root)
            if existing:
                # 已有汇总表：只核对、只出报告，绝不覆盖原件
                report = os.path.join(out_root, f"汇总表核对报告_{stamp}.xlsx")
                result = summary_form.check_summary(forms, existing, out_report=report)
                self._audit("核对汇总表", op, detail={
                    "申报表数": len(forms), "汇总表": os.path.basename(existing),
                    "问题数": result["issue_count"],
                }, file=report,
                    file_sha256=audit.sha256_file(report) if os.path.isfile(report) else "",
                    output_dir=out_root)
                return self._json({
                    "ok": True, "mode": "check", "count": len(forms),
                    "summary": existing, "issue_count": result["issue_count"],
                    "result": result, "forms": brief, "operator": op,
                    "rejected": rejected,
                })

            # 没有汇总表：写回材料根目录，紧接着查重就能直接读到电话
            overflow = []
            target = os.path.join(folder, "汇总表.xlsx")
            fallback = ""
            if os.path.exists(target):
                target = os.path.join(folder, f"汇总表_自动填写_{stamp}.xlsx")
            try:
                summary_form.build_summary(forms, target, template=None, overflow=overflow)
            except Exception as e:
                # 材料目录只读 / 文件被占用：退回输出目录，但必须明确提示
                fallback = "写回材料文件夹失败：" + str(e)
                target = os.path.join(out_root, f"汇总表_自动填写_{stamp}.xlsx")
                overflow = []
                summary_form.build_summary(forms, target, template=None, overflow=overflow)
            self._audit("填写汇总表", op, detail={
                "申报表数": len(forms), "写回材料文件夹": not bool(fallback),
                "降级说明": fallback,
            }, file=target, file_sha256=audit.sha256_file(target), output_dir=out_root)
            return self._json({
                "ok": True, "mode": "fill", "count": len(forms), "out": target,
                "overflow": overflow, "fallback": fallback, "forms": brief,
                "operator": op, "rejected": rejected,
            })
        except Exception as e:
            return self._json({"error": str(e)}, 500)

    def _api_anonymize(self, body):
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        # 请求一开始就清空上一批状态：即便后续 os.makedirs / 写快照中途抛异常，
        # 后端也不会拿旧批次状态去校验确认/抽查（前端此时已清空 _reviewRows）
        global _review_files, _review_opened, _review_decided, _review_high_risk
        global _review_diff_files, _review_diff_of, _review_diff_opened, _review_spot, _review_rel
        global _review_no_risk, _review_root_of
        with _review_lock:
            _review_files = set()
            _review_opened = set()
            _review_decided = {}
            _review_high_risk = set()
            _review_diff_files = set()
            _review_diff_of = {}
            _review_diff_opened = set()
            _review_spot = set()
            _review_rel = {}
            _review_no_risk = set()
            _review_root_of = {}
        raw_extra = body.get("extra", "")
        if not isinstance(raw_extra, str):
            raw_extra = ""
        extra = [w.strip() for w in raw_extra.split(",") if w.strip()]
        # 本次生效词表 = 前端编辑区实时内容（所见即所得），不再叠加自动识别缓存
        cfg = effective_config(folder, body.get("config"))
        out_root = os.path.join(output_root(body), "已脱敏")
        os.makedirs(out_root, exist_ok=True)
        batch_root = output_root(body)
        # 压缩包只读展开：主路径已由 ⓪「整理归一化」在入口展开并复制进整理目录；
        # 这里保留给「跳过归一化、直接填原始包脱敏」的用户兜底，避免该路径漏审。
        # 展开到输出目录下的独立子树，绝不写回材料目录。
        expand_root, pack_report = pack.expand_archives(folder, batch_root)

        def _rel_of(p):
            """材料目录内的用原相对路径；压缩包展开出来的单独归到 _压缩包展开/。"""
            try:
                r = os.path.relpath(p, folder)
            except ValueError:
                r = ""
            if r.startswith("..") or os.path.isabs(r):
                return os.path.join(pack.EXPAND_DIR,
                                    os.path.basename(os.path.dirname(p)),
                                    os.path.basename(p))
            return r

        # 一次扫描，权威词表 / 类型判定 / 覆盖率报告共用，不再各自遍历重读
        reg = registry_mod.build(folder, batch_root,
                                 extra_roots=[expand_root] if expand_root else None)

        # 权威词表：从申报表/汇总表的表格里精确提取姓名/学号/电话/专业等。
        # 姓名/学号/电话/专业 是客观的，继续自动提取防漏挡；
        # 教师/学院属于用户能在词表里手动增删的类别 —— 以用户词表为准，
        # 用户在编辑区删掉的名字，绝不能再从申报表/封面表格偷偷加回来。
        auth = authority.collect_authority(folder, output_root=batch_root, reg=reg)
        # 覆盖前留一份自动提取的教师词：用户词表默认是空的，若直接用它覆盖，
        # 「封面只挡指导教师」会退化成「封面一个字都没挡」（12-03 真实样本实测）。
        auto_teacher_words = list(auth.get("教师", []))
        auth["教师"] = list(cfg.get("指导老师姓名", []))
        auth["学院"] = list(cfg.get("学院名称", []))
        # 封面词表 = 自动提取 ∪ 用户手填 ∪ 本次额外词；正文仍以用户词表为准，
        # 保留「用户在编辑区删掉的名字不偷偷加回来」的原有设计。
        auto_teachers = list(dict.fromkeys(
            auto_teacher_words + list(cfg.get("指导老师姓名", [])) + extra))

        # 判定"无风险"必须有实际核对依据：词表全空时不能盲目宣称没问题
        personal_keys = ("姓名", "学号", "电话", "专业班级", "学院", "教师")
        check_basis = (any(auth.get(k) for k in personal_keys)
                       or any(cfg.get(k) for k in ("固定敏感词", "指导老师姓名",
                                                   "学院名称", "其他需脱敏词")))

        # 规则快照：保存本次实际使用的全部词表/正则/权威词，出问题可还原
        snap_dir = os.path.join(output_root(body), "规则快照")
        os.makedirs(snap_dir, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        snapshot = {
            "时间": stamp, "操作人": op, "材料文件夹": folder,
            "配置词表": cfg, "本次额外词": extra,
            "自动教师词": auto_teachers,
            "压缩包展开": pack_report,
            "权威词表": {k: list(v) for k, v in auth.items()},
            "脱敏范围规则": {
                "封面": "用户 2026-12-03 确认：只遮挡指导教师；团队负责人、团队成员、学院、作品名称保留",
                "正文": "遮挡姓名、学号、电话、专业、学院、指导教师；从本文档封面表格补充姓名；作品名称不遮挡",
                "项目名": "不属于隐私，不脱敏",
                "PPT": "用户 2026-12-03 确认纳入范围；文字层用 XXX 替换、清理文档属性作者/最后修改者；"
                       "图片内文字无法自动遮挡，一律标「需人工核对」，不判无风险",
                "压缩包": ".zip 只读展开到输出目录后一并审核；.rar 本机无法解析，显式告警交人工",
                "无风险判定": "仅 Word 策划书：有核对词表依据、未命中任何需脱敏词、正向自检与反向自检均通过；PDF/PPT/图片不判无风险",
            },
        }
        snap_path = os.path.join(snap_dir, f"脱敏规则_{stamp}_{datetime.datetime.now().microsecond:06d}.json")
        with open(snap_path, "w", encoding="utf-8") as f:
            json.dump(snapshot, f, ensure_ascii=False, indent=2)
        snap_hash = audit.sha256_file(snap_path)

        files = reg.supported
        results, done, failed, skipped, verified, suspicious = [], 0, 0, 0, 0, []
        over_all = []       # 反向自检：疑似过度脱敏
        low_conf = []       # 低/中置信度判定，交人确认
        need_convert = []   # 旧版 .doc，需另存为 .docx 才能用 XXX 替换
        for path in files:
            fn = os.path.basename(path)
            ext = os.path.splitext(path)[1].lower()
            # 只处理策划书/报告书：按正文判定，文件名不再有决定权。
            # 过去只认文件名里「策划书/计划书/方案书」三个词，原始材料中
            # 25% 的需脱敏材料（如 +PPT.pdf、论文.docx）被静默跳过，前端还写
            # 「跳过·非策划书」—— 既漏挡隐私又给了错误的安全暗示。
            need, verdict = docclass.is_anonymizable(path, reg.text(path))
            if not need:
                skipped += 1
                continue
            if verdict["confidence"] in ("低", "中"):
                low_conf.append({"file": fn, "判定": verdict["kind"],
                                 "置信度": verdict["confidence"],
                                 "依据": verdict["reasons"]})
            if ext == ".doc":
                need_convert.append(fn)
                results.append({"file": fn, "status": "跳过（.doc 需另存为 .docx 才能替换）",
                                "out": "", "rel": _rel_of(path)})
                skipped += 1
                continue
            rel = _rel_of(path)
            dst = os.path.join(out_root, rel)
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            graded = ext == ".docx"
            try:
                anon_stat = anonymize.anonymize_file(path, dst, cfg, extra,
                                                     cover_words=auto_teachers, graded=graded,
                                                     authority=auth)
                hits = int(anon_stat.get("hits", 0)) if isinstance(anon_stat, dict) else 0
                scanned_pages = int(anon_stat.get("scanned_pages", 0)) if isinstance(anon_stat, dict) else 0
                # 自检：Word 逐字核验；PPT 只核验文字层与文档属性，
                # 图片内文字读不到，绝不报「已核验」；PDF/图片同样只报需人工核对。
                if graded:
                    ok, residuals = anonymize.verify_docx(dst, auth, graded=True,
                                                         extra=extra, cover_words=auto_teachers)
                elif ext == ".pptx":
                    ok, residuals = pptx_safe.verify_pptx(dst, cfg, auth, extra=extra)
                else:
                    ok, residuals = True, []
                if ext == ".pptx":
                    try:
                        pst = pptx_safe.pptx_stats(dst)
                    except Exception:
                        pst = {"slides": 0, "images": 0}
                    status = ("已脱敏·需人工核对（PPT %d 页 / %d 张图片，"
                              "图片内文字无法自动遮挡）" % (pst["slides"], pst["images"]))
                    if not ok:
                        status += "·文字层有残留"
                        suspicious.append({"file": fn, "residuals": residuals})
                elif not graded:
                    # PDF/图片：白框/OCR 遮挡后只能靠人工核对，不虚报"已核验"
                    status = "已脱敏·需人工核对" + ("（扫描版已OCR）" if scanned_pages else "")
                elif ok:
                    status = "已脱敏·已核验"
                    verified += 1
                else:
                    status = "已脱敏·有残留"
                    suspicious.append({"file": fn, "residuals": residuals})
                risk, risk_reasons = risk_for_file(path, ext, auth, suspicious=not ok)
                # 反向自检：检测项目名/标题等非隐私内容被误挡
                over_ok, over_items = (anonymize.verify_no_overredaction(path, dst, auth, graded=True)
                                       if graded else (True, []))
                if not over_ok:
                    over_all.append({"file": fn, "items": over_items})
                    risk = "高"
                    risk_reasons = list(risk_reasons) + ["疑似过度脱敏（反向自检）"]
                    status += "·有过度脱敏"
                # 无风险：Word 策划书 + 有核对依据 + 一个敏感词都没命中 + 正反自检全过。
                # PDF/图片天然无法逐字核验，即使没命中也不判无风险。
                no_risk = bool(graded and check_basis and hits == 0 and ok and over_ok
                               and risk != "高")
                if no_risk:
                    risk = "无风险"
                    risk_reasons = ["未命中任何需脱敏词，正向自检与反向自检均通过"]
                    status = "已核验·无风险（无需脱敏）"
                diff_rel = os.path.splitext(rel)[0] + "_差异对照.html"
                diff_path = os.path.join(output_root(body), "差异对照", diff_rel)
                os.makedirs(os.path.dirname(diff_path), exist_ok=True)
                try:
                    diffview.build_diff_html(path, dst, rel, risk, risk_reasons, diff_path,
                                             over_redactions=over_items)
                except Exception as de:
                    # 高风险文件靠"看过对照"解锁确认，绝不能让对照变成空路径
                    try:
                        diffview.build_fallback_diff_html(path, dst, rel, risk, risk_reasons,
                                                          diff_path, str(de))
                    except Exception:
                        diff_path = ""
                results.append({
                    "file": fn, "status": status, "out": dst, "rel": rel,
                    "graded": graded, "verified": ok,
                    "over_ok": over_ok, "over_items": over_items,
                    "no_risk": no_risk, "hits": hits,
                    "risk": risk, "risk_reasons": risk_reasons,
                    "diff": diff_path, "diff_hash": audit.sha256_file(diff_path),
                    "src_sha256": audit.sha256_file(path),
                    "out_sha256": audit.sha256_file(dst),
                })
                done += 1
            except Exception as e:
                results.append({"file": fn, "status": f"失败：{e}", "out": "", "rel": rel})
                failed += 1
        with _review_lock:
            _review_files = {r["out"] for r in results if r.get("out")}
            _review_opened = set()
            _review_decided = {}
            _review_high_risk = {r["out"] for r in results if r.get("risk") == "高" and r.get("out")}
            _review_no_risk = {r["out"] for r in results if r.get("no_risk") and r.get("out")}
            _review_diff_files = {r["diff"] for r in results if r.get("diff")}
            _review_diff_of = {r["out"]: r["diff"] for r in results if r.get("out") and r.get("diff")}
            _review_diff_opened = set()
            _review_spot = set()
            _review_rel = {r["out"]: r["rel"] for r in results if r.get("out")}
            # 固化"输出根目录"（不是 out_root=输出/已脱敏），忽略时才能生成 输出/已忽略
            _batch_root = output_root(body)
            _review_root_of = {r["out"]: _batch_root for r in results if r.get("out")}

        coverage = reg.coverage_report()
        unsupported = coverage["未纳入处理"]
        warn_parts = []
        if not files:
            warn_parts.append("没有扫描到任何受支持的电子材料（Word/PDF/PPT/图片），"
                              "请检查材料文件夹与输出目录设置")
        if pack_report.get("展开文件数"):
            warn_parts.append("已从 %d 个压缩包展开 %d 份材料并纳入本次审核" % (
                len(pack_report["已展开"]), pack_report["展开文件数"]))
        for ar in pack_report.get("无法解析", []):
            warn_parts.append("⚠️ %s 无法解压（%s）" % (ar["文件"], ar["原因"]))
        if pack_report.get("跳过条目"):
            warn_parts.append("有 %d 个压缩包条目因体积/路径安全规则被跳过，请人工查看" % (
                len(pack_report["跳过条目"])))
        if not auto_teachers:
            warn_parts.append("⚠️ 本批次未识别到任何指导教师姓名，封面不会做任何遮挡，"
                              "请在词表里补「指导老师姓名」或人工确认封面")
        if need_convert:
            warn_parts.append("有 %d 份 .doc 需另存为 .docx 后才能用 XXX 替换：%s" % (
                len(need_convert), "、".join(need_convert[:5])))
        if low_conf:
            warn_parts.append("有 %d 份材料类型判定置信度偏低，请人工确认是否漏脱敏" % len(low_conf))
        if unsupported["总数"]:
            warn_parts.append("有 %d 个未支持格式文件未纳入处理（%s）" % (
                unsupported["总数"], "、".join(sorted(unsupported["按格式"]))))

        self._audit("脱敏处理", op, detail={
            "成功": done, "失败": failed, "跳过": skipped,
            "核验通过": verified, "残留可疑": len(suspicious),
            "疑似过度脱敏": len(over_all),
            "高风险": len(_review_high_risk),
            "无风险": len(_review_no_risk),
            "姓名词": len(auth.get("姓名", [])), "教师词": len(auth.get("教师", [])),
            "学院词": len(auth.get("学院", [])),
            "规则快照": snap_path, "规则快照哈希": snap_hash,
        }, file=snap_path, file_sha256=snap_hash, output_dir=out_root)
        self._json({
            "ok": True, "done": done, "failed": failed, "skipped": skipped,
            "verified": verified, "suspicious": suspicious,
            "over_all": over_all,
            "results": results, "out": out_root, "operator": op,
            "no_risk_count": len(_review_no_risk),
            "snapshot": snap_path, "snapshot_hash": snap_hash,
            "auth_counts": {k: len(v) for k, v in auth.items()},
            "used_words": {
                "指导老师姓名": list(cfg.get("指导老师姓名", [])),
                "学院名称": list(cfg.get("学院名称", [])),
            },
            "auto_teachers": len(auto_teachers),
            "archive_report": pack_report,
            "coverage": coverage,
            "low_confidence": low_conf,
            "need_convert": need_convert,
            "warning": "；".join(warn_parts),
        })

    def _api_anonymize_decision(self, body):
        """人工确认/忽略脱敏结果；必须先打开查看，忽略时把副本移到 已忽略/。"""
        op = self._operator(body)
        if not op:
            return
        action = str(body.get("action", "")).strip()
        out = clean_path(body.get("out", ""))
        if action not in ("确认", "忽略"):
            return self._json({"error": "动作只能是确认或忽略"}, 400)
        if not out or not os.path.isfile(out):
            return self._json({"error": "脱敏文件不存在"}, 404)

        global _review_opened, _review_decided, _review_diff_opened, _review_spot
        global _review_root_of, _review_rel
        file_hash = ""
        moved_to = out
        is_spot = False
        root = ""
        rel = os.path.basename(out)
        # 校验、移动文件、写状态必须在同一把锁内完成，否则并发两次"忽略"
        # 会在第二次移动已不存在的文件时报错并留下重复审计
        with _review_lock:
            if out not in _review_files:
                return self._json({"error": "该文件不属于本次脱敏结果"}, 400)
            if out in _review_decided and out not in _review_spot:
                return self._json({"error": "该文件已确认或忽略，不能重复操作"}, 400)
            if out not in _review_opened:
                return self._json({"error": "请先打开查看后再确认或忽略"}, 400)
            # 差异对照总有降级页，高风险文件必须看过才能确认
            diff_ref = _review_diff_of.get(out)
            if out in _review_high_risk and diff_ref and diff_ref not in _review_diff_opened:
                return self._json({"error": "高风险文件必须先查看差异对照后才能确认"}, 400)

            # 用本批次固化的根目录与 rel，不依赖当前请求的 output_dir
            root = _review_root_of.get(out, output_root(body))
            rel = _review_rel.get(out, os.path.basename(out))
            file_hash = audit.sha256_file(out)
            if action == "忽略":
                ignored_root = os.path.join(root, "已忽略")
                target = os.path.join(ignored_root, rel)
                os.makedirs(os.path.dirname(target), exist_ok=True)
                if os.path.exists(target):
                    # 毫秒 + 递增序号，避免同秒同名覆盖（BUG-9）
                    stem, ext = os.path.splitext(target)
                    k = 1
                    while True:
                        candidate = f"{stem}_{datetime.datetime.now().strftime('%H%M%S_%f')}_{k}{ext}"
                        if not os.path.exists(candidate):
                            target = candidate
                            break
                        k += 1
                shutil.move(out, target)
                moved_to = target

            is_spot = out in _review_spot
            _review_decided[out] = action
            _review_spot.discard(out)

        audit_action = ("抽查复核确认" if is_spot else "人工" + action)
        self._audit(audit_action, op, detail={"相对路径": rel, "决策": action,
                                          "抽查复核": bool(is_spot)},
                    file=moved_to, file_sha256=file_hash, output_dir=root)
        self._json({
            "ok": True, "action": action, "out": out,
            "moved_to": moved_to, "operator": op,
            "spot": bool(is_spot),
        })

    def _api_batch_confirm_no_risk(self, body):
        """一键确认全部"无风险"策划书：逐份记操作人 + 哈希，不可篡改。"""
        op = self._operator(body)
        if not op:
            return
        global _review_decided, _review_opened, _review_spot, _review_no_risk, _review_root_of
        raw_out = body.get("out", "")
        only = clean_path(raw_out) if isinstance(raw_out, str) else ""
        with _review_lock:
            candidates = [only] if only else list(_review_no_risk)
            targets = [p for p in candidates
                       if p in _review_no_risk and p in _review_files
                       and p not in _review_decided and p not in _review_spot]
            for p in targets:
                _review_decided[p] = "确认"
                _review_opened.add(p)
            confirmed = [{"out": p, "rel": _review_rel.get(p, os.path.basename(p))}
                         for p in targets]
        root = output_root(body)
        for item in confirmed:
            p = item["out"]
            # 用本批次固化的根目录，中途改输出目录也不写错审计位置
            audit_root = _review_root_of.get(p, root)
            self._audit("一键确认无风险", op,
                        detail={"相对路径": item["rel"],
                                "依据": "未命中敏感词，正向自检与反向自检均通过"},
                        file=p,
                        file_sha256=audit.sha256_file(p) if os.path.isfile(p) else "",
                        output_dir=audit_root)
        self._json({"ok": True, "count": len(confirmed),
                    "confirmed": confirmed, "operator": op})

    def _api_random_audit(self, body):
        """全部确认后随机抽 10% 重新打开复核。"""
        op = self._operator(body)
        if not op:
            return
        global _review_spot, _review_decided, _review_opened, _review_diff_opened
        with _review_lock:
            pending = [p for p in _review_files
                       if p not in _review_decided and p not in _review_spot]
            if pending:
                return self._json({"error": "还有文件未确认，不能随机抽查"}, 400)
            confirmed = [p for p, a in _review_decided.items()
                         if a == "确认" and p in _review_files and p not in _review_spot]
            if not confirmed:
                return self._json({"error": "没有已确认的文件可抽查"}, 400)
            n = max(1, math.ceil(len(confirmed) * 0.1))
            selected = random.sample(confirmed, n)
            for p in selected:
                _review_spot.add(p)
                _review_decided.pop(p, None)
                _review_opened.discard(p)
                _review_diff_opened.discard(p)
            picked = [{"out": p, "rel": _review_rel.get(p, os.path.basename(p))} for p in selected]

        self._audit("随机抽查", op, detail={
            "已确认总数": len(confirmed), "抽查数": n,
            "抽查文件": [x["rel"] for x in picked],
        })
        self._json({"ok": True, "picked": picked, "rate": 0.1, "operator": op})

    def _api_open(self, body):
        """打开文件 or 文件夹：文件用默认程序打开，文件夹用资源管理器打开。"""
        op = self._operator(body)
        if not op:
            return
        target = clean_path(body.get("path", ""))
        if not target or not os.path.exists(target):
            return self._json({"error": "路径不存在：" + target}, 400)
        # 审核工具只用来看材料，不替用户启动可执行文件
        if os.path.isfile(target) and os.path.splitext(target)[1].lower() in (
                ".exe", ".bat", ".cmd", ".ps1", ".scr", ".js", ".vbs", ".com", ".msi"):
            return self._json({"error": "为安全起见，不通过本工具打开可执行文件"}, 400)
        global _review_opened, _review_diff_opened
        purpose = str(body.get("purpose", "")).strip()
        with _review_lock:
            is_diff = purpose == "diff" and target in _review_diff_files
            is_review = target in _review_files and target not in _review_decided
        try:
            os.startfile(target)
        except Exception as e:
            # 打开失败不能标记"已查看"，否则后端可直接确认、前端却永远锁死
            self._json({"error": str(e)}, 500)
            return
        with _review_lock:
            if is_diff:
                _review_diff_opened.add(target)
            if is_review and target not in _review_decided:
                _review_opened.add(target)
            else:
                is_review = False
        self._audit("打开查看", op, detail={"路径": target, "人工核查": bool(is_review),
                                        "差异对照": bool(is_diff)},
                    file=target if os.path.isfile(target) else "")
        self._json({"ok": True, "reviewed": bool(is_review), "diff_reviewed": bool(is_diff)})

    def _api_locate(self, body, reset=False):
        """累计高亮：历史姓名黄色，当前姓名红色；每次保存新副本，避免 Excel 占用报错。"""
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        name = str(body.get("name", "")).strip()
        reset = reset or bool(body.get("reset"))
        if not name and not reset:
            return self._json({"error": "姓名为空"}, 400)

        # 按内容找汇总表：学院可能叫「报名统计.xlsx」，只看文件名会失效
        summary = summary_form.find_summary(folder, output_root(body))
        if not summary:
            return self._json({"error": "未找到汇总表"}, 404)

        global _locate_state
        with _locate_lock:
            st = _locate_state.get(summary)
            if reset or st is None:
                st = {"summary": summary, "names": [], "active": "", "seq": 0}
                _locate_state[summary] = st

            if name and name not in st["names"]:
                st["names"].append(name)
            if name:
                st["active"] = name

            try:
                from openpyxl import load_workbook
                from openpyxl.styles import PatternFill, Font

                # 每次都从原始汇总表重新生成，旧红色自然退回黄色
                wb = load_workbook(summary)
                yellow = PatternFill("solid", fgColor="FFFF00")
                red = PatternFill("solid", fgColor="FFC7CE")
                yellow_font = Font(color="854D0E")
                red_font = Font(color="9C0006", bold=True)

                counts = {}
                for ws in wb.worksheets:
                    for row in ws.iter_rows():
                        for cell in row:
                            if cell.value is None:
                                continue
                            val = str(cell.value)
                            hit_names = [n for n in st["names"] if n and n in val]
                            if not hit_names:
                                continue
                            cell.fill = yellow
                            cell.font = yellow_font
                            if st["active"] and st["active"] in hit_names:
                                cell.fill = red
                                cell.font = red_font
                            for n in hit_names:
                                counts[n] = counts.get(n, 0) + 1

                # 关键：生成新文件名，不覆盖可能正被 Excel 打开的旧副本
                out_dir = os.path.join(output_root(body), "人工核查")
                os.makedirs(out_dir, exist_ok=True)
                st["seq"] += 1
                stamp = datetime.datetime.now().strftime("%H%M%S")
                safe = re.sub(r'[\\/:*?"<>|]', "_", name or "清除")
                copy = os.path.join(
                    out_dir,
                    f"累计高亮_{st['seq']:02d}_{stamp}_{safe}_{os.path.basename(summary)}",
                )
                wb.save(copy)
                try:
                    os.startfile(copy)
                except Exception:
                    pass

                self._audit("清除累计高亮" if reset else "查重姓名高亮", op,
                            detail={"姓名": name, "命中单元格": counts.get(name, 0) if name else 0,
                                    "累计人数": len(st["names"])},
                            file=copy, output_dir=out_dir)
                self._json({
                    "ok": True,
                    "hits": counts.get(name, 0) if name else 0,
                    "active": st["active"] or "",
                    "highlighted": len(st["names"]),
                    "names": list(st["names"]),
                    "copy": copy,
                    "reset": reset,
                })
            except Exception as e:
                import traceback
                self._json({"error": str(e), "trace": traceback.format_exc()}, 500)

    def _api_autofill_terms(self, body):
        """按材料文件夹自动提取学院名称/指导教师，只在当前会话生效，不写盘。"""
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        try:
            auth = authority.collect_authority(folder, output_root=output_root(body))
            # 以编辑区当前内容为基础合并，避免把用户还没保存的删改覆盖掉
            provided = body.get("config")
            base = config.with_defaults(provided) if provided is not None else config.load_config()
            colleges = [str(x).strip() for x in auth.get("学院", []) if str(x).strip()]
            teachers = [str(x).strip() for x in auth.get("教师", []) if str(x).strip()]

            new_colleges = [x for x in colleges if x not in base.get("学院名称", [])]
            new_teachers = [x for x in teachers if x not in base.get("指导老师姓名", [])]

            merged = dict(base)
            merged["学院名称"] = list(dict.fromkeys(base.get("学院名称", []) + colleges))
            merged["指导老师姓名"] = list(dict.fromkeys(base.get("指导老师姓名", []) + teachers))

            # 只读建议：不落盘、不缓存。前端把建议填进编辑区，用户核对删改后
            # 由脱敏请求原样传回。用户删掉的词不会被任何隐藏缓存重新加回来。
            self._audit("自动识别词表", op, detail={"文件夹": folder, "识别学院": len(colleges),
                                                "识别教师": len(teachers)})
            self._json({
                "ok": True, "config": merged,
                "colleges": len(merged["学院名称"]),
                "teachers": len(merged["指导老师姓名"]),
                "new_colleges": len(new_colleges),
                "new_teachers": len(new_teachers),
            })
        except Exception as e:
            import traceback
            # 堆栈只写服务端日志，不回传前端（避免把本机路径/内部结构暴露出去）
            traceback.print_exc()
            self._json({"error": str(e)}, 500)

    def _api_sort(self, body):
        op = self._operator(body)
        if not op:
            return
        folder = clean_path(body.get("folder", ""))
        if not folder or not os.path.isdir(folder):
            return self._json({"error": "文件夹路径无效"}, 400)
        prefix = body.get("prefix", "挑战杯_")
        try:
            start = int(body.get("start", 1))
        except (ValueError, TypeError):
            start = 1
        out = os.path.join(output_root(body), "已排序")
        mapping = sorter.sort_and_rename(folder, out, prefix=prefix, start=start)
        self._audit("编号排序", op, detail={"文件数": len(mapping), "前缀": prefix,
                                        "起始编号": start}, output_dir=out)
        self._json({
            "ok": True, "count": len(mapping), "out": out,
            "mapping": [{"from": a, "to": b} for a, b in mapping],
        })


    def _api_log_action(self, body):
        """记录无法从后端推断的界面操作（如读取词表）。"""
        op = self._operator(body)
        if not op:
            return
        action = str(body.get("action", "")).strip()
        if not action:
            return self._json({"error": "动作不能为空"}, 400)
        self._audit(action, op, detail=body.get("detail") or {})
        self._json({"ok": True})

    def _api_audit_verify(self, body):
        op = self._operator(body)
        if not op:
            return
        ok, count, broken = audit.verify()
        self._audit("校验操作日志", op, detail={"通过": ok, "记录数": count})
        self._json({
            "ok": ok, "count": count, "broken": broken,
            "path": audit.LOG_PATH,
        })


def _win_cmd(args):
    """执行 Windows 命令并容错解码：中文系统 tasklist/netstat 输出是 GBK，
    用 text=True 会按 UTF-8 解码抛 UnicodeDecodeError（在子进程读取线程里）。"""
    try:
        raw = subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                             timeout=8).stdout or b""
        return raw.decode("utf-8", errors="replace")
    except Exception:
        return ""


def _pid_is_python(pid):
    """判断 PID 是否属于本项目进程。

    源码运行时是 python.exe；exe 运行时是打包后的 exe 名，必须一起识别，
    否则打包版启动后旧进程不会被清理，浏览器会连到旧代码。
    """
    output = _win_cmd(["tasklist", "/FI", f"PID eq {pid}", "/NH"]).lower()
    candidates = {
        "python.exe",
        "pythonw.exe",
        os.path.basename(sys.executable).lower(),
        "挑战杯审核助手.exe",
    }
    return any(name for name in candidates if name and name in output)


def _stop_stale_servers():
    """启动前清掉本项目遗留的旧服务，避免浏览器连到旧代码导致“改了没生效”。"""
    pids = set()
    if os.path.isfile(PID_FILE):
        try:
            with open(PID_FILE, encoding="utf-8") as f:
                pids.add(int(f.read().strip()))
        except Exception:
            pass
    for line in _win_cmd(["netstat", "-ano", "-p", "TCP"]).splitlines():
        if "127.0.0.1:8765" in line and "LISTENING" in line.upper():
            try:
                pids.add(int(line.split()[-1]))
            except Exception:
                pass
    killed = False
    for pid in pids:
        if pid == os.getpid() or not _pid_is_python(pid):
            continue
        try:
            subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=8)
            killed = True
        except Exception:
            pass
    if killed:
        time.sleep(0.5)


def _self_check():
    """打包后的免启动自检：只检查资源和可写目录，不启动网页服务。"""
    lines = [
        f"程序：{runtime.APP_NAME}",
        f"版本：{runtime.VERSION}",
        f"资源目录：{RES_DIR}",
        f"数据目录：{APP_DIR}",
    ]
    ok = True

    for name in ("index.html",):
        path = os.path.join(RES_DIR, name)
        good = os.path.isfile(path)
        ok = ok and good
        lines.append(f"{'通过' if good else '失败'}  内置资源：{name}")

    for mod in ("docx", "openpyxl", "fitz", "PIL", "olefile", "rapidocr_onnxruntime", "onnxruntime"):
        try:
            __import__(mod)
            lines.append(f"通过  依赖模块：{mod}")
        except Exception as e:
            ok = False
            lines.append(f"失败  依赖模块：{mod}（{e}）")

    # 项目自己的模块也要验：新增模块若没被 PyInstaller 收进去，
    # 双击 exe 后点功能才会报错，那时排查成本高得多。
    for mod in ("core.textclean", "core.registry", "core.tablemap", "core.paper_check",
                "core.docclass", "core.dedup", "core.authority", "core.summary_form",
                "core.pack", "core.pptx_safe"):
        try:
            __import__(mod)
            lines.append(f"通过  业务模块：{mod}")
        except Exception as e:
            ok = False
            lines.append(f"失败  业务模块：{mod}（{e}）")

    try:
        import rapidocr_onnxruntime as _ocr
        ocr_dir = os.path.dirname(os.path.abspath(_ocr.__file__))
        ocr_ok = os.path.isdir(os.path.join(ocr_dir, "models")) and os.path.isfile(
            os.path.join(ocr_dir, "config.yaml"))
        ok = ok and ocr_ok
        lines.append(f"{'通过' if ocr_ok else '失败'}  OCR 模型资源")
    except Exception as e:
        ok = False
        lines.append(f"失败  OCR 模型资源（{e}）")

    try:
        probe = os.path.join(APP_DIR, ".selfcheck")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        lines.append("通过  数据目录可写")
    except Exception as e:
        ok = False
        lines.append(f"失败  数据目录不可写：{e}")

    lines.append("结论：" + ("打包正常，可以双击使用" if ok else "打包异常，请把本文件发给维护者"))
    report = os.path.join(APP_DIR, "自检结果.txt")
    try:
        with open(report, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
    except Exception:
        report = ""

    if sys.stdout:
        try:
            for line in lines:
                print(line)
        except Exception:
            pass
    return ok, report


def main():
    if "--check" in sys.argv:
        ok, _report = _self_check()
        return 0 if ok else 1

    _stop_stale_servers()
    server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    with open(PID_FILE, "w", encoding="utf-8") as f:
        f.write(str(os.getpid()))
    url = f"http://127.0.0.1:{PORT}/"
    print("=" * 50)
    print("  挑战杯材料审核助手已启动")
    print(f"  浏览器地址：{url}")
    print("  关闭窗口即可退出")
    print("=" * 50)
    threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    sys.exit(main())
