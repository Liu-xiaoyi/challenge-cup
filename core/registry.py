# -*- coding: utf-8 -*-
"""共享扫描层：一次遍历、按需提取、结果复用。

解决的问题：过去 authority / names / dedup / summary_form / server 各自
os.walk + extract_text + Document，同一份 PDF 被 OCR 好几遍；而且置信度、
「不支持的格式」这些信息在各自的循环里都丢掉了。

设计：
- 构造时只做一次轻量遍历，列出全部文件（含不支持的格式）。
- 文本与类型判定**惰性**提取并缓存：没被用到的文件根本不读。
- 所有模块通过 `registry=` 参数共享同一个实例；不传时自动建一个临时实例，
  旧调用方式保持兼容，基线数字不受影响。
- 只读，不写材料、不缓存到磁盘。
"""
from __future__ import annotations

import os
from collections import Counter

from . import docclass, extractor


class Registry:
    def __init__(self, folder, output_root=None, progress=None, extra_roots=None):
        self.folder = os.path.abspath(folder)
        self.output_root = output_root
        self.progress = progress
        # 额外扫描根：压缩包展开目录等「不在材料文件夹内、但属于本批材料」的文件。
        # 2026-12-03 真实样本里 PPT / 申报表全在 .zip 内，只读展开后必须纳入同一次扫描。
        self.extra_roots = [os.path.abspath(r) for r in (extra_roots or [])
                            if r and os.path.isdir(r)
                            and os.path.abspath(r) != self.folder]
        self.files = []
        self.supported = []
        self.excel = []
        self.unsupported = []
        self._text = {}
        self._analysis = {}
        self._scanned = False
        self._scan()

    def _note(self, msg):
        if self.progress:
            self.progress(msg)

    def _scan(self):
        if self._scanned:
            return
        self._scanned = True
        for base in [self.folder] + self.extra_roots:
            for root, _, names in extractor.source_walk(base, self.output_root):
                for fn in names:
                    if fn.startswith("~$"):
                        continue
                    path = os.path.join(root, fn)
                    ext = os.path.splitext(fn)[1].lower()
                    if path in self.files:
                        continue
                    self.files.append(path)
                    if ext in (".xlsx", ".xls"):
                        self.excel.append(path)
                    elif ext in extractor.SUPPORTED:
                        self.supported.append(path)
                    elif ext:
                        self.unsupported.append((path, ext))
        self.files.sort()
        self.supported.sort()
        self.excel.sort()

    # ---------- 惰性读取 ----------
    def text(self, path):
        if path not in self._text:
            try:
                self._text[path] = extractor.extract_text(path) or ""
            except Exception:
                self._text[path] = ""
        return self._text[path]

    def analyze(self, path):
        if path not in self._analysis:
            ext = os.path.splitext(path)[1].lower()
            if ext in (".xlsx", ".xls"):
                self._analysis[path] = docclass.analyze(path)
            else:
                self._analysis[path] = docclass.analyze(path, self.text(path))
        return self._analysis[path]

    def kind(self, path):
        return self.analyze(path)["kind"]

    def paths_of_kind(self, *kinds):
        return [p for p in self.supported + self.excel
                if self.analyze(p)["kind"] in kinds]

    def is_form(self, path):
        return self.kind(path) == "申报表"

    def is_summary(self, path):
        return self.kind(path) == "汇总表"

    # ---------- 人机回环需要的元信息 ----------
    def unsupported_report(self):
        """未纳入处理的格式清单：不静默丢弃，明确告诉使用者。"""
        counts = Counter(ext for _, ext in self.unsupported)
        return {
            "总数": len(self.unsupported),
            "按格式": dict(counts),
            "文件": [os.path.basename(p) for p, _ in self.unsupported],
            "说明": "这些文件本次未被读取（程序处理 Word/PDF/PPT/图片；"
                    ".zip 会自动展开，.rar 需人工解压后重新审核）；"
                    "如其中有需要审核的材料，请人工处理或转成受支持格式。",
        }

    def low_confidence(self):
        """低/中置信度判定清单：交人确认，不冒充准确结果。

        只统计本次流程**实际判定过**的文件（_analysis 缓存里已有的），
        绝不为凑清单去全量解析所有材料 —— 那会让只读汇总表的查重
        平白多解析几十份 PDF。没被读过的文件本来也不该给判定结论。
        """
        out = []
        for path, item in self._analysis.items():
            if item["confidence"] in ("低", "中"):
                out.append({
                    "文件": os.path.basename(path),
                    "判定": item["kind"],
                    "置信度": item["confidence"],
                    "依据": item["reasons"],
                })
        return out

    def coverage_report(self):
        """本次处理覆盖情况：给前端展示，避免「绿灯=全都没问题」的错觉。"""
        return {
            "扫描文件总数": len(self.files),
            "已纳入处理文档": len(self.supported),
            "已纳入处理表格": len(self.excel),
            "本次实际解析": len(self._analysis),
            "未纳入处理": self.unsupported_report(),
            "低置信度": self.low_confidence(),
        }


def build(folder, output_root=None, progress=None, extra_roots=None):
    return Registry(folder, output_root=output_root, progress=progress,
                    extra_roots=extra_roots)
