# -*- coding: utf-8 -*-
"""编号排序：按编号规则批量重命名电子版材料并排序归档。"""
import os
import re
import shutil


def natural_key(name):
    """让 2 排在 10 前面，而不是字典序。"""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def sort_and_rename(folder, out_folder, prefix="", start=1, progress=None):
    """扫描文件夹里的材料，按自然序编号重命名复制到输出文件夹。

    返回 [(原文件名, 新文件名), ...]
    """
    files = []
    out_abs = os.path.abspath(out_folder)
    for root, dirs, names in os.walk(folder):
        root_abs = os.path.abspath(root)
        # 跳过整个输出目录子树（含已脱敏/差异对照/人工核查/已忽略等），
        # 否则输出目录若在材料文件夹内，历史产物会被再次排序重命名
        if root_abs == out_abs or root_abs.startswith(out_abs + os.sep):
            dirs[:] = []
            continue
        # 同样跳过其它产物目录，避免把已脱敏副本当作原始材料
        dirs[:] = [d for d in dirs if d not in ("已脱敏", "已忽略", "差异对照", "人工核查", "规则快照", "已排序")]
        for fn in names:
            if fn.startswith("~$"):
                continue
            ext = os.path.splitext(fn)[1].lower()
            if ext in (".docx", ".doc", ".pdf", ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"):
                files.append(os.path.join(root, fn))

    files.sort(key=lambda p: natural_key(os.path.basename(p)))
    os.makedirs(out_folder, exist_ok=True)
    mapping = []
    for i, path in enumerate(files, start=start):
        ext = os.path.splitext(path)[1]
        new_name = f"{prefix}{i:03d}{ext}"
        dst = os.path.join(out_folder, new_name)
        shutil.copy2(path, dst)
        mapping.append((os.path.basename(path), new_name))
        if progress:
            progress(f"{os.path.basename(path)}  →  {new_name}")
    return mapping
