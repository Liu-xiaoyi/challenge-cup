# -*- coding: utf-8 -*-
"""压缩包只读展开：把同学交来的 .zip 里的材料摊开，交给扫描层读取。

背景（2026-12-03 真实样本实测）：示例学院 18 份材料里有 4 个压缩包
（3 个 .zip + 1 个 .rar），PPT、申报表、正文全藏在里面。旧版只把压缩包列进
「未支持格式」，等于 22% 的材料一份都没进审核。

原则：
- **只读原件**，绝不写回材料目录；展开到输出目录下的独立子树。
- 防 zip-slip（../、绝对路径、盘符）、防 zip bomb（单条目/总量上限）。
- 中文 zip 常见 GBK 文件名被 cp437 误解码，按 GBK 还原，否则中文名全乱码。
- .rar 本机没有 unrar/7z 时不猜、不静默跳过，进「无法解析」清单交人工。
"""
import os
import re
import zipfile

EXPAND_DIR = "_压缩包展开"
MAX_ENTRY_BYTES = 400 * 1024 * 1024      # 单条目 400MB
MAX_TOTAL_BYTES = 1200 * 1024 * 1024     # 单包累计 1.2GB
SKIP_PARTS = ("__MACOSX", ".DS_Store", "Thumbs.db", "desktop.ini")


def fix_name(name):
    """cp437 误解码的 GBK 中文名还原；已是正常 Unicode 时原样返回。"""
    if not isinstance(name, str):
        return name
    try:
        raw = name.encode("cp437")
    except UnicodeEncodeError:
        return name            # 本来就是 Unicode，无需还原
    for enc in ("gbk", "gb18030", "utf-8"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return name


def safe_rel(name):
    """把 zip 条目名规整成安全的相对路径；不安全返回 None。"""
    n = fix_name(name).replace("\\", "/")
    if not n or n.endswith("/"):
        return None
    if any(p in SKIP_PARTS for p in n.split("/")):
        return None
    if re.match(r"^[A-Za-z]:", n) or n.startswith("/"):
        return None
    parts = [p for p in n.split("/") if p not in ("", ".", "..")]
    if not parts:
        return None
    # 去掉路径里的控制字符 / Windows 非法字符，避免落盘失败
    clean = []
    for p in parts:
        p = re.sub(r'[<>:"|?*\x00-\x1f]', "_", p).rstrip(" ")
        if p:
            clean.append(p)
    return os.path.join(*clean) if clean else None


def find_archives(folder, output_root=None):
    """列出材料目录里的压缩包；跳过输出目录与产物目录。"""
    from .extractor import source_walk, ARTIFACT_DIRS
    out = []
    for root, dirs, files in source_walk(folder, output_root):
        dirs[:] = [d for d in dirs if d not in ARTIFACT_DIRS and d != EXPAND_DIR]
        for fn in files:
            if os.path.splitext(fn)[1].lower() in (".zip", ".rar"):
                out.append(os.path.join(root, fn))
    return sorted(out)


def expand_archives(folder, output_root, progress=None):
    """展开所有 .zip；返回 (展开根目录或 None, 报告 dict)。

    报告包含已展开条目、无法解析的 .rar、被安全规则跳过的条目，
    服务端应把「无法解析」作为显式告警回传前端，绝不静默。
    """
    def note(msg):
        if progress:
            progress(msg)

    dest_root = os.path.join(output_root, EXPAND_DIR)
    archives = find_archives(folder, output_root)
    report = {"压缩包总数": len(archives), "已展开": [], "无法解析": [],
              "跳过条目": [], "展开文件数": 0, "展开根目录": ""}
    if not archives:
        return None, report

    for path in archives:
        base = os.path.splitext(os.path.basename(path))[0]
        ext = os.path.splitext(path)[1].lower()
        if ext == ".rar":
            report["无法解析"].append({
                "文件": os.path.basename(path),
                "原因": "本机没有 unrar / 7-Zip，Python 标准库无法读取 RAR；请人工解压后重新审核",
            })
            note("RAR 无法解析（需人工解压）：" + os.path.basename(path))
            continue
        target = os.path.join(dest_root, base)
        # 同名压缩包（不同赛道）不互相覆盖
        i = 1
        while os.path.isdir(target) and any(os.path.isfile(os.path.join(target, f))
                                            for f in os.listdir(target)):
            target = os.path.join(dest_root, base + "_%d" % i)
            i += 1
        try:
            z = zipfile.ZipFile(path)
        except Exception as e:
            report["无法解析"].append({"文件": os.path.basename(path),
                                      "原因": "压缩包损坏：%s" % e})
            continue
        n_ok, total = 0, 0
        files = []
        with z:
            for info in z.infolist():
                if info.is_dir():
                    continue
                rel = safe_rel(info.filename)
                if rel is None:
                    report["跳过条目"].append({"压缩包": os.path.basename(path),
                                              "条目": fix_name(info.filename),
                                              "原因": "不安全路径或临时文件"})
                    continue
                if info.file_size > MAX_ENTRY_BYTES or total + info.file_size > MAX_TOTAL_BYTES:
                    report["跳过条目"].append({"压缩包": os.path.basename(path),
                                              "条目": rel, "原因": "超过体积上限（疑似压缩包炸弹）"})
                    continue
                dst = os.path.join(target, rel)
                # 二次确认落盘路径确实在 target 内
                if not os.path.abspath(dst).startswith(os.path.abspath(target) + os.sep):
                    report["跳过条目"].append({"压缩包": os.path.basename(path),
                                              "条目": rel, "原因": "越界路径"})
                    continue
                os.makedirs(os.path.dirname(dst), exist_ok=True)
                # 同名条目加序号，避免静默覆盖
                if os.path.exists(dst):
                    stem, suffix = os.path.splitext(dst)
                    k = 1
                    while os.path.exists("%s_%d%s" % (stem, k, suffix)):
                        k += 1
                    dst = "%s_%d%s" % (stem, k, suffix)
                try:
                    with z.open(info) as s, open(dst, "wb") as t:
                        while True:
                            buf = s.read(1024 * 1024)
                            if not buf:
                                break
                            t.write(buf)
                except Exception as e:
                    report["跳过条目"].append({"压缩包": os.path.basename(path),
                                              "条目": rel, "原因": "解压失败：%s" % e})
                    continue
                n_ok += 1
                total += info.file_size
                files.append(os.path.relpath(dst, target))
        report["已展开"].append({"压缩包": os.path.basename(path), "条目数": n_ok,
                                 "目录": os.path.basename(target), "文件": files[:20]})
        report["展开文件数"] += n_ok
        note("已展开 %s：%d 个文件" % (os.path.basename(path), n_ok))

    report["展开根目录"] = dest_root if report["展开文件数"] else ""
    return (dest_root if report["展开文件数"] else None), report
