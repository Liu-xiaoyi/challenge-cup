# -*- coding: utf-8 -*-
"""把本地网页工具打包成单文件 exe。

对外只发「发布包/挑战杯材料审核助手.exe」和「发布包/使用说明.txt」，
不要发项目源码、index.html、core 文件夹或 build/ 中间产物。
"""
import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
APP_NAME = "挑战杯材料审核助手"
DIST = ROOT / "发布包"
BUILD = ROOT / "build"
SPEC = ROOT / f"{APP_NAME}.spec"
EXE = DIST / f"{APP_NAME}.exe"
README = DIST / "使用说明.txt"

README_TEXT = """挑战杯材料审核助手 · 使用说明
================================

一、启动
1. 双击「挑战杯材料审核助手.exe」
2. 会弹出一个黑色命令行窗口，显示「已启动」；不要关闭它
3. 浏览器会自动打开工具页面；如果没弹出，手动访问：
   http://127.0.0.1:8765/

二、退出
在黑色命令行窗口按 Ctrl + C，或直接关闭那个窗口。

三、文件名乱、格式不统一怎么办
不用手工改名。申报表、汇总表、策划书/报告书都按正文内容和表格结构识别，
文件名只作为看不懂正文时的兜底；“附件5.xlsx”“乱文件A.docx”也能读。
手机号带横杠/空格/全角、成员名单用空格分隔、汇总表换列名换列序都能容错。
老式 .doc 请先另存为 .docx；.pptx、图片、.zip 内的材料都会纳入处理，
.pptx 里的图片文字和 .rar 无法自动处理，会在结果里明确列出交人工核对。

四、数据放在哪
词表、操作日志、输出文件默认生成在 exe 所在目录：
- 敏感词表.json
- 日志/操作日志.jsonl
- 输出/
可以自己在网页里指定任意输出目录。

五、隐私
所有材料只在本机处理，不联网、不上传。

六、纸质材料核查与编号对齐（收材料第一关）
首页「纸质核查清单 & 编号对齐」：
- 生成纸质核查清单：按电子材料预填编号/项目/负责人/材料类型，
  盖章、签字、日期、结论等列一律留空由人工填写（程序不替你判断盖章是否齐全）。
- 纸质 vs 电子 编号对照：填纸质编号清单（支持 001,002,003 或 001-013，
  也可给一个第一列为编号的 Excel），列出缺材料、多材料、重号、断号。
  只报差异，不自动改名、不删文件。
推荐流程：纸质核查/编号对齐 → 材料乱先整理 → 汇总表生成或核对
        → 多报查重 → 隐私脱敏 → 编号排序。

七、自检
在命令行进入本文件夹，运行：
  挑战杯材料审核助手.exe --check
会在同目录生成「自检结果.txt」；显示「打包正常，可以双击使用」即可正常分发。
"""


def run():
    DIST.mkdir(parents=True, exist_ok=True)
    if EXE.exists():
        EXE.unlink()

    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--console",
        "--optimize=2",
        "--name", APP_NAME,
        "--add-data", f"{ROOT / 'index.html'}{os.pathsep}.",
        "--collect-all", "rapidocr_onnxruntime",
        "--collect-all", "onnxruntime",
        "--distpath", str(DIST),
        "--workpath", str(BUILD),
        "--specpath", str(ROOT),
        str(ROOT / "server.py"),
    ]

    print("开始打包，请稍候……")
    subprocess.run(cmd, check=True, cwd=str(ROOT))

    if not EXE.exists():
        raise RuntimeError(f"打包结束但未找到 exe：{EXE}")

    README.write_text(README_TEXT, encoding="utf-8")

    # 发布包里绝不放任何源码或中间产物
    for junk in ("敏感词表.json", "自检结果.txt", "server.pid", ".selfcheck", ".write_probe"):
        p = DIST / junk
        if p.exists():
            p.unlink()
    log_dir = DIST / "日志"
    if log_dir.exists():
        shutil.rmtree(log_dir, ignore_errors=True)
    out_dir = DIST / "输出"
    if out_dir.exists():
        shutil.rmtree(out_dir, ignore_errors=True)

    print("=" * 50)
    print("打包完成！")
    print(f"发布目录：{DIST}")
    print(f"exe：{EXE}")
    print("只把「发布包」文件夹发给使用者，不要发项目源码。")
    print("=" * 50)


if __name__ == "__main__":
    run()
