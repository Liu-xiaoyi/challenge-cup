# 第三方依赖与许可

本项目采用 **AGPL-3.0**（见 [LICENSE](LICENSE)）。选择它的直接原因是核心依赖
PyMuPDF 采用 AGPL-3.0 / 商业双许可：若把本工具标成 MIT 却在 Releases 里分发
打包了 PyMuPDF 的 exe，许可口径会自相矛盾。

> 以下为依赖许可的整理记录，不构成法律意见。分发二进制前请自行复核上游许可文本。

| 依赖 | 用途 | 许可 |
| --- | --- | --- |
| [PyMuPDF](https://pymupdf.io/) (`fitz`) | PDF 文字提取、白框遮挡、整页栅格化 | **AGPL-3.0** 或 Artifex 商业许可（双许可） |
| [python-docx](https://github.com/python-openxml/python-docx) | Word 段落/表格读写与 `XXX` 替换 | MIT |
| [openpyxl](https://openpyxl.readthedocs.io/) | 汇总表、对照表、通知名单读写 | MIT |
| [Pillow](https://python-pillow.org/) | 图片处理与像素级验证 | HPND |
| [rapidocr_onnxruntime](https://github.com/RapidAI/RapidOCR) | 扫描件 / 图片 OCR | Apache-2.0 |
| [onnxruntime](https://github.com/microsoft/onnxruntime) | OCR 推理运行时 | MIT |
| [olefile](https://github.com/decalage2/olefile) | 老式 `.doc` 二进制解析 | BSD |
| [PyInstaller](https://www.pyinstaller.org/) | 单文件 exe 打包（仅开发期依赖） | GPL-2.0-with-classpath-exception |

## 分发时的注意事项

- 仓库内**不含** exe。可执行文件通过 GitHub Releases 单独分发，每个资产需 < 2 GiB。
- Releases 里应同时附上 `LICENSE` 与本文件，说明二进制内含 AGPL-3.0 组件及获取源码的地址。
- 若将来把 PDF 处理换成 pypdfium2（BSD-3-Clause）等宽松许可组件，可重新评估主许可；
  当前不建议在未替换依赖的情况下改用 MIT/Apache。
- 字体：`make_test_data.py` 在 Windows 上优先使用系统 `simsun.ttc` 生成中文样例 PDF，
  非 Windows 回退到 PyMuPDF 内置 `china-s`。字体文件不随仓库分发。
