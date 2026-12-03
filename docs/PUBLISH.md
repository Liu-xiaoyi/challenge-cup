# 今晚发布到 GitHub 的检查清单

按顺序做，全程不需要改动源码。

## 1. 推送前最后一遍本地检查

在本目录（本文件所在的仓库根目录）执行：

```bash
python -X utf8 快速自检.py          # 应为 70 项通过 / 0 项失败
python -X utf8 -m py_compile server.py core/*.py 快速自检.py 打包.py make_test_data.py launcher.py
```

确认目录里**没有**这些文件（它们应被 `.gitignore` 排除）：
`敏感词表.json`、`日志/`、`输出/`、`测试数据/`、`发布包/`、`build/`、`备份_*/`、`*.exe`。

> 跑完自检 / `make_test_data.py` 后，上面几个路径会被自动生成，`__pycache__/` 也会出现，
> 这属于正常现象且都在 `.gitignore` 里，不会进 commit。想让目录干净可直接删掉再推；
> CI 的隐私守护会把它们当作「不该入库的文件」拦一次，是预期行为。

## 2. 配置提交身份

避免把个人邮箱写进 commit 元数据。在 GitHub → Settings → Emails 里找到
`ID+用户名@users.noreply.github.com`，然后：

```bash
git config user.name  "你的 GitHub 用户名"
git config user.email "ID+用户名@users.noreply.github.com"
```

## 3. 先建**私有**仓库

```bash
git init
git add -A
git status --short          # 逐行看一遍：应该只有 42 个文本/源码文件，约 570 KB
git commit -m "Initial release: offline, auditable challenge-cup material review toolkit"
git branch -M main
git remote add origin https://github.com/<用户名>/<仓库名>.git
git push -u origin main
```

推完**在网页上通读一遍** README、core 里的注释、docs，确认没有真实姓名、
电话、微信号、本机路径、真实材料截图。CI 里的「隐私守护」会用通用规则再扫一次。

> 如果之前曾把含真实材料的内容推上去过，别只删文件：重新 `git init` 一个干净仓库，
> 或用 `git filter-repo` 清历史。公开仓库即使随后删除，也可能已被克隆或缓存。

## 4. 确认无误后改成 Public

Settings → Danger Zone → Change visibility → Public。
**顺序不能反**：公开仓库即使随后删除文件，也可能已被克隆或缓存。

## 5. exe 走 Releases，不要进 Git

`发布包/挑战杯材料审核助手.exe` 约 174 MB，GitHub 对单文件 > 100 MiB
会直接拒绝整个 push。正确做法：

1. 本地 `python 打包.py`，再运行 `发布包/挑战杯材料审核助手.exe --check`；
2. GitHub → Releases → Create a new release → 上传 exe（单资产上限 2 GiB）；
3. 同时附上 `LICENSE` 和 `THIRD_PARTY_NOTICES.md`，说明二进制内含 AGPL-3.0 组件
   及源码地址。

## 6. 仓库设置建议

- Description 写清「离线 / 可审计 / 隐私优先」，不要写真实个人联系方式；
- Topics：`python` `offline` `privacy` `ocr` `document-processing` `competition`；
- 勾选 Issues，把「已知边界」里的内容拆成第一批 issue，显得项目在持续维护；
- 截图只用 `python make_test_data.py` 生成的合成材料，别用任何真实材料；
- **可选**：在 Settings → Secrets → Actions 新建 `PRIVACY_EXTRA_PATTERNS`，
  一行一个正则，填入本院需要额外拦截的专属关键词。它只存在 GitHub Secret 里，
  **不会出现在仓库任何文件中**；不配置也能跑，只是少一层本院定制拦截。

## 7. 常见坑

| 现象 | 原因 / 处理 |
| --- | --- |
| `GH001: Large file detected` | 有文件 > 100 MiB 进了 commit。删掉后用 `git filter-repo` 或重新 init 干净仓库，别只删文件 |
| CI 里 `pip install` 很慢 | `rapidocr_onnxruntime` / `onnxruntime` 轮子较大，首次约几分钟，正常 |
| clone 后 `python 快速自检.py` 报缺模块 | 先 `pip install -r requirements.txt` |
| 自检显示「3 类本机材料回归未配置」 | 正常，公开仓库默认只跑合成回归；要跑真实材料见 README |
| Releases 上传失败 | 换浏览器或改用 `gh release create`；不要改用 Git LFS（免费带宽计原仓库） |
