# -*- coding: utf-8 -*-
"""固定词表配置。用户可在界面里直接编辑，保存为 JSON。"""
import json
import os

from . import runtime

BASE_DIR = runtime.APP_DIR
CONFIG_PATH = os.path.join(BASE_DIR, "敏感词表.json")

# 默认词表示例：把你们学院真实的指导老师、学院名称填进去
DEFAULT_CONFIG = {
    # 固定词表默认为空：每次打开只显示标题，实际词由输入文件夹后自动提取或手动保存
    "固定敏感词": [],
    "指导老师姓名": [],
    "学院名称": [],
    "其他需脱敏词": [],
    "电话正则": "1[3-9]\\d{9}",
    "学号正则": "(?:学号|编号)[:：]?\\s*(\\d{8,12})",
    "姓名正则": "(?:姓名|负责人|项目负责人|申请人)\\s*[:：]\\s*([\\u4e00-\\u9fa5]{2,4})",
    "邮箱正则": "[\\w.+-]+@[\\w-]+\\.[\\w.-]+",
}


def load_config():
    if not os.path.exists(CONFIG_PATH):
        save_config(DEFAULT_CONFIG)
        return dict(DEFAULT_CONFIG)
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        # 补齐新增字段
        for k, v in DEFAULT_CONFIG.items():
            data.setdefault(k, v)
        return data
    except Exception:
        return dict(DEFAULT_CONFIG)


def save_config(data):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def with_defaults(data):
    """把一份（可能来自前端编辑区的）配置补齐默认值并规范类型。

    关键：词表分类必须是列表，正则必须是字符串，避免前端传来的脏数据
    在脱敏时报错或被当成空词表。用户没给的分类沿用默认值（默认词表为空）。
    """
    out = dict(DEFAULT_CONFIG)
    if isinstance(data, dict):
        for k, v in data.items():
            out[k] = v
    for k in ("固定敏感词", "指导老师姓名", "学院名称", "其他需脱敏词"):
        v = out.get(k, [])
        if isinstance(v, str):
            v = [v]
        if not isinstance(v, list):
            v = []
        out[k] = [str(x).strip() for x in v if str(x).strip()]
    for k in ("电话正则", "学号正则", "姓名正则", "邮箱正则"):
        v = out.get(k, "")
        if isinstance(v, list):
            v = v[0] if v else ""
        out[k] = str(v) if v is not None else ""
    return out


def collect_fixed_words(cfg):
    """把所有固定词合并成一个去重列表。"""
    words = []
    for key in ("固定敏感词", "指导老师姓名", "学院名称", "其他需脱敏词"):
        for w in cfg.get(key, []):
            w = str(w).strip()
            if w and w not in words:
                words.append(w)
    return words
