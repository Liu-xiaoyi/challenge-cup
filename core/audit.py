# -*- coding: utf-8 -*-
"""只追加、带哈希链的操作审计日志。

每条记录包含：序号、时间、操作人、动作、对象、文件哈希、上一条哈希、本条哈希。
任何对历史记录的修改都会导致后续哈希校验失败。
"""
import datetime
import hashlib
import json
import os
import threading

from . import runtime

BASE_DIR = runtime.APP_DIR
LOG_DIR = os.path.join(BASE_DIR, "日志")
LOG_PATH = os.path.join(LOG_DIR, "操作日志.jsonl")
GENESIS = "0" * 64
_lock = threading.Lock()


def _canon(obj):
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def _last_hash_and_seq():
    if not os.path.exists(LOG_PATH):
        return GENESIS, 0
    last, seq = GENESIS, 0
    with open(LOG_PATH, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
            except Exception:
                continue
            seq = rec.get("seq", seq)
            last = rec.get("hash", last)
    return last, seq


def sha256_file(path):
    """计算文件 SHA256，用于证明审计对象未被调包。"""
    if not path or not os.path.isfile(path):
        return ""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def append(action, operator, detail=None, file="", file_sha256=None, output_dir=""):
    """追加一条审计记录，返回该记录。"""
    with _lock:
        prev, seq = _last_hash_and_seq()
        entry = {
            "seq": seq + 1,
            "time": datetime.datetime.now().isoformat(timespec="seconds"),
            "operator": str(operator or "").strip(),
            "action": str(action or "").strip(),
            "detail": detail or {},
            "file": str(file or ""),
            "file_sha256": file_sha256 if file_sha256 is not None else sha256_file(file),
            "output_dir": str(output_dir or ""),
            "prev_hash": prev,
        }
        entry["hash"] = hashlib.sha256(_canon(entry).encode("utf-8")).hexdigest()
        os.makedirs(LOG_DIR, exist_ok=True)
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(_canon(entry) + "\n")
        return entry


def read_all():
    records = []
    if not os.path.exists(LOG_PATH):
        return records
    with open(LOG_PATH, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                records.append(json.loads(line))
            except Exception:
                continue
    return records


def verify():
    """校验哈希链是否完整。返回 (是否通过, 记录数, 出错序号)。

    关键：必须逐行读取原始文件，任何非空但无法解析的行都直接判失败 —— 
    不能像 read_all 那样跳过坏行，否则末行被截断/篡改后校验会误报"通过"。
    """
    if not os.path.exists(LOG_PATH):
        return True, 0, 0
    records = []
    with open(LOG_PATH, "r", encoding="utf-8") as f:
        for line_no, line in enumerate(f, start=1):
            line = line.strip()
            if not line:
                continue
            try:
                records.append(json.loads(line))
            except Exception:
                # 非空坏行（截断/手工编辑/磁盘错误）：整条链不可信
                return False, len(records) + 1, line_no
    prev = GENESIS
    for i, rec in enumerate(records, start=1):
        # 序号必须连续：否则说明中间/末尾有记录被删除
        if rec.get("seq") != i:
            return False, len(records), i
        if rec.get("prev_hash") != prev:
            return False, len(records), i
        body = dict(rec)
        body.pop("hash", None)
        expect = hashlib.sha256(_canon(body).encode("utf-8")).hexdigest()
        if rec.get("hash") != expect:
            return False, len(records), i
        prev = rec.get("hash", GENESIS)
    return True, len(records), 0
