# -*- coding: utf-8 -*-
"""
自动总结：扫描指定目录里的聊天记录 xlsx，发现新增/更新就生成 Word 总结。

设计原则
    · 只处理「已经导出成 Excel」的文件——QQ 本体不产出 xlsx，导出这一步由导出工具完成
    · 输出写回 Excel 同目录，文件名加「_总结.docx」；Excel 更新后自动覆盖重算
    · 状态记在 JSON 里，重复扫描不会重复生成，也不会漏掉更新
    · 全程无窗口，供计划任务调用；日志追加到文件，便于事后核对

配置文件（默认与程序同目录的 自动总结.json）
    {
      "监听目录": ["E:\\...\\Tencent Files", "E:\\...\\QQ\\Downloads"],
      "包含子目录": true,
      "输出到同目录": true,
      "忽略更早(秒)": 30,
      "日志": "C:\\Users\\xxx\\AppData\\Roaming\\chat-summary\\自动总结.log",
      "状态": "C:\\Users\\xxx\\AppData\\Roaming\\chat-summary\\state.json"
    }
"""

from __future__ import annotations

import json
import os
import sys
import time
from datetime import datetime

import chat_core

# 打包成 exe 后 __file__ 在临时解包目录里，配置必须跟着 exe 走
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_NAME = "自动总结.json"
EXCEL_SUFFIXES = (".xlsx", ".xlsm")

STATE_DIR = os.path.join(os.environ.get("APPDATA", APP_DIR), "chat-summary")


def default_config():
    """首次运行时按机器实际情况生成配置。"""
    candidates = [
        r"E:\office work\Chat\QQ\Tencent Files",
        r"E:\office work\Chat\QQ\Downloads",
        r"E:\office work\Edit\Obsidian Vault\考研",
    ]
    roots = [p for p in candidates if os.path.isdir(p)]
    if not roots:  # 兜底：QQ 默认目录
        roots = [os.path.expandvars(r"%USERPROFILE%\Documents\Tencent Files")]
    return {
        "监听目录": roots,
        "包含子目录": True,
        "输出到同目录": True,
        "忽略更早(秒)": 30,
        "日志": os.path.join(STATE_DIR, "自动总结.log"),
        "状态": os.path.join(STATE_DIR, "state.json"),
    }


def load_config(path=None):
    path = path or os.path.join(APP_DIR, CONFIG_NAME)
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8-sig") as f:
                cfg = json.load(f)
            base = default_config()
            base.update({k: v for k, v in cfg.items() if v not in (None, "", [])})
            return base
        except (OSError, json.JSONDecodeError):
            pass
    cfg = default_config()
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
    return cfg


def log_line(log_path, text):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {text}"
    try:
        os.makedirs(os.path.dirname(log_path), exist_ok=True)
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass
    return line


def _load_state(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        data.setdefault("files", {})
        return data
    except (OSError, json.JSONDecodeError):
        return {"files": {}, "last_run": ""}


def _save_state(path, state):
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    except OSError:
        pass


def iter_excels(roots, recursive=True):
    seen = set()
    for root in roots:
        if not os.path.isdir(root):
            continue
        if recursive:
            walker = os.walk(root)
        else:
            walker = [(root, [], os.listdir(root))]
        for dirpath, _dirs, files in walker:
            for name in files:
                low = name.lower()
                if not low.endswith(EXCEL_SUFFIXES):
                    continue
                if name.startswith("~$") or "_总结" in name or name.startswith("."):
                    continue
                full = os.path.join(dirpath, name)
                if full in seen:
                    continue
                seen.add(full)
                yield full


def is_chat_export(path):
    """只认带「聊天记录」工作表的导出文件，避免把普通表格也总结一遍。"""
    try:
        from openpyxl import load_workbook

        wb = load_workbook(path, read_only=True)
        names = set(wb.sheetnames)
        wb.close()
        return "聊天记录" in names
    except Exception:
        return False


def output_path_for(src, cfg):
    if cfg.get("输出到同目录", True):
        folder = os.path.dirname(src)
    else:
        folder = cfg.get("输出目录") or os.path.dirname(src)
    base = os.path.splitext(os.path.basename(src))[0]
    return os.path.join(folder, f"{base}_总结.docx")


def scan(config_path=None, force=False):
    """扫描并生成；返回 (成功列表, 失败列表, 跳过数)。"""
    cfg = load_config(config_path)
    state = _load_state(cfg["状态"])
    log_path = cfg["日志"]
    min_age = float(cfg.get("忽略更早(秒)", 30))
    now = time.time()

    done, failed, skipped = [], [], 0
    files = list(iter_excels(cfg["监听目录"], cfg.get("包含子目录", True)))
    log_line(log_path, f"开始扫描：{len(files)} 个候选 Excel，目录 {len(cfg['监听目录'])} 个")

    for src in files:
        try:
            mtime = os.path.getmtime(src)
        except OSError:
            continue
        if not force and (now - mtime) < min_age:
            skipped += 1
            continue

        out = output_path_for(src, cfg)
        prev = state["files"].get(src, {})
        docx_exists = os.path.exists(out)
        docx_mtime = os.path.getmtime(out) if docx_exists else 0
        unchanged = (
            abs(prev.get("mtime", 0) - mtime) < 1
            and docx_exists
            and abs(prev.get("docx_mtime", 0) - docx_mtime) < 1
        )
        if unchanged and not force:
            skipped += 1
            continue

        if not is_chat_export(src):
            state["files"][src] = {
                "mtime": mtime,
                "skip": "无「聊天记录」工作表",
                "updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            log_line(log_path, f"跳过（不是聊天记录导出）：{os.path.basename(src)}")
            skipped += 1
            continue

        try:
            stats = chat_core.analyze(src, top_n=20)
            if not stats["total"]:
                state["files"][src] = {
                    "mtime": mtime,
                    "skip": "0 条消息",
                    "updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }
                log_line(log_path, f"跳过（没有消息记录）：{os.path.basename(src)}")
                skipped += 1
                continue
            title = os.path.splitext(os.path.basename(src))[0]
            chat_core.build_doc(stats, title, out, top_n=20)
            state["files"][src] = {
                "mtime": mtime,
                "docx": out,
                "docx_mtime": os.path.getmtime(out),
                "summary": f"{stats['total']} 条 / {stats['days']} 天 / {stats['active_senders']} 人",
                "updated": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            done.append((src, out))
            log_line(log_path, f"已生成：{os.path.basename(src)} → {os.path.basename(out)}（{state['files'][src]['summary']}）")
        except Exception as exc:  # 单个文件失败不影响整体
            failed.append((src, str(exc)))
            log_line(log_path, f"失败：{os.path.basename(src)} → {exc}")

    state["last_run"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    _save_state(cfg["状态"], state)
    log_line(log_path, f"扫描结束：成功 {len(done)}，失败 {len(failed)}，跳过 {skipped}")
    return done, failed, skipped


def summarize_one(src, out=None, title=None):
    """单文件立即总结，供 --auto 调用。"""
    src = os.path.abspath(src)
    if not os.path.exists(src):
        raise FileNotFoundError(src)
    out = out or os.path.splitext(src)[0] + "_总结.docx"
    stats = chat_core.analyze(src, top_n=20)
    chat_core.build_doc(stats, title or os.path.splitext(os.path.basename(src))[0], out, top_n=20)
    return out, stats
