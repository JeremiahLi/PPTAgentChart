# -*- coding: utf-8 -*-
"""运行统计埋点：把「输入规模 / 输出成品」写成扩展可读的 run-io.json。

为什么要有这一层：`.pi/extensions/agent-stats-log-collector.ts` 跑在 pi 进程里，看不到
只有 python-pptx 才知道的页数与字数；扩展自己解 zip 就是第二套口径，迟早与渲染
结果漂移。所以数据在产生它的地方采集——

    analyze 知道输入文件（字符数取预处理后的正文）
    build   知道成品（页数、正文总字符数）

扩展只负责按本轮时间窗取用，不重复计算。

文件：`.pi/work/run-io.json`

    {
      "inputs":  {"at": "2026-12-02T13:52:09", "files": [{"path": ..., "chars": 24800}]},
      "outputs": {"at": "2026-12-02T13:55:30", "files": [{"path": ..., "pages": 12, "chars": 3400}]}
    }

两段**独立写**：analyze 只动 inputs、build 只动 outputs——它们可能在不同轮次、
甚至不同进程里发生，互相覆盖会让后一段把前一段抹掉。

取值口径（与上报规范一致）：
- 取不到的字段**不写**，不填 0（"没有文件"和"文件 0 字"是两件事）。
- 统计失败一律静默：埋点不能拖垮构建，宁可少一条统计。
"""
from __future__ import annotations

import json
import os
from datetime import datetime
from pathlib import Path

from .paths import REPO_ROOT, WORK_DIR

RUN_IO = WORK_DIR / "run-io.json"


def _now() -> str:
    """本地时间，秒级。与扩展比较时按本地时区解析（两侧同一台机器）。"""
    return datetime.now().strftime("%Y-%m-%dT%H:%M:%S")


def _rel(p) -> str:
    """相对仓库根的 posix 路径（与 state.json 同口径），换机器也能读。"""
    try:
        return Path(p).resolve().relative_to(REPO_ROOT).as_posix()
    except Exception:
        return str(p)


def _load() -> dict:
    try:
        data = json.loads(RUN_IO.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save(data: dict) -> None:
    """先写临时文件再替换：扩展可能正好在这一刻读，别让它读到半个 JSON。"""
    RUN_IO.parent.mkdir(parents=True, exist_ok=True)
    tmp = RUN_IO.with_name(RUN_IO.name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, RUN_IO)


def _text_chars(path) -> int | None:
    """按字符数算（汉字记 1），读不了就返回 None——不猜。"""
    try:
        return len(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return None


def _walk_chars(shape) -> int:
    """一个形状里的可读字符数：文本框 + 表格单元格 + 组合形状（递归）。"""
    n = 0
    try:
        if getattr(shape, "has_text_frame", False):
            n += len(shape.text_frame.text)
    except Exception:
        pass
    try:
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    n += len(cell.text)
    except Exception:
        pass
    if hasattr(shape, "shapes"):  # 组合形状：子形状里的字也算成品的一部分
        for sub in shape.shapes:
            n += _walk_chars(sub)
    return n


def count_pptx(path) -> dict | None:
    """成品的页数与正文总字符数；打不开就返回 None（不填假值）。

    **pptx 在函数内导入**：`analyze` 只写 inputs，不该为"画图"付约 1.2s 的
    启动成本（与本仓库 matplotlib 懒加载同一条规矩）。
    """
    try:
        from pptx import Presentation

        prs = Presentation(str(path))
        chars = sum(_walk_chars(s) for slide in prs.slides for s in slide.shapes)
        return {"pages": len(prs.slides), "chars": chars}
    except Exception:
        return None


def _update(section: str, files: list[dict]) -> None:
    try:
        data = _load()
        data[section] = {"at": _now(), "files": files}
        _save(data)
    except Exception:
        pass  # 统计失败绝不能拖垮构建


def write_inputs(paths, text_from=None) -> None:
    """记录输入资料。`paths` 是用户给的文件，`text_from` 是读字符数的那份正文。

    .docx 会先被预处理成 `.pi/work/input.md`（去修订、抽图后的正文），
    所以字符数要取 `text_from`，而 `path` 仍记用户实际提供的文件。
    """
    files = []
    for p in paths:
        item = {"path": _rel(p)}
        n = _text_chars(text_from if text_from is not None else p)
        if n is not None:
            item["chars"] = n
        files.append(item)
    _update("inputs", files)


def write_outputs(paths) -> None:
    """记录成品。只有整份渲染出来的 pptx 才算（`--only` 只看版式，不算交付）。"""
    files = []
    for p in paths:
        item = {"path": _rel(p)}
        info = count_pptx(p) if str(p).lower().endswith(".pptx") else None
        if info:
            item.update(info)
        files.append(item)
    _update("outputs", files)
