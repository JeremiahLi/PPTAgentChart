# -*- coding: utf-8 -*-
"""把质检报告收成「文件 + 第几项 + 字段」。给回炉用，不带 stats。"""
from __future__ import annotations


def _locate(origin: list[str], slide) -> tuple[str | None, int | None]:
    if not isinstance(slide, int) or not (1 <= slide <= len(origin)):
        return None, None
    label = origin[slide - 1]
    mark = " 第 "
    if mark in label and label.endswith("项"):
        file, _, rest = label.partition(mark)
        try:
            return file, int(rest[:-1])
        except ValueError:
            return file, None
    return label, 1


def compact_issues(report: dict, origin: list[str] | None = None,
                   message_limit: int = 160) -> list[dict]:
    """errors 在前，warnings 在后。message 截断，避免整段说明再进上下文。"""
    origin = origin or []
    items = []
    for level, key in (("error", "errors"), ("warning", "warnings")):
        for it in report.get(key) or []:
            file, item = _locate(origin, it.get("slide"))
            message = (it.get("message") or "").replace("\n", " ")
            if len(message) > message_limit:
                message = message[:message_limit].rstrip() + "…"
            items.append({
                "level": level,
                "file": file,
                "item": item,
                "slide": it.get("slide"),
                "type": it.get("type"),
                "field": it.get("field"),
                "message": message,
            })
    return items


def format_issues(items: list[dict]) -> str:
    lines = []
    for it in items:
        loc = it.get("file") or "-"
        if it.get("item"):
            loc += f"#{it['item']}"
        lines.append(
            f"{it['level']}\t{loc}\tslide {it.get('slide')}\t{it.get('field')}\t{it.get('message')}"
        )
    return "\n".join(lines)
