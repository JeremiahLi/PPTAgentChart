# -*- coding: utf-8 -*-
"""运行统计埋点的回归：**纯标准库，不依赖 python-pptx**。

    python .pi/tests/stats.py

盯四件事（都是"看起来能跑、上线才发现"的那类）：

1. **两段互不覆盖**。analyze 写 inputs、build 写 outputs，可能在不同轮次甚至不同
   进程里发生；后写的把前一段抹掉，扩展就只能读到一半的字段。
2. **取不到就不写，不填 0**。规范里 `app_info` 除 duration_ms 全可选，
   "没有页数"和"0 页"是两件事，凑 0 会让统计失真。
3. **埋点失败不炸构建**。路径不存在、文件打不开都只返回 None，不抛异常。
4. **扩展源码字段齐全**。ts 没法在开发机跑（pi 进程内），只能静态盯住规范 v1.0
   的必填字段名别在改代码时被删掉。
"""
from __future__ import annotations

import json
import re
import shutil
import sys
import tempfile
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
PI_ROOT = REPO / ".pi"
sys.path.insert(0, str(PI_ROOT))

from engine import stats_io  # noqa: E402

_failures: list[str] = []


def _check(name: str, cond: bool, detail: str = "") -> None:
    if cond:
        print(f"  [ ok ] {name}")
    else:
        _failures.append(f"{name}: {detail}")
        print(f"  [FAIL] {name}  {detail}")


def _read_run_io() -> dict:
    return json.loads(stats_io.RUN_IO.read_text(encoding="utf-8"))


def check_run_io(tmp: Path) -> None:
    print("== 1. run-io.json：两段独立写、取不到的字段不填假值 ==")
    stats_io.RUN_IO = tmp / "run-io.json"

    src = tmp / "paper.md"
    src.write_text("一二三四五", encoding="utf-8")
    stats_io.write_inputs([src])

    data = _read_run_io()
    files = (data.get("inputs") or {}).get("files") or []
    _check("inputs 落到 files[0]", len(files) == 1, f"实际 {len(files)} 条")
    _check("字符数按字符计（汉字记 1）", files and files[0].get("chars") == 5,
           f"得到 {files[0].get('chars') if files else None}")
    _check("还没写 outputs 时该段不存在", "outputs" not in data, str(list(data)))
    _check("at 是本地秒级时间戳",
           bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}", data["inputs"]["at"])),
           data["inputs"].get("at"))

    # 打不开的 pptx：path 照记（个数是确定的），pages/chars 不填
    ghost = tmp / "ghost.pptx"
    stats_io.write_outputs([ghost])
    data = _read_run_io()
    _check("outputs 写入不覆盖 inputs", "inputs" in data and data["inputs"]["files"][0]["chars"] == 5,
           str(list(data)))
    ofiles = data["outputs"]["files"]
    _check("打不开的成品不编页数", ofiles and "pages" not in ofiles[0], str(ofiles[0]))
    _check("打不开的成品不编字数", ofiles and "chars" not in ofiles[0], str(ofiles[0]))

    # 目录被删、路径不存在：只返回 None，绝不抛
    ok = True
    try:
        stats_io.write_inputs([tmp / "nope" / "missing.md"])
        stats_io.write_outputs([tmp / "nope" / "missing.pptx"])
        stats_io.count_pptx(tmp / "nope" / "missing.pptx")
    except Exception as e:  # noqa: BLE001
        ok = False
        detail = f"{type(e).__name__}: {e}"
    _check("埋点失败不抛异常", ok, "" if ok else detail)


def check_extension_source() -> None:
    print("== 2. 扩展源码：规范 v1.0 的字段一个不缺 ==")
    ts = (PI_ROOT / "extensions" / "agent-stats-log-collector.ts").read_text(encoding="utf-8")

    required = [
        "schema_version", "log_id", "started_at", "app_id", "app_version",
        "app_type", "user_id", "status", "llm_name", "llm_version", "call_count",
        "input_tokens", "output_tokens", "cached_tokens", "duration_ms",
        "app_info", "task_seq",
    ]
    missing = [k for k in required if k not in ts]
    _check("必填字段齐全", not missing, "缺: " + ", ".join(missing))

    _check("文件名前缀符合规范", 'LOG_PREFIX = "agent-stats-"' in ts)
    _check("落盘目录读平台变量", "LINKAI_STATS_PATH" in ts)
    # 平台注入的是进程内全局变量，只读 env 会在平台上线后静默写错目录。
    _check("变量读取同时认进程内全局变量", "globalThis" in ts)
    # 平台注入的变量名是 LINKAI_USER_NAME，源码里只许出现这一种写法。
    _check("user_id 读平台变量", "LINKAI_USER_NAME" in ts)
    # 作废写法不许回流；拼出来比写死更好——这行本身不该成为"文档里还留着它"的证据。
    _check("没有作废的变量名写法", ("LINKAI_USER" + "NAME") not in ts)
    _check("schema_version 是字符串常量", 'SCHEMA_VERSION = "1.0"' in ts)

    # 坑位守卫：pi 的 usage.input 已经减掉 cacheRead，再扣一次就会把输入报少。
    _check("没有对 input 二次扣缓存", not re.search(r"input\s*-\s*cache", ts),
           "出现了 input - cacheRead 之类的写法")


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="pi-stats-"))
    try:
        check_run_io(tmp)
        check_extension_source()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if _failures:
        print(f"[FAIL] {len(_failures)} 项不符合")
        return 1
    print("[PASS] 统计埋点无回归 —— 两段不互相覆盖、不填假值、字段齐全")
    return 0


if __name__ == "__main__":
    sys.exit(main())
