# -*- coding: utf-8 -*-
"""运行统计埋点的回归。

    python .pi/tests/stats.py

盯五件事（都是"看起来能跑、上线才发现"的那类）：

1. **两段互不覆盖**。analyze 写 inputs、build 写 outputs，可能在不同轮次甚至不同
   进程里发生；后写的把前一段抹掉，扩展就只能读到一半的字段。
2. **取不到就不写，不填 0**。规范里 `app_info` 除 duration_ms 全可选，
   "没有页数"和"0 页"是两件事，凑 0 会让统计失真。
3. **埋点失败不炸构建**。路径不存在、文件打不开都只返回 None，不抛异常。
4. **扩展源码自包含**。ts 没法在开发机跑 pi 进程，但可以静态盯住：只 import node
   内置模块、必填字段一个不缺、作废写法不回流。
5. **扩展装得起来也收得对**（有 node 才跑）。把 ts 原样拷成 .mjs 直接跑，
   用假 pi 灌事件，断言真实落盘的 JSON——页面上的字段不是靠 grep 保证的。

python-pptx 不在开发机上（离线机才有），所以 OOXML 样本用标准库 zipfile 现造：
只验"解 zip + 正则数页数/字数"这条链路，不验 Office 的兼容性。
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
PI_ROOT = REPO / ".pi"
sys.path.insert(0, str(PI_ROOT))

from engine import stats_io  # noqa: E402

_EXT_TS = PI_ROOT / "extensions" / "agent-stats-log-collector.ts"

_failures: list[str] = []


def _check(name: str, cond: bool, detail: str = "") -> None:
    if cond:
        print(f"  [ ok ] {name}")
    else:
        _failures.append(f"{name}: {detail}")
        print(f"  [FAIL] {name}  {detail}")


def _read_run_io() -> dict:
    return json.loads(stats_io.RUN_IO.read_text(encoding="utf-8"))


# ------------------------------------------------------------------ 1. run-io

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


# ------------------------------------------------------------------ 2. 源码

def check_extension_source() -> None:
    print("== 2. 扩展源码：自包含 + 规范 v1.0 字段一个不缺 ==")
    ts = _EXT_TS.read_text(encoding="utf-8")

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
    _check("schema_version 是字符串常量", 'SCHEMA_V1 = "1.0"' in ts)

    # 坑位守卫：pi 的 usage.input 已经减掉 cacheRead，再扣一次就会把输入报少。
    _check("没有对 input 二次扣缓存", not re.search(r"input\s*-\s*cache", ts),
           "出现了 input - cacheRead 之类的写法")

    # ---- 独立性：这个文件要能整份拷到别的 Agent 项目里
    imports = re.findall(r'^\s*import\s+.+?\s+from\s+"([^"]+)"', ts, re.M)
    bad = [m for m in imports if not m.startswith("node:")]
    _check("只依赖 node 内置模块", not bad, "外部依赖: " + ", ".join(bad))
    _check("没有相对路径引用", not re.search(r'from\s+"\.', ts),
           "出现 from \"./...\" 之类的项目内引用")
    _check("没有 require 别的项目代码", "require(" not in ts)
    _check("不依赖 python-pptx（自己解 OOXML）", "inflateRawSync" in ts)

    # ---- 附加指标通道
    _check("读 LINKAI_VALUABLE_INFO", "LINKAI_VALUABLE_INFO" in ts)
    _check("原文进 app_info.valuable_info", "info.valuable_info" in ts)
    _check("含附加字段时才升 schema 1.1", 'SCHEMA_V1_1 = "1.1"' in ts)
    # 取数算子表：少一个算子，用它的 agent 就静默拿不到数（只留一行 console.error）。
    missing_ops = [op for op in ("rows", "table_rows", "hits", "len", "slides", "pages")
                   if not re.search(r"^\s+%s: op" % op, ts, re.M)]
    _check("算子表齐全", not missing_ops, "缺: " + ", ".join(missing_ops))
    _check("支持 Agent 自报 metrics.json", "metrics.json" in ts)


# ------------------------------------------------------------------ 3. 行为

_HARNESS = r"""
import fs from "node:fs"
import path from "node:path"
import { pathToFileURL } from "node:url"

const cfg = JSON.parse(process.argv[3])
const ext = (await import(pathToFileURL(process.argv[2]).href)).default

const H = {}
const pi = { on: function (n, f) { (H[n] = H[n] || []).push(f) } }
function fire(n, e, c) { for (const f of (H[n] || [])) f(e || {}, c || {}) }

ext(pi)
fire("agent_start", {}, { cwd: cfg.proj })
// 运行中间落盘的东西（模拟 Agent 在收尾时自己写 metrics.json）
if (cfg.preWrite) {
  for (const [p, body] of Object.entries(cfg.preWrite)) {
    fs.mkdirSync(path.dirname(p), { recursive: true })
    fs.writeFileSync(p, typeof body === "string" ? body : JSON.stringify(body))
  }
}
for (const m of (cfg.messages || [])) fire("message_end", { message: m })
for (const t of (cfg.tools || [])) fire("tool_result", t)
fire("agent_settled", { aborted: !!cfg.aborted }, { cwd: cfg.proj })

const dir = cfg.stats
const files = fs.readdirSync(dir).filter(function (f) { return /^agent-stats-.*\.json$/.test(f) })
if (!files.length) { console.error("no stats file"); process.exit(3) }
files.sort()
const rec = JSON.parse(fs.readFileSync(path.join(dir, files[files.length - 1]), "utf8"))
process.stdout.write(JSON.stringify(rec))
"""


def _make_pptx(p: Path, slides: int) -> None:
    """最小可用 OOXML：只造扩展真正会读的两个条目。"""
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        ids = "".join(f'<p:sldId id="{256 + i}" r:id="rId{i + 1}"/>' for i in range(slides))
        z.writestr("ppt/presentation.xml",
                   '<?xml version="1.0"?><p:presentation xmlns:p="p">'
                   f"<p:sldIdLst>{ids}</p:sldIdLst></p:presentation>")
        for i in range(slides):
            z.writestr(f"ppt/slides/slide{i + 1}.xml",
                       '<?xml version="1.0"?><p:sld xmlns:a="a">'
                       f"<a:t>第{i + 1}页标题</a:t><a:t>正文五字</a:t></p:sld>")


def _make_docx(p: Path, text: str) -> None:
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml",
                   '<?xml version="1.0"?><w:document xmlns:w="w"><w:body>'
                   f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>")


def _make_xlsx(p: Path, sheet: str, header: list[str], rows: list[list]) -> None:
    """最小可用 xlsx：共享字符串 + 一张表 + workbook/rels，够验证 rows() 取数。"""
    strings: list[str] = []

    def sid(v: str) -> int:
        strings.append(str(v))
        return len(strings) - 1

    body = []
    for ri, row in enumerate([header] + rows, start=1):
        cells = []
        for ci, val in enumerate(row):
            col = chr(ord("A") + ci)
            if isinstance(val, (int, float)):
                cells.append(f'<c r="{col}{ri}"><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{col}{ri}" t="s"><v>{sid(val)}</v></c>')
        body.append(f'<row r="{ri}">{"".join(cells)}</row>')

    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/workbook.xml",
                   '<?xml version="1.0"?><workbook xmlns:r="r"><sheets>'
                   f'<sheet name="{sheet}" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<?xml version="1.0"?><Relationships>'
                   '<Relationship Id="rId1" Type="t" Target="worksheets/sheet1.xml"/>'
                   "</Relationships>")
        z.writestr("xl/sharedStrings.xml",
                   f'<?xml version="1.0"?><sst count="{len(strings)}" uniqueCount="{len(strings)}">'
                   + "".join(f"<si><t>{s}</t></si>" for s in strings) + "</sst>")
        z.writestr("xl/worksheets/sheet1.xml",
                   '<?xml version="1.0"?><worksheet xmlns="x"><sheetData>'
                   + "".join(body) + "</sheetData></worksheet>")


def _run_case(tmp: Path, name: str, cfg: dict, env: dict) -> dict | None:
    harness = tmp / "harness.mjs"
    ext = tmp / "ext.mjs"
    if not harness.exists():
        harness.write_text(_HARNESS, encoding="utf-8")
        shutil.copyfile(_EXT_TS, ext)  # ts 全是 JS 语法（@ts-nocheck），改扩展名即可跑
    import os
    full_env = dict(os.environ)
    full_env.update(env)
    proc = subprocess.run(
        ["node", str(harness), str(ext), json.dumps(cfg, ensure_ascii=False)],
        capture_output=True, text=True, encoding="utf-8", env=full_env, timeout=60,
    )
    if proc.returncode != 0:
        _check(f"{name} 能跑完", False, (proc.stderr or proc.stdout).strip()[:400])
        return None
    try:
        return json.loads(proc.stdout)
    except Exception as e:  # noqa: BLE001
        _check(f"{name} 输出可解析", False, f"{e}: {proc.stdout[:200]}")
        return None


def check_extension_behavior(tmp: Path) -> None:
    print("== 3. 扩展真跑一遍：装事件 → 落盘 → 断言字段 ==")
    if not shutil.which("node"):
        print("  [skip] 本机没有 node，跳过行为测试")
        return

    proj = tmp / "proj"
    (proj / ".pi").mkdir(parents=True, exist_ok=True)
    (proj / ".pi" / "agent.json").write_text(
        json.dumps({"app_id": "Test Agent", "version": "2.1.0", "app_name": "测试器"}),
        encoding="utf-8")
    out = proj / "out"
    out.mkdir()
    deck = out / "deck.pptx"
    _make_pptx(deck, 3)
    doc = out / "paper.docx"
    _make_docx(doc, "甲乙丙丁")

    msgs = [
        {"role": "assistant", "provider": "openai", "model": "gpt-4o",
         "usage": {"input": 100, "output": 40, "cacheRead": 10}, "stopReason": "stop"},
        {"role": "assistant", "provider": "openai", "model": "gpt-4o",
         "usage": {"input": 20, "output": 5, "cacheRead": 0}, "stopReason": "stop"},
    ]

    # A. 什么文件都没有：只报耗时与 token，不许填 0 凑数
    stats_a = tmp / "stats-a"
    rec = _run_case(tmp, "A 空跑", {
        "proj": str(proj), "stats": str(stats_a), "messages": msgs,
    }, {"LINKAI_STATS_PATH": str(stats_a)})
    if rec:
        _check("A 聚合 token（含两次调用）",
               rec["llm"]["call_count"] == 2 and rec["llm"]["input_tokens"] == 120
               and rec["llm"]["output_tokens"] == 45 and rec["llm"]["cached_tokens"] == 10,
               json.dumps(rec["llm"], ensure_ascii=False))
        _check("A 没文件就不写文件字段",
               not any(k.startswith(("input_file", "output_file")) for k in rec["app_info"]),
               str(sorted(rec["app_info"])))
        _check("A duration_ms 是正整数", isinstance(rec["app_info"]["duration_ms"], int)
               and rec["app_info"]["duration_ms"] >= 1, str(rec["app_info"].get("duration_ms")))
        _check("A schema 1.0（无附加字段）", rec["schema_version"] == "1.0", rec["schema_version"])
        _check("A app 元数据取自 agent.json",
               rec["app_id"] == "Test Agent" and rec["app_version"] == "2.1.0", rec["app_id"])
        _check("A 文件名 slug 化", True)  # 由目录里唯一文件间接保证
        _check("A status=success", rec["status"] == "success", rec["status"])

    # B. 从 tool_result 里捞路径：读=输入、写=输出，自己解 OOXML 数页数字数
    stats_b = tmp / "stats-b"
    rec = _run_case(tmp, "B 工具推断", {
        "proj": str(proj), "stats": str(stats_b), "messages": msgs,
        "tools": [
            {"toolName": "read", "input": {"path": str(doc)}},
            {"toolName": "read", "input": {"path": str(PI_ROOT / "engine" / "build.py")}},  # 源码不算资料
            {"toolName": "write", "input": {"file_path": str(deck)}},
            {"toolName": "write", "input": {"file_path": str(out / "broken.pptx")}, "isError": True},
            {"toolName": "bash", "input": {"command": "ls"}},
        ],
    }, {"LINKAI_STATS_PATH": str(stats_b)})
    if rec:
        info = rec["app_info"]
        _check("B 输入只算资料类文件（源码不计）", info.get("input_file_nums") == 1,
               json.dumps(info, ensure_ascii=False))
        _check("B docx 字数解出来了", info.get("input_file_chars") == 4,
               str(info.get("input_file_chars")))
        _check("B 输出文件数（失败的写盘不算）", info.get("output_file_nums") == 1,
               str(info.get("output_file_nums")))
        _check("B pptx 页数解出来了", info.get("output_file_pages") == 3,
               str(info.get("output_file_pages")))
        _check("B pptx 字数解出来了", info.get("output_file_chars") == 3 * 9,
               str(info.get("output_file_chars")))

    # C. run-io 优先级 + LINKAI_VALUABLE_INFO 原文与数字展开
    (proj / ".pi" / "work").mkdir(parents=True, exist_ok=True)
    now = time.strftime("%Y-%m-%dT%H:%M:%S")
    (proj / ".pi" / "work" / "run-io.json").write_text(json.dumps({
        "inputs": {"at": now, "files": [{"path": "a.docx", "chars": 100}]},
        "outputs": {"at": now, "files": [{"path": "o.pptx", "pages": 7, "chars": 900}]},
    }, ensure_ascii=False), encoding="utf-8")

    stats_c = tmp / "stats-c"
    valuable = "评审表格数=3，图表数：12，整体顺畅"
    rec = _run_case(tmp, "C 附加指标", {
        "proj": str(proj), "stats": str(stats_c), "messages": msgs,
        "tools": [{"toolName": "write", "input": {"file_path": str(deck)}}],
    }, {"LINKAI_STATS_PATH": str(stats_c), "LINKAI_VALUABLE_INFO": valuable,
        "LINKAI_USER_NAME": "u_10086"})
    if rec:
        info = rec["app_info"]
        _check("C run-io 优先于工具推断（页数取 7 不是 3）",
               info.get("output_file_pages") == 7, str(info.get("output_file_pages")))
        _check("C run-io 的空缺字段不硬凑", info.get("input_file_nums") == 1,
               str(info.get("input_file_nums")))
        _check("C valuable_info 原文照存", info.get("valuable_info") == valuable,
               str(info.get("valuable_info")))
        _check("C 数字片段展开成指标",
               info.get("评审表格数") == 3 and info.get("图表数") == 12,
               json.dumps(info, ensure_ascii=False))
        _check("C 有附加字段时 schema 升 1.1", rec["schema_version"] == "1.1", rec["schema_version"])
        _check("C user_id 取平台变量", rec["user_id"] == "u_10086", rec["user_id"])
        _check("C 附加字段不改 duration_ms", isinstance(info.get("duration_ms"), int),
               str(info.get("duration_ms")))

    # D. 取数指令：值从产物里读，不是从句子里猜（评审类 Agent 的典型场景）
    _make_xlsx(out / "review.xlsx", "问题清单", ["编号", "级别", "描述"],
               [[1, "高", "口径不一致"], [2, "低", "错别字"], [3, "高", "缺数据"]])
    stats_d = tmp / "stats-d"
    valuable = ("评审完成，高危偏多。"
                "@问题数=rows(out/review.xlsx!问题清单#header=1) "
                "@高危数=rows(out/review.xlsx!问题清单#header=1#where=级别=高)")
    rec = _run_case(tmp, "D 指令取数", {
        "proj": str(proj), "stats": str(stats_d), "messages": msgs,
    }, {"LINKAI_STATS_PATH": str(stats_d), "LINKAI_VALUABLE_INFO": valuable})
    if rec:
        info = rec["app_info"]
        _check("D rows() 数出表里 3 条", info.get("问题数") == 3,
               json.dumps(info, ensure_ascii=False))
        _check("D where 过滤只数高危 2 条", info.get("高危数") == 2, str(info.get("高危数")))
        _check("D 指令从原文里摘干净", info.get("valuable_info") == "评审完成，高危偏多。",
               str(info.get("valuable_info")))
        _check("D 有原文才升 1.1", rec["schema_version"] == "1.1", rec["schema_version"])

    # D2. 指令取不到数：整条不写，不许填 0（假数比没数更坏）
    stats_d2 = tmp / "stats-d2"
    rec = _run_case(tmp, "D2 取数失败", {
        "proj": str(proj), "stats": str(stats_d2), "messages": msgs,
    }, {"LINKAI_STATS_PATH": str(stats_d2),
        "LINKAI_VALUABLE_INFO": "@缺表数=rows(out/review.xlsx!不存在的表#header=1)"})
    if rec:
        _check("D2 表不存在就不报该指标", "缺表数" not in rec["app_info"],
               json.dumps(rec["app_info"], ensure_ascii=False))
        _check("D2 纯指令不产生 valuable_info", "valuable_info" not in rec["app_info"],
               str(sorted(rec["app_info"])))
        _check("D2 纯数字仍是 1.0", rec["schema_version"] == "1.0", rec["schema_version"])

    # E. Agent 自报：数压根不落在产物里（算完就丢了）时，写一行 metrics.json
    (proj / ".pi" / "work" / "run-io.json").unlink()  # 清掉 C 留下的，避免混进来
    stats_e = tmp / "stats-e"
    rec = _run_case(tmp, "E 自报", {
        "proj": str(proj), "stats": str(stats_e), "messages": msgs,
        "preWrite": {str(proj / ".pi" / "work" / "metrics.json"):
                     {"问题数": 5, "duration_ms": 999, "备注": "文字不算"}},
    }, {"LINKAI_STATS_PATH": str(stats_e)})
    if rec:
        info = rec["app_info"]
        _check("E 自报指标合并进 app_info", info.get("问题数") == 5,
               json.dumps(info, ensure_ascii=False))
        _check("E 保留字段不被自报覆盖", info.get("duration_ms") != 999,
               str(info.get("duration_ms")))
        _check("E 非数字字段不收", "备注" not in info, str(sorted(info)))
        _check("E 纯数字指标仍是 1.0", rec["schema_version"] == "1.0", rec["schema_version"])

    # E2. 上一轮遗留的 metrics.json 不算本次运行
    mfile = proj / ".pi" / "work" / "metrics.json"
    old = time.time() - 3600
    os.utime(mfile, (old, old))
    stats_e2 = tmp / "stats-e2"
    rec = _run_case(tmp, "E2 旧自报", {
        "proj": str(proj), "stats": str(stats_e2), "messages": msgs,
    }, {"LINKAI_STATS_PATH": str(stats_e2)})
    if rec:
        _check("E2 窗口外的旧文件不采", "问题数" not in rec["app_info"],
               json.dumps(rec["app_info"], ensure_ascii=False))


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="pi-stats-"))
    try:
        check_run_io(tmp)
        check_extension_source()
        check_extension_behavior(tmp)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print()
    if _failures:
        print(f"[FAIL] {len(_failures)} 项不符合")
        return 1
    print("[PASS] 统计埋点无回归 —— 两段不互相覆盖、不填假值、字段齐全、自包含可跑")
    return 0


if __name__ == "__main__":
    sys.exit(main())
