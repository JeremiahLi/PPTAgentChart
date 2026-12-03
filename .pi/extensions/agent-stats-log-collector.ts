// @ts-nocheck
// Agent 运行统计上报 —— 自包含单文件扩展，可直接拷到任意 pi agent 项目
// 字段契约：.pi/docs/spec/pptagentchart-stats-reporting-guide-v1.0.md（v1.0）
// 实现说明：.pi/docs/stats-reporting.md
//
// 独立性：只 import node 内置模块，不 import 本仓库任何代码，不依赖 python-pptx。
// 用法：把本文件放到 <项目>/.pi/extensions/ 下即可，项目侧唯一需要的是 .pi/agent.json。
//
// 默认采集（每次运行一条，失败也报）：
//   耗时 duration_ms · 三项 token · 输入/输出文件数·页数·字数
//
// 文件指标两层来源（谁准用谁）：
//   1) <项目根>/.pi/work/run-io.json —— 生成方自己算好的页数/字数（本仓库走这条，最准）
//   2) pi 的 tool_result 事件 —— 没人写 run-io 时，从工具入参里捞路径自己量
// 第 2 层是启发式：只认文档类扩展名、只认 read/write/edit 这类工具、跳过工程内部目录。
//
// 附加指标：LINKAI_VALUABLE_INFO（进程内变量，自然语言）
//   自然语言照存进 app_info.valuable_info；要数字就在里面嵌取数指令：
//     "@问题数=rows(out/review.xlsx!问题清单#header=1)"
//   算子封闭（rows / table_rows / hits / len / slides / pages），必须给全
//   文件+位置+口径。脚本不猜语义——"发现了多少问题"不会自己变成数字。
//   算不出或不便落在产物里的，写 <项目根>/.pi/work/metrics.json 自报。
//   schema 版本是条件式的：只有原文（字符串字段）才升 "1.1"，纯数字指标仍是 "1.0"。
//
// 三条不能破的口径（源自规范硬规则）：
//   · 终点是 agent_settled，不是"产出文件之后"——失败/超时/被打断才收得到
//   · agent_start 有 `if (run) return` 守卫，重试沿用同一个 run
//   · 取不到的字段不写，不填 0 凑数；落盘整段 try/catch，失败只 console.error

import crypto from "node:crypto"
import fs from "node:fs"
import os from "node:os"
import path from "node:path"
import zlib from "node:zlib"

var SCHEMA_V1 = "1.0"
var SCHEMA_V1_1 = "1.1" // 含 valuable_info / 自定义指标时
var LOG_PREFIX = "agent-stats-"

// ---------------------------------------------------------------- 可调上限
// 全是"防止一段异常输入把上报变成性能事故"的护栏，不是业务参数。

var MAX_VALUABLE_CHARS = 2000 // 自然语言原文截断长度
var MAX_EXTRA_METRICS = 20 // 最多展开多少个附加指标
var MAX_MEASURE_FILES = 100 // 超过这个数就只报个数、不报字数（避免半截求和）
var MAX_MEASURE_BYTES = 80 * 1024 * 1024 // 单文件超过就不读，只记个数
var MAX_INFLATE_BYTES = 64 * 1024 * 1024 // 单个 zip 条目解压上限

// ---------------------------------------------------------------- 注入变量

// 平台注入的口径是**进程内全局变量**，启动器也可能落到环境变量：
// 两边都读，缺一处就静默退回兜底路径（历史上 stats 只读 env，平台一改成全局变量就写错目录）。
function linkaiVar(name) {
  try {
    if (typeof globalThis !== "undefined" && globalThis && typeof globalThis[name] === "string" && globalThis[name].trim()) {
      return globalThis[name].trim()
    }
  } catch (e) {}
  try {
    if (typeof global !== "undefined" && global && typeof global[name] === "string" && global[name].trim()) {
      return global[name].trim()
    }
  } catch (e) {}
  try {
    if (process.env && typeof process.env[name] === "string" && process.env[name].trim()) {
      return String(process.env[name]).trim()
    }
  } catch (e) {}
  return ""
}

// ---------------------------------------------------------------- 纯函数

function pad(n, w) {
  var s = String(n)
  while (s.length < w) s = "0" + s
  return s
}

// 北京时间：显式 +8，不依赖本机时区（离线机常是 UTC）。
// 规范要求 started_at 统一显示为北京时间；文件名用同一时刻，三个时间标识指向一处。
function bj(d) {
  var t = new Date(d.getTime() + 8 * 3600 * 1000)
  var y = t.getUTCFullYear()
  var mo = pad(t.getUTCMonth() + 1, 2)
  var da = pad(t.getUTCDate(), 2)
  var hh = pad(t.getUTCHours(), 2)
  var mi = pad(t.getUTCMinutes(), 2)
  var ss = pad(t.getUTCSeconds(), 2)
  return {
    stamp: y + "-" + mo + "-" + da + " " + hh + ":" + mi + ":" + ss,
    file: "" + y + mo + da + "-" + hh + "-" + mi + "-" + ss + "-" + pad(t.getUTCMilliseconds(), 3),
  }
}

// UUIDv7：48 位毫秒时间戳 + 随机，时间有序（入库索引局部性好）。
// 自己拼比赌运行时支持 v7 更稳；拿不到也不影响接入。
function uuidv7() {
  var b = crypto.randomBytes(16)
  b.writeUIntBE(Date.now(), 0, 6)
  b[6] = (b[6] & 0x0f) | 0x70 // version 7
  b[8] = (b[8] & 0x3f) | 0x80 // variant 10
  var h = b.toString("hex")
  return h.slice(0, 8) + "-" + h.slice(8, 12) + "-" + h.slice(12, 16) + "-" +
         h.slice(16, 20) + "-" + h.slice(20)
}

// 文件名里的 app_id 只留 [a-z0-9-]；字段值仍写原值。
function slug(s) {
  return String(s || "").toLowerCase().replace(/[^a-z0-9-]+/g, "-").replace(/^-+|-+$/g, "") || "agent"
}

function errText(e) {
  try {
    return String((e && e.message) || e)
  } catch (_) {
    return "unknown error"
  }
}

function readJson(file) {
  try {
    return JSON.parse(fs.readFileSync(file, "utf8"))
  } catch (e) {
    return {}
  }
}

// ---------------------------------------------------------------- 项目根与标识

var SELF_DIR = (function () {
  try {
    if (typeof __dirname === "string" && __dirname) return __dirname
  } catch (e) {}
  return ""
})()

function isDir(p) {
  try {
    return fs.statSync(p).isDirectory()
  } catch (e) {
    return false
  }
}

// 项目根：从扩展目录逐级上溯，第一个「自身含 .pi 子目录」的目录即为项目根。
// 必须跳过用户主目录——主目录下的 .pi 是 pi 的全局安装目录，不是项目；
// 不跳过的话，从任意深层 cwd 上溯都会误命中 ~/.pi。
// 上溯 8 层仍无命中（脚本被放在别处跑）就退回进程 cwd。
function projectRoot(cwd) {
  var home = ""
  try {
    home = path.resolve(os.homedir())
  } catch (e) {}
  var starts = []
  if (SELF_DIR) starts.push(SELF_DIR)
  if (cwd) starts.push(cwd)
  starts.push(process.cwd())
  for (var i = 0; i < starts.length; i++) {
    var dir = path.resolve(starts[i])
    for (var depth = 0; depth < 8; depth++) {
      if (path.basename(dir) === ".pi") {
        var parent = path.dirname(dir)
        if (parent && parent !== dir) return parent
        break
      }
      if (dir !== home && isDir(path.join(dir, ".pi"))) return dir
      var up = path.dirname(dir)
      if (!up || up === dir) break
      dir = up
    }
  }
  return cwd ? path.resolve(cwd) : process.cwd()
}

// app_id / app_version / app_name：首选 <项目根>/.pi/agent.json，次选平台注入的变量。
// agent.json 里的键叫 version（不是 app_version），两种都认。
function appMeta(root) {
  var out = {}
  try {
    var j = JSON.parse(fs.readFileSync(path.join(root, ".pi", "agent.json"), "utf8"))
    out = { id: j.app_id, version: j.app_version || j.version, name: j.app_name }
  } catch (e) {}
  out.id = out.id || linkaiVar("LINKAI_APP_ID") || "unknown"
  out.version = out.version || linkaiVar("LINKAI_APP_VERSION") || "0.0.0"
  out.name = out.name || linkaiVar("LINKAI_APP_NAME") || out.id
  return { app_id: String(out.id), app_version: String(out.version), app_name: String(out.name) }
}

function userId() {
  // 平台注入的用户名变量（唯一写法，不许再造变体）；缺了退回 OS 用户名——
  // 必填字段，取不到也不能跳过整条上报。
  var injected = linkaiVar("LINKAI_USER_NAME")
  if (injected) return injected
  try {
    return os.userInfo().username || "unknown"
  } catch (e) {
    return "unknown"
  }
}

// 落盘目录每次现算，不缓存：本地打桩（linkai-locals.ts）的注入可能晚于本模块求值，
// 在模块顶层把兜底路径冻成常量，之后注入也不生效。
function statsDir(root) {
  return linkaiVar("LINKAI_STATS_PATH")
    || linkaiVar("LINKAI_STATS_ROOT_PATH")
    || path.join(root, ".pi", "work", "_linkai", "stats")
}

// ---------------------------------------------------------------- run-io（第一层来源）

// run-io 的 at 是本地时间（Python datetime.now()），按本地解析才和本轮起点可比。
// 文档要求 started_at ≤ at ≤ now；at 是秒级截断，留 2s 下界容差，
// 否则"build 与 agent_start 同一秒"会被误判成上一轮。上界留 5s 兜时钟偏差。
function freshSection(sec, sinceMs, nowMs) {
  if (!sec || !sec.at || !Array.isArray(sec.files) || !sec.files.length) return null
  var t = Date.parse(String(sec.at).replace(" ", "T"))
  if (!isFinite(t)) return null
  return t >= sinceMs - 2000 && t <= nowMs + 5000 ? sec : null
}

// ---------------------------------------------------------------- 文件度量（零依赖）

// OOXML 是 zip：自己解，不为几页几字把 python-pptx / office 库拖进来。
// 只读中央目录，用中央目录里记录的压缩后长度切数据（本地头可能带 data descriptor，不可靠）。
function readZipIndex(buf) {
  var eocd = -1
  var min = Math.max(0, buf.length - 22 - 65535)
  for (var i = buf.length - 22; i >= min; i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i
      break
    }
  }
  if (eocd < 0) return null
  var count = buf.readUInt16LE(eocd + 10)
  var cdOff = buf.readUInt32LE(eocd + 16)
  if (cdOff === 0xffffffff) return null // zip64：OOXML 到不了这个量级，不处理
  var idx = {}
  var p = cdOff
  for (var k = 0; k < count; k++) {
    if (p + 46 > buf.length || buf.readUInt32LE(p) !== 0x02014b50) break
    var method = buf.readUInt16LE(p + 10)
    var csize = buf.readUInt32LE(p + 20)
    var usize = buf.readUInt32LE(p + 24)
    var nlen = buf.readUInt16LE(p + 28)
    var elen = buf.readUInt16LE(p + 30)
    var clen = buf.readUInt16LE(p + 32)
    var lho = buf.readUInt32LE(p + 42)
    var name = buf.toString("utf8", p + 46, p + 46 + nlen)
    idx[name] = { off: lho, csize: csize, usize: usize, method: method }
    p += 46 + nlen + elen + clen
  }
  return idx
}

function unzipEntry(buf, ent) {
  if (!ent || !ent.usize || ent.usize > MAX_INFLATE_BYTES) return null
  var p = ent.off
  if (p + 30 > buf.length || buf.readUInt32LE(p) !== 0x04034b50) return null
  var start = p + 30 + buf.readUInt16LE(p + 26) + buf.readUInt16LE(p + 28)
  var data = buf.subarray(start, start + ent.csize)
  if (ent.method === 0) return data
  if (ent.method === 8) {
    try {
      return zlib.inflateRawSync(data)
    } catch (e) {
      return null
    }
  }
  return null
}

function xmlText(s) {
  return String(s)
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&")
}

// 数标签之间正文的字符数（汉字记 1，与 python 侧 len() 同口径）。
function countRuns(text, re) {
  var n = 0
  var m
  re.lastIndex = 0
  while ((m = re.exec(text))) n += xmlText(m[1]).length
  return n
}

function zipText(buf, name) {
  var idx = readZipIndex(buf)
  if (!idx) return ""
  var raw = unzipEntry(buf, idx[name])
  return raw ? raw.toString("utf8") : ""
}

// .pptx：页数取 presentation.xml 里的 <p:sldId>，字数取各 slide 的 <a:t>。
function pptxPages(buf) {
  var idx = readZipIndex(buf)
  if (!idx) return null
  var pres = unzipEntry(buf, idx["ppt/presentation.xml"])
  if (!pres) return null
  var n = (pres.toString("utf8").match(/<p:sldId\b/g) || []).length
  return n > 0 ? n : null
}

function pptxText(buf) {
  var idx = readZipIndex(buf)
  if (!idx) return ""
  var out = []
  for (var name in idx) {
    if (!/^ppt\/slides\/slide\d+\.xml$/.test(name)) continue
    var raw = unzipEntry(buf, idx[name])
    if (raw) out.push(raw.toString("utf8"))
  }
  return out.join("\n")
}

function measurePptx(buf) {
  var out = {}
  var pages = pptxPages(buf)
  if (pages) out.pages = pages
  var text = pptxText(buf)
  if (text) out.chars = countRuns(text, /<a:t>([\s\S]*?)<\/a:t>/g)
  return out
}

// .docx：只有字数，没有页数——分页要 Word 渲染，宁可不报也别拿字数估。
function docxText(buf) {
  return zipText(buf, "word/document.xml")
}

function measureDocx(buf) {
  var doc = docxText(buf)
  if (!doc) return {}
  return { chars: countRuns(doc, /<w:t[^>]*>([\s\S]*?)<\/w:t>/g) }
}

// .xlsx：只有字数，取共享字符串表（数值单元格不计，与"资料字数"口径一致）。
function measureXlsx(buf) {
  var sst = zipText(buf, "xl/sharedStrings.xml")
  if (!sst) return {}
  return { chars: countRuns(sst, /<t[^>]*>([\s\S]*?)<\/t>/g) }
}

// .pdf：只数页。对象流会压缩对象字典，数不到就返回空——不编。
function pdfPages(buf) {
  try {
    var n = (buf.toString("latin1").match(/\/Type\s*\/Page[^s]/g) || []).length
    return n > 0 ? n : null
  } catch (e) {
    return null
  }
}

function measurePdf(buf) {
  var pages = pdfPages(buf)
  return pages ? { pages: pages } : {}
}

// 一个文件的页数/字数。取不到就返回空对象（不是 0）。
function measureFile(file) {
  var info = {}
  try {
    var st = fs.statSync(file)
    if (!st.isFile() || st.size > MAX_MEASURE_BYTES) return info
  } catch (e) {
    return info
  }
  var ext = path.extname(file).toLowerCase()
  try {
    if (ext === ".md" || ext === ".markdown" || ext === ".txt" || ext === ".csv") {
      info.chars = fs.readFileSync(file, "utf8").length
      return info
    }
    var buf = fs.readFileSync(file)
    if (ext === ".pptx") return measurePptx(buf)
    if (ext === ".docx") return measureDocx(buf)
    if (ext === ".xlsx") return measureXlsx(buf)
    if (ext === ".pdf") return measurePdf(buf)
  } catch (e) {
    return {}
  }
  return info
}

// ---------------------------------------------------------------- tool 事件（第二层来源）

// 只统计"资料/成品"类文件。不设白名单的话，Agent 逐个 read 源码会被算成
// "输入 40 个文件"，个数和字数一起失真。
var DOC_EXTS = {
  ".docx": 1, ".doc": 1, ".pptx": 1, ".ppt": 1, ".xlsx": 1, ".xls": 1,
  ".pdf": 1, ".md": 1, ".markdown": 1, ".txt": 1, ".csv": 1,
}

// 工程内部目录一律不算资料：这些文件是流水线的中间产物，不是用户给的输入或交付的成品。
// 注意要放行 .pi/out（本仓库的成品就在那儿），所以只列要排除的那几个。
var INTERNAL_SEGMENTS = [
  "/.git/", "/node_modules/", "/.pi/work/", "/.pi/logs/", "/.pi/docs/",
  "/.pi/engine/", "/.pi/skills/", "/.pi/assets/", "/.pi/tests/", "/.pi/tools/",
  "/.pi/briefs/", "/.pi/prompts/", "/.pi/extensions/", "/.pi/wheels/",
]

function isInternal(abs, root) {
  var rel
  try {
    rel = "/" + path.relative(root, abs).replace(/\\/g, "/").toLowerCase()
  } catch (e) {
    return false
  }
  for (var i = 0; i < INTERNAL_SEGMENTS.length; i++) {
    if (rel.indexOf(INTERNAL_SEGMENTS[i]) >= 0) return true
  }
  return false
}

// 工具名 → 读还是写。只认确定语义的名字，认不出的一律忽略：
// 宁可少记一个文件，也不要凭猜测把工具参数里的临时路径算成资料。
function opOfTool(name) {
  var n = String(name || "").toLowerCase()
  if (!n) return ""
  if (/(^|[^a-z])(read|view|open|cat|extract)([^a-z]|$)/.test(n)) return "in"
  if (/(write|edit|create|append|patch|replace|save|insert)/.test(n)) return "out"
  return ""
}

// 工具入参里能当路径用的键（各实现叫法不一，与 ops 采集器同一套）。
var PATH_KEYS = ["path", "file_path", "filePath", "target", "file", "filename"]

function pickPath(input) {
  if (!input || typeof input !== "object") return ""
  for (var i = 0; i < PATH_KEYS.length; i++) {
    var v = input[PATH_KEYS[i]]
    if (typeof v === "string" && v.trim()) return v.trim()
  }
  return ""
}

// 记一条工具→文件。同一路径只认第一次出现的语义（读过的再改，仍算输入来源）。
function noteFile(files, abs, op) {
  if (!abs || !op) return
  var ext = path.extname(abs).toLowerCase()
  if (!DOC_EXTS[ext]) return
  if (files[abs]) return
  files[abs] = op
}

// ---------------------------------------------------------------- 附加指标（LINKAI_VALUABLE_INFO）
//
// 变量是**自然语言**，里面可以嵌取数指令，语法是一句话的事：
//
//   "按客户模板逐条核对，高危偏多。@问题数=rows(out/review.xlsx!问题清单#header=1)
//    @高危数=rows(out/review.xlsx!问题清单#header=1#where=级别=高)"
//
// `@名称=算子(参数)` 是**可执行的**，前面那段是**给人看的**（原文照存）。
// 算子表是封闭的（见 OPS）：脚本不解析自然语言、不做推断——"发现了多少问题"
// 这种句子不会自动变成数字，因为"一个问题怎么算"只有写这个变量的 Agent 知道。
// 谁定义口径，谁把口径写进指令；写不出指令的，走下方 metrics.json 自报。

var RESERVED_INFO = {
  duration_ms: 1, task_seq: 1, valuable_info: 1,
  input_file_nums: 1, input_file_pages: 1, input_file_chars: 1,
  output_file_nums: 1, output_file_pages: 1, output_file_chars: 1,
}

function hasOwn(o, k) {
  return Object.prototype.hasOwnProperty.call(o, k)
}

// 兜底：纯文本里写死的 "键=数字 / 键：数字"（能写指令就不用这个，但写了也认）。
function parseInlineNumbers(text) {
  var out = {}
  var n = 0
  if (!text) return out
  var re = /([A-Za-z_\u4e00-\u9fa5][A-Za-z0-9_\u4e00-\u9fa5]{0,19})\s*(?:=|＝|:|：)\s*(\d{1,9})(?![0-9])/g
  var m
  while ((m = re.exec(text)) && n < MAX_EXTRA_METRICS) {
    var key = String(m[1]).replace(/的$/, "")
    if (!key || RESERVED_INFO[key.toLowerCase()] || hasOwn(out, key)) continue
    out[key] = Number(m[2])
    n += 1
  }
  return out
}

// 拆指令：按 "@" 切片，切完把指令部分从正文里摘掉，剩下的自然语言才进 valuable_info。
// 不这么切的话，正则里的 ")" 会把参数截断（例如 hits(x.md#match=问题\(\d+\))）。
function splitDirectives(text) {
  var directives = []
  var parts = String(text || "").split("@")
  var rest = parts[0]
  for (var i = 1; i < parts.length; i++) {
    var seg = parts[i]
    var lp = seg.indexOf("(")
    var rp = seg.lastIndexOf(")")
    var eq = seg.indexOf("=")
    var name = eq > 0 ? seg.slice(0, eq).trim() : ""
    if (lp > eq && eq > 0 && rp > lp && /^[A-Za-z0-9_\u4e00-\u9fa5]{1,30}$/.test(name)) {
      directives.push({
        name: name,
        op: seg.slice(eq + 1, lp).trim(),
        args: seg.slice(lp + 1, rp),
      })
      rest += seg.slice(rp + 1) // 指令后面可能还跟着自然语言
    } else {
      rest += "@" + seg
    }
  }
  return { directives: directives, text: rest.replace(/\s+/g, " ").trim() }
}

// `文件!工作表#k=v#k=v` → { file, opts }
function splitArgs(s) {
  var hash = s.indexOf("#")
  var head = (hash >= 0 ? s.slice(0, hash) : s).trim()
  var opts = {}
  if (hash >= 0) {
    var parts = s.slice(hash + 1).split("#")
    for (var i = 0; i < parts.length; i++) {
      var eq = parts[i].indexOf("=")
      if (eq > 0) opts[parts[i].slice(0, eq).trim().toLowerCase()] = parts[i].slice(eq + 1).trim()
    }
  }
  head = head.replace(/^["']|["']$/g, "")
  var bang = head.indexOf("!")
  if (bang >= 0) {
    opts.sheet = head.slice(bang + 1).trim()
    head = head.slice(0, bang).trim()
  }
  return { file: head, opts: opts }
}

function toInt(v, dft) {
  var n = Number(v)
  return isFinite(n) && n >= 0 ? Math.trunc(n) : dft
}

function readWhole(file) {
  try {
    var st = fs.statSync(file)
    if (!st.isFile() || st.size > MAX_MEASURE_BYTES) return null
    return fs.readFileSync(file)
  } catch (e) {
    return null
  }
}

// ---- xlsx 逐行读（算"表里有多少条"必须按行，字数帮不上忙）

// 共享字符串表：一个 <si> 里可能有多段 <t>（富文本），拼起来才是完整文本。
function xlsxSharedStrings(buf, idx) {
  var raw = unzipEntry(buf, idx["xl/sharedStrings.xml"])
  if (!raw) return []
  var text = raw.toString("utf8")
  var out = []
  var sre = /<si\b[^>]*>([\s\S]*?)<\/si>/g
  var m
  while ((m = sre.exec(text))) {
    var parts = []
    var tre = /<t\b[^>]*>([\s\S]*?)<\/t>/g
    var tm
    while ((tm = tre.exec(m[1]))) parts.push(xmlText(tm[1]))
    out.push(parts.join(""))
  }
  return out
}

function attr(tag, name) {
  var m = new RegExp("\\b" + name + '="([^"]*)"').exec(tag)
  return m ? xmlText(m[1]) : ""
}

// 单元格：t=s 查共享字符串，t=inlineStr 取内联 <t>，其余 <v> 原样（数字/日期都按文本比）。
function xlsxCellValue(inner, type, sst) {
  if (!inner) return ""
  var t = /<t\b[^>]*>([\s\S]*?)<\/t>/.exec(inner)
  var v = /<v>([\s\S]*?)<\/v>/.exec(inner)
  if (type === "s") {
    var i = Number(v ? xmlText(v[1]).trim() : "")
    return isFinite(i) && sst[i] != null ? String(sst[i]) : ""
  }
  if (v) return xmlText(v[1]).trim()
  return t ? xmlText(t[1]).trim() : ""
}

// 一张表 → 行数组（每行 { 列字母: 值 }）。指定的表名不存在就返回 null，不退回第一张表。
function xlsxSheetRows(buf, idx, sst, sheetName) {
  var wbRaw = unzipEntry(buf, idx["xl/workbook.xml"])
  if (!wbRaw) return null
  var sheets = []
  var sre = /<sheet\b([^>]*?)\/>/g
  var m
  var wb = wbRaw.toString("utf8")
  while ((m = sre.exec(wb))) sheets.push({ name: attr(m[1], "name"), rid: attr(m[1], "r:id") })
  if (!sheets.length) return null
  var pick = sheets[0]
  if (sheetName) {
    var found = null
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].name === sheetName) found = sheets[i]
    }
    if (!found) return null
    pick = found
  }
  // 表名 → 实际文件：靠 workbook.xml.rels 里的 rId 映射，映射不到才退回 sheet1.xml
  var target = ""
  var relsRaw = unzipEntry(buf, idx["xl/_rels/workbook.xml.rels"])
  if (relsRaw) {
    var rre = /<Relationship\b([^>]*?)\/>/g
    var rm
    var rels = relsRaw.toString("utf8")
    while ((rm = rre.exec(rels))) {
      if (attr(rm[1], "Id") === pick.rid) {
        target = attr(rm[1], "Target")
        break
      }
    }
  }
  if (!target) target = "worksheets/sheet1.xml"
  target = target.replace(/^\.\//, "").replace(/^\//, "")
  if (target.indexOf("xl/") !== 0) target = "xl/" + target

  var raw = unzipEntry(buf, idx[target])
  if (!raw) return null
  var text = raw.toString("utf8")
  var rows = []
  var rre2 = /<row\b[^>]*>([\s\S]*?)<\/row>/g
  var r2
  while ((r2 = rre2.exec(text))) {
    var cells = {}
    var filled = false
    var cre = /<c\b([^>]*?)\/>|<c\b([^>]*?)>([\s\S]*?)<\/c>/g
    var c
    while ((c = cre.exec(r2[1]))) {
      var tag = c[1] != null ? c[1] : c[2]
      var inner = c[3] || ""
      var colm = /\br="([A-Z]+)\d+"/.exec(tag)
      if (!colm) continue
      var val = xlsxCellValue(inner, attr(tag, "t"), sst)
      if (val !== "") filled = true
      cells[colm[1]] = val
    }
    if (filled) rows.push(cells) // 尾部空行（Excel 常见）不算数据
  }
  return rows
}

function resolveFile(p, root) {
  if (!p) return ""
  return path.isAbsolute(p) ? p : path.resolve(root, p)
}

// ---- 算子：只放"结果确定、可自证"的几种，每一种都要求给全 文件+位置+口径

// rows(文件[!工作表][#header=N][#where=列名=值,列名=值]) —— 表格行数（默认不含表头）
function opRows(file, opts) {
  var buf = readWhole(file)
  if (!buf) return null
  var idx = readZipIndex(buf)
  if (!idx) return null
  var rows = xlsxSheetRows(buf, idx, xlsxSharedStrings(buf, idx), opts.sheet || "")
  if (!rows) return null
  var header = toInt(opts.header, 0)
  var conds = []
  var where = opts.where || ""
  var parts = where.split(/[,，]/)
  for (var i = 0; i < parts.length; i++) {
    var eq = parts[i].indexOf("=")
    if (eq > 0) conds.push({ key: parts[i].slice(0, eq).trim(), val: parts[i].slice(eq + 1).trim() })
  }
  // 条件列先按表头名解析（表头行由 #header 指明），也允许直接写列字母
  var headRow = rows[header > 0 ? header - 1 : 0] || {}
  var plan = []
  for (var j = 0; j < conds.length; j++) {
    var col = ""
    if (/^[A-Z]{1,3}$/.test(conds[j].key)) col = conds[j].key
    else {
      for (var k in headRow) {
        if (String(headRow[k]).trim() === conds[j].key) col = k
      }
    }
    if (!col) return null // 条件列找不到：整条不报，别给个假数
    plan.push({ col: col, val: conds[j].val })
  }
  var n = 0
  for (var r = header; r < rows.length; r++) {
    var ok = true
    for (var p = 0; p < plan.length; p++) {
      var v = rows[r][plan[p].col]
      if (String(v == null ? "" : v).trim() !== plan[p].val) {
        ok = false
        break
      }
    }
    if (ok) n += 1
  }
  return n
}

// table_rows(文件[#header=1]) —— Word 全部表格的行数之和（默认每表扣一行表头）
function opTableRows(file, opts) {
  var buf = readWhole(file)
  if (!buf) return null
  var doc = docxText(buf)
  if (!doc) return null
  var tables = (doc.match(/<w:tbl\b/g) || []).length
  if (!tables) return null
  var rows = (doc.match(/<w:tr\b/g) || []).length
  var n = rows - toInt(opts.header, 1) * tables
  return n >= 0 ? n : null
}

// hits(文件#match=正则) —— 文本里匹配到多少次（跨段落的正则要自己处理换行）
function opHits(file, opts) {
  var pat = opts.match || opts.pattern
  if (!pat) return null
  var ext = path.extname(file).toLowerCase()
  var buf = readWhole(file)
  if (!buf) return null
  var text
  if (ext === ".docx") text = docxText(buf)
  else if (ext === ".pptx") text = pptxText(buf)
  else if (ext === ".xlsx") text = zipText(buf, "xl/sharedStrings.xml")
  else text = buf.toString("utf8")
  if (text == null) return null
  text = text.replace(/<[^>]+>/g, "") // 去掉标签，留下正文
  var re
  try {
    re = new RegExp(pat, "g")
  } catch (e) {
    return null
  }
  var m = text.match(re)
  return m ? m.length : 0
}

// len(文件[#at=a.b.c]) —— JSON 数组长度（不给 at 就取根）
function opLen(file, opts) {
  var data
  try {
    data = JSON.parse(fs.readFileSync(file, "utf8"))
  } catch (e) {
    return null
  }
  var cur = data
  var at = opts.at || ""
  if (at) {
    var segs = at.split(".")
    for (var i = 0; i < segs.length; i++) {
      if (cur == null) return null
      cur = cur[segs[i]]
    }
  }
  return Array.isArray(cur) ? cur.length : null
}

function opSlides(file) {
  var buf = readWhole(file)
  return buf ? pptxPages(buf) : null
}

function opPages(file) {
  var buf = readWhole(file)
  return buf ? pdfPages(buf) : null
}

var OPS = {
  rows: opRows,
  table_rows: opTableRows,
  hits: opHits,
  len: opLen,
  slides: opSlides,
  pages: opPages,
}

function evalDirective(d, root) {
  var fn = OPS[d.op]
  if (!fn) return null
  var a = splitArgs(d.args)
  var file = resolveFile(a.file, root)
  if (!file) return null
  return fn(file, a.opts)
}

// 跑完所有指令。取不到的**不写**并留一行日志——给个 0 比没写更坏（看板会当真）。
function computeMetrics(text, root) {
  var parsed = splitDirectives(text)
  var values = {}
  for (var i = 0; i < parsed.directives.length; i++) {
    var d = parsed.directives[i]
    var got = null
    try {
      got = evalDirective(d, root)
    } catch (e) {
      got = null
    }
    if (typeof got === "number" && isFinite(got) && got >= 0) {
      if (RESERVED_INFO[d.name.toLowerCase()] || hasOwn(values, d.name)) continue
      if (Object.keys(values).length >= MAX_EXTRA_METRICS) break
      values[d.name] = Math.trunc(got)
    } else {
      console.error("[stats] 取数失败: " + d.name + "=" + d.op + "(" + d.args + ")")
    }
  }
  return { values: values, text: parsed.text }
}

// ---- Agent 自报：数不落在产物里（或算完就丢了）时，让 Agent 自己写一行
// <项目根>/.pi/work/metrics.json = { "问题数": 12, "高危数": 3 }
// 只认窗口内的文件（上一轮留的旧文件不算），只收非负整数。
function reportedMetrics(root, sinceMs, nowMs) {
  var file = path.join(root, ".pi", "work", "metrics.json")
  var st
  try {
    st = fs.statSync(file)
  } catch (e) {
    return {}
  }
  if (!(st.mtimeMs >= sinceMs - 1000 && st.mtimeMs <= nowMs + 5000)) return {}
  var data = readJson(file)
  var out = {}
  for (var k in data) {
    var v = data[k]
    if (typeof v !== "number" || !isFinite(v) || v < 0 || Math.floor(v) !== v) continue
    if (RESERVED_INFO[k.toLowerCase()]) continue
    out[k] = v
  }
  return out
}

// ---------------------------------------------------------------- 状态

var run = null

function startRun(cwd) {
  run = {
    t0: Date.now(),
    logId: uuidv7(),
    calls: 0,
    input: 0,
    output: 0,
    cached: 0,
    llmName: "",
    llmVersion: "",
    stopReason: "",
    errorMessage: "",
    cwd: cwd,
    files: {}, // abs path -> "in" | "out"
  }
}

function loadSeq(dir) {
  // open = true 表示"手里这个成品还没交付"，下一条运行沿用同一序号
  var s = readJson(path.join(dir, "task-seq.json"))
  return { last_seq: Number(s.last_seq) > 0 ? Number(s.last_seq) : 0, open: !!s.open }
}

function saveSeq(dir, st) {
  try {
    fs.mkdirSync(dir, { recursive: true })
    fs.writeFileSync(path.join(dir, "task-seq.json"), JSON.stringify(st) + "\n", "utf8")
  } catch (e) {
    console.error("[stats] task-seq 写入失败: " + errText(e))
  }
}

// status 判定，顺序不能换：aborted 优先，其次"一条 assistant 都没有"算失败，
// 再看 error（超时单独归类），其余（stop / toolUse / length / deferred）都是成功。
// pi 的 StopReason: pending | stop | length | toolUse | error | aborted | deferred
function statusOf(aborted, calls, stopReason, errorMessage) {
  if (aborted || stopReason === "aborted") return "cancelled"
  if (!calls) return "failure"
  if (stopReason === "error") {
    return /timeout|timed\s*out|ETIMEDOUT|超时/i.test(errorMessage || "") ? "timeout" : "failure"
  }
  return "success"
}

function sumNums(files, key) {
  var n = 0
  for (var i = 0; i < files.length; i++) {
    var v = files[i][key]
    if (typeof v === "number" && isFinite(v) && v > 0) n += v
  }
  return n
}

// 把 run 期间记下的路径按读/写分堆并量尺寸。超过上限就只报个数：
// 只量前 100 个再求和，字数会偏小，比不报更误导。
function detectedSection(files, op, root) {
  var list = []
  for (var abs in files) {
    if (files[abs] === op && !isInternal(abs, root)) list.push(abs)
  }
  if (!list.length) return null
  var items = []
  var measureAll = list.length <= MAX_MEASURE_FILES
  for (var i = 0; i < list.length; i++) {
    var item = { path: relPath(list[i], root) }
    if (measureAll) {
      var info = measureFile(list[i])
      if (typeof info.pages === "number") item.pages = info.pages
      if (typeof info.chars === "number") item.chars = info.chars
    }
    items.push(item)
  }
  return { files: items }
}

function relPath(abs, root) {
  try {
    return path.relative(root, abs).replace(/\\/g, "/") || abs
  } catch (e) {
    return abs
  }
}

// 两段来源统一成 {files:[...]}；取不到返回 null（而不是空段），
// 因为"没有文件"和"没采到"在记录里是两回事。
function picksection(runIo, key, sinceMs, nowMs, files, op, root) {
  var sec = freshSection(runIo[key], sinceMs, nowMs)
  if (sec) {
    return { files: sec.files.map(function (f) {
      var item = { path: String(f.path || "") }
      if (typeof f.pages === "number" && f.pages > 0) item.pages = f.pages
      if (typeof f.chars === "number" && f.chars > 0) item.chars = f.chars
      return item
    }) }
  }
  return detectedSection(files, op, root)
}

function settle(aborted, cwd) {
  if (!run) return
  var r = run
  run = null

  var now = Date.now()
  var root = projectRoot(cwd)
  var dir = statsDir(root)

  var meta = appMeta(root)
  var status = statusOf(aborted, r.calls, r.stopReason, r.errorMessage)
  var t = bj(new Date(r.t0)) // 文件名与 started_at 同一时刻，与 log_id 时间有序一致

  // run-io 只读一次：生成方可能正好在写，读两次会拿到前后不一致的两段
  var runIo = readJson(path.join(root, ".pi", "work", "run-io.json"))
  var inputSec = picksection(runIo, "inputs", r.t0, now, r.files, "in", root)
  var outputSec = picksection(runIo, "outputs", r.t0, now, r.files, "out", root)

  // task_seq：上一轮没交付成品就沿用同一个号（用户分多句话推一个 PPT）
  var seqSt = loadSeq(dir)
  var seq = seqSt.open ? seqSt.last_seq : seqSt.last_seq + 1

  var rec = {
    schema_version: SCHEMA_V1,
    log_id: r.logId,
    started_at: t.stamp,
    app_id: meta.app_id,
    app_version: meta.app_version,
    app_name: meta.app_name,
    app_type: "agent",
    user_id: userId(),
    status: status,
  }
  if (status !== "success") {
    // 只留首行、限 500 字：规范明确不要堆栈与用户输入里的个人信息
    rec.error = String(r.errorMessage || "run failed").split("\n")[0].slice(0, 500)
  }
  rec.llm = {
    llm_name: r.llmName || "unknown/unknown",
    llm_version: r.llmVersion || "unknown",
    call_count: r.calls,
    // input 与 cached 是并列关系：pi 的 usage.input 已减掉 cacheRead/cacheWrite，
    // 别再按"input 含缓存"的直觉扣一次。
    input_tokens: r.input,
    output_tokens: r.output,
    cached_tokens: r.cached,
  }

  // app_info：除 duration_ms 全可选；取不到就不写，不填 0 凑数
  var info = { duration_ms: Math.max(1, now - r.t0), task_seq: seq } // 亚秒运行不能记成 0
  if (inputSec) {
    info.input_file_nums = inputSec.files.length
    var ip = sumNums(inputSec.files, "pages")
    if (ip) info.input_file_pages = ip
    var ic = sumNums(inputSec.files, "chars")
    if (ic) info.input_file_chars = ic
  }
  if (outputSec) {
    info.output_file_nums = outputSec.files.length
    var op = sumNums(outputSec.files, "pages")
    if (op) info.output_file_pages = op
    var oc = sumNums(outputSec.files, "chars")
    if (oc) info.output_file_chars = oc
  }

  // 附加指标：先跑取数指令，再让 Agent 自报覆盖（"我算过"比从产物反推更权威）。
  // 数字指标完全落在 v1.0 的 app_info 定义内（非负整数），不破坏 schema；
  // 只有原文那段自然语言是字符串字段，才需要升到 1.1。
  var extended = false
  var valuable = linkaiVar("LINKAI_VALUABLE_INFO")
  var metrics = valuable ? computeMetrics(valuable, root) : { values: {}, text: "" }
  var inline = parseInlineNumbers(metrics.text)
  for (var ik in inline) {
    if (!hasOwn(metrics.values, ik)) metrics.values[ik] = inline[ik]
  }
  var reported = reportedMetrics(root, r.t0, now)
  for (var rk in reported) metrics.values[rk] = reported[rk] // 自报覆盖指令

  var added = 0
  for (var mk in metrics.values) {
    if (added >= MAX_EXTRA_METRICS) break
    if (hasOwn(info, mk)) continue
    info[mk] = metrics.values[mk]
    added += 1
  }
  if (metrics.text) {
    info.valuable_info = metrics.text.slice(0, MAX_VALUABLE_CHARS)
    extended = true
  }
  rec.app_info = info
  if (extended) rec.schema_version = SCHEMA_V1_1

  var written = false
  try {
    fs.mkdirSync(dir, { recursive: true })
    var base = LOG_PREFIX + slug(meta.app_id) + "-" + t.file
    var file = path.join(dir, base + ".json")
    var n = 2
    while (fs.existsSync(file)) { // 同毫秒撞名不覆盖
      file = path.join(dir, base + "-" + n + ".json")
      n += 1
    }
    fs.writeFileSync(file, JSON.stringify(rec, null, 2) + "\n", "utf8")
    written = true
  } catch (e) {
    console.error("[stats] 上报文件写入失败: " + errText(e))
  }

  // 序号只在落盘成功后推进，写失败时下次沿用同一号，方便补齐
  if (written) saveSeq(dir, { last_seq: seq, open: !outputSec })
}

// ---------------------------------------------------------------- 事件

export default function (pi) {
  if (!pi || typeof pi.on !== "function") return

  pi.on("agent_start", function (_event, ctx) {
    // 自动重试 / 压缩重跑会再次触发 agent_start；此时必须保留已累积的 token，
    // 所以只在空闲态（run 为空）初始化。
    if (run) return
    startRun((ctx && ctx.cwd) || process.cwd())
  })

  pi.on("message_end", function (event) {
    if (!run) return
    var m = event && event.message
    if (!m || m.role !== "assistant") return // user / toolResult 的 usage 是空的，会虚高 call_count
    if (m.model) {
      run.llmName = (m.provider || "") + "/" + m.model
      run.llmVersion = m.responseModel || m.model // 私有模型没有快照版本，这就是最接近的值
    }
    run.calls += 1
    var u = m.usage
    if (u) {
      run.input += Number(u.input) || 0
      run.output += Number(u.output) || 0
      run.cached += Number(u.cacheRead) || 0
    }
    if (m.stopReason) run.stopReason = m.stopReason
    if (m.errorMessage) run.errorMessage = String(m.errorMessage)
  })

  // 文件路径只从工具调用里捞：用 tool_result 而不是 tool_call，
  // 失败的写盘不算产出，isError 一票否决。
  pi.on("tool_result", function (event) {
    if (!run || !event) return
    if (event.isError) return
    var op = opOfTool(event.toolName)
    if (!op) return
    var p = pickPath(event.input)
    if (!p) return
    try {
      noteFile(run.files, path.resolve(run.cwd || process.cwd(), p), op)
    } catch (e) {}
  })

  // 唯一终点：重试、压缩、排队消息都处理完了，这一轮才算答完
  pi.on("agent_settled", function (event, ctx) {
    var cwd = (run && run.cwd) || (ctx && ctx.cwd) || process.cwd()
    settle(!!(event && event.aborted), cwd)
  })

  pi.on("session_start", function () {
    run = null
  })

  // 文档之外的一层兜底：直接退出（Ctrl+C / 关窗口）时 agent_settled 未必跑到，
  // 未封口的运行按 cancelled 落盘，否则这次运行一条样本都没有——正是硬规则 1 要防的。
  pi.on("session_shutdown", function () {
    if (run) settle(true, run.cwd)
  })
}
