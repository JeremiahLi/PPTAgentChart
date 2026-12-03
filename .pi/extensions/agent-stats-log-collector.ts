// @ts-nocheck
// PPTAgentChart 运行统计上报（字段契约：pptagentchart-stats-reporting-guide-v1.0.md v1.0）
//
// 实现口径按 .pi/docs/stats-reporting.md —— 那份文档回答的点，这里都照做：
//   · 只挂 agent_start / message_end / agent_settled（另加 session_shutdown 兜底，见文末）
//   · agent_start 有 `if (run) return` 守卫，重试沿用同一个 run，token 不丢
//   · message_end 先判 role === "assistant"
//   · input_tokens 不再减 cached_tokens（pi 的 usage.input 已是净输入）
//   · 落盘整段 try/catch，失败只 console.error
//
// 为什么终点是 agent_settled 而不是"产出文件之后"：pi 的 agent_end 之后仍会重试、
// 压缩重跑、处理排队消息；挂在出文件后会让失败/超时/被打断的轮次一条都收不到，
// 而规范硬规则 1 要求"每次运行一条，失败也报"。
//
// 业务口径"一次成品一条"由 task_seq 承担：同一成品的多次运行共用一个序号，
// 消费端按它分组即可，原始记录仍每 run 一条（中断的运行不会被合并逻辑吞掉）。

import crypto from "node:crypto"
import fs from "node:fs"
import os from "node:os"
import path from "node:path"

var SCHEMA_VERSION = "1.0"
var LOG_PREFIX = "agent-stats-"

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

// app_id / app_version / app_name：首选 .pi/agent.json，次选平台注入的环境变量。
// 注意 agent.json 里的键叫 version（不是 app_version），两种都认。
function appMeta(cwd) {
  var out = {}
  try {
    var j = JSON.parse(fs.readFileSync(path.join(cwd, ".pi", "agent.json"), "utf8"))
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

function statsDir(cwd) {
  // 同样先读进程内全局变量，再读 env（见 linkaiVar）；
  // 只注入上级目录时退化到它，最后才落本仓库兜底。
  return linkaiVar("LINKAI_STATS_PATH")
    || linkaiVar("LINKAI_STATS_ROOT_PATH")
    || path.join(cwd, ".pi", "work", "_linkai", "stats")
}

function readJson(file) {
  try {
    return JSON.parse(fs.readFileSync(file, "utf8"))
  } catch (e) {
    return {}
  }
}

function errText(e) {
  try {
    return String((e && e.message) || e)
  } catch (_) {
    return "unknown error"
  }
}

// run-io 的 at 是本地时间（Python datetime.now()），按本地解析才和本轮起点可比。
// 文档要求 started_at ≤ at ≤ now；at 是秒级截断，留 2s 下界容差，
// 否则"build 与 agent_start 同一秒"会被误判成上一轮。上界留 5s 兜时钟偏差。
function freshSection(sec, sinceMs, nowMs) {
  if (!sec || !sec.at || !Array.isArray(sec.files) || !sec.files.length) return null
  var t = Date.parse(String(sec.at).replace(" ", "T"))
  if (!isFinite(t)) return null
  return t >= sinceMs - 2000 && t <= nowMs + 5000 ? sec : null
}

function sumNums(files, key) {
  var n = 0
  for (var i = 0; i < files.length; i++) {
    var v = files[i][key]
    if (typeof v === "number" && isFinite(v) && v > 0) n += v
  }
  return n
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

function settle(aborted, cwd) {
  if (!run) return
  var r = run
  run = null

  var now = Date.now()
  var dir = statsDir(cwd)

  var meta = appMeta(cwd)
  var status = statusOf(aborted, r.calls, r.stopReason, r.errorMessage)
  var t = bj(new Date(r.t0)) // 文件名与 started_at 同一时刻，与 log_id 时间有序一致

  var io = readJson(path.join(cwd, ".pi", "work", "run-io.json"))
  var inputs = freshSection(io.inputs, r.t0, now)
  var outputs = freshSection(io.outputs, r.t0, now)

  // task_seq：上一轮没交付成品就沿用同一个号（用户分多句话推一个 PPT）
  var seqSt = loadSeq(dir)
  var seq = seqSt.open ? seqSt.last_seq : seqSt.last_seq + 1

  var rec = {
    schema_version: SCHEMA_VERSION,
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
  if (inputs) {
    info.input_file_nums = inputs.files.length
    var ic = sumNums(inputs.files, "chars")
    if (ic) info.input_file_chars = ic
  }
  if (outputs) {
    info.output_file_nums = outputs.files.length
    var op = sumNums(outputs.files, "pages")
    if (op) info.output_file_pages = op
    var oc = sumNums(outputs.files, "chars")
    if (oc) info.output_file_chars = oc
  }
  rec.app_info = info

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
  if (written) saveSeq(dir, { last_seq: seq, open: !outputs })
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
