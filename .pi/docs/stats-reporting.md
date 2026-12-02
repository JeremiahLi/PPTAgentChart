# Agent 运行统计上报（stats）实现指南

> 适用对象：**任何基于 pi coding-agent 的 agent**（不限本仓库）。照本文做完，每个 agent 都会在
> 每轮运行结束时落一份合规的 `agent-ops-*.json`。
>
> 字段契约的唯一权威是源规范 `.pi/docs/spec/pptagentchart-stats-reporting-guide-v1.0.md`（v1.0）。
> 本文不重复它的字段表，只回答规范没写的那半件事：**在 pi 里怎么取到这些值、挂在哪、别踩什么**。
>
> 本文事实基于 pi-coding-agent 1.4.x（`dist/core/agent-session.js`、`docs/extensions.md`、
> `@earendil-works/pi-ai` 的 `Usage` / `AssistantMessage` 类型）。换大版本先复核第 2 节。

---

## 0. 照做清单

| 步 | 动作 | 交付物 |
|---|---|---|
| 1 | `.pi/agent.json` 备好 `app_id` / `version` / `app_name` | 应用标识（缺失才退回 `LINKAI_APP_*` 环境变量） |
| 2 | 新建 `.pi/extensions/stats.ts`（附录 A 可直接抄） | 事件钩子 + 字段装配 + 落盘 |
| 3 | 引擎侧（Python/Node 均可）在产物生成后写 `run-io.json` | `app_info` 的页数/字数（可选，见第 5 节） |
| 4 | `pi --print "随便说句话"` 跑一轮 | 验证扩展能加载、能落盘 |
| 5 | 对照第 7 节逐项断言 | 字段、文件名、去重、打断场景 |

**不需要**：新依赖、改 `requirements.txt`、改主流程任何一处。

---

## 1. 三条硬规则的落地含义

| 规则 | 落地要求 | 常见违反方式 |
|---|---|---|
| **每次运行一条，失败也报** | 落盘时机必须覆盖失败/中断/超时 | 挂在"产出文件成功之后"——失败样本永远收不到，失败率恒为 0 |
| **一次运行一个 `log_id`** | 一个生命周一生成一个 ID，跨重试不换 | 每次 LLM 调用生成一个 ID，一条运行被拆成十几条 |
| **`llm` 是聚合** | `call_count` 计次数，三项 token 求和 | 只取最后一次响应，前面十几次调用全丢 |

补充两条规范未明说、但决定数据能不能用的：

- **时间戳一律北京时间**，不依赖本机时区（离线机常是 UTC）。手工 `+8h` 偏移，别用 `toLocaleString`。
- **落盘不许阻塞、不许抛错、不许弹提示**。统计是旁路，写失败只 `console.error`，用户不该看到。

---

## 2. 事件怎么挂：唯一正确的组合

```
before_agent_start   拿到本轮用户 prompt（判新任务 / 识别输入文件）
      ↓
agent_start          ⏱ 开窗：log_id、started_at、计数器清零   ← 只在「空闲态」重置
      ↓
  ┌── turn: LLM 响应 → tool 调用 → tool 结果
  │      message_end(assistant)  ← 累加 usage：call_count / input / output / cacheRead
  └── 还有工具调用就继续下一个 turn
      ↓
agent_end            低层 run 结束 —— ⚠ 后面还可能重试、压缩重跑、处理排队消息
      ↓
agent_settled        ✅ 唯一终点：落盘这里（event.aborted 标出是否被 Esc 打断）
```

### 为什么不能用其它三个看起来更顺手的事件

| 用法 | 后果 |
|---|---|
| `turn_end` | 一个 run 有 5~20 个 turn，会写 5~20 条；规范要的是一条 |
| `agent_end` | 重试 / 压缩重试 / 排队消息会在它之后继续，一次运行写出多条，token 还被截断 |
| "工具产出文件成功之后" | 直接违反硬规则 1：失败、超时、被中断的运行全都不上报 |

`agent_end` 的文档原话：*"Pi may still auto-retry, auto-compact and retry, or continue with queued follow-up messages."* `agent_settled` 的定位是 *"final and notification-only"*——要上报状态就用它。

### 状态机（照抄这一段，别简化）

重试会让 `agent_start` **再次触发**。若在 `agent_start` 里无条件清零，第一次调用的 token 会丢：

```ts
var run = null            // 当前运行的累积器；null = 空闲

pi.on("agent_start", (_e, _ctx) => {
  if (run) return         // ← 关键：重试/压缩重跑沿用同一个 run
  run = { id: uuidv7(), t0: Date.now(), calls: 0, input: 0, output: 0, cache: 0, last: null }
})

pi.on("agent_settled", (e, ctx) => {
  if (!run) return
  run.aborted = !!e.aborted
  writeRecord(run, ctx)   // 内部 try/catch，绝不上抛
  run = null              // ← 只有这里清空
})
```

另加一层 `session_shutdown` 兜底（文档别处没有，本仓库实测需要）：用户直接 Ctrl+C /
关窗口时 `agent_settled` 未必跑到，未封口的 run 一条样本都不会留。此时按 `cancelled`
落盘即可——落盘走的是 `run` 里已存的 cwd，不依赖退出时还能不能拿到 ctx。

---

## 3. 字段从哪来（照这张表填）

| 规范字段 | pi 里的来源 | 注意 |
|---|---|---|
| `schema_version` | 常量 `"1.0"` | 必须是**字符串**，别写成数字 |
| `log_id` | 自实现 UUIDv7（`node:crypto` 16 字节 + 48 位毫秒时间戳 + 版本/变体位） | 拿不到 v7 就用 `randomUUID()`（v4），不要卡住 |
| `started_at` | `agent_start` 时刻，北京时间 `YYYY-MM-DD HH:mm:ss` | 见第 1 节时区要求 |
| `app_id` / `app_version` / `app_name` | `.pi/agent.json`：`app_id` / `version`（**键名不是 `app_version`**）/ `app_name`；缺失再退 `LINKAI_APP_ID` / `LINKAI_APP_VERSION` / `LINKAI_APP_NAME` | 读不到不阻断，字段留空比崩掉好 |
| `app_type` | 常量 `"agent"` | 枚举值 |
| `user_id` | `LINKAI_USERNAME`（规范 v1.0 的变量名，**无下划线**）；未注入时兜底 `os.userInfo().username` | 必填，**不要**因为缺失就跳过整条上报；`LINKAI_USER_NAME` 是早期写法，一并认下更稳 |
| `status` | 见下方判定表 | — |
| `error` | `message.errorMessage` 截 500 字 | 不放堆栈、不放用户输入 |
| `llm.llm_name` | `` `${msg.provider}/${msg.model}` ``（如 `openai/gpt-4o`） | 取**最后一条** assistant 消息 |
| `llm.llm_version` | `msg.responseModel ?? msg.model` | 私有模型没有快照版本，这里就是最接近的值；不要瞎编日期 |
| `llm.call_count` | 本轮 assistant 消息条数 | 含重试的失败调用（都是真实调用） |
| `llm.input_tokens` | Σ `usage.input` | 见下方「不要二次扣减」 |
| `llm.output_tokens` | Σ `usage.output` | — |
| `llm.cached_tokens` | Σ `usage.cacheRead` | 与 input 并列，别加进去 |
| `app_info.duration_ms` | `agent_settled` 时刻 − `agent_start` 时刻，整数毫秒 | 单位是毫秒，不是秒 |
| `app_info` 文件类 | 见第 5 节 | 其余全可选，没有就不写，**别填 0 凑数** |

### status 判定（顺序不能换）

```ts
function statusOf(run) {
  var sr = run.last && run.last.stopReason
  if (run.aborted || sr === "aborted") return "cancelled"
  if (!run.last) return "failure"                      // 一条 assistant 都没有
  if (sr === "error")
    return /timeout|timed\s*out|ETIMEDOUT/i.test(run.last.errorMessage || "")
      ? "timeout" : "failure"
  if (sr === "length") return "success"                 // 截断但运行完成，token 照实报
  return "success"                                      // "stop" / "toolUse" / "deferred"
}
```

`StopReason` 的完整枚举：`pending | stop | length | toolUse | error | aborted | deferred`。
`agent_settled` 只能告诉你"被打断"，**判断 error 只能看 assistant 的 `stopReason`**——它没有 `messages` 字段。

### ⚠ 不要二次扣减缓存

pi 归一化过的 `usage.input` **已经减掉了 cacheRead 和 cacheWrite**：

```js
// pi-ai/dist/api/openai-completions.js
const input = Math.max(0, promptTokens - cacheReadTokens - cacheWriteTokens)
```

所以 `input_tokens` 直接填 Σ`usage.input`、`cached_tokens` 填 Σ`usage.cacheRead`，正好是规范要的并列关系。
按"input 含缓存"的直觉再减一次，输入会被严重低估。

---

## 4. 落盘：路径、文件名、并发

| 项 | 规则 |
|---|---|
| 目录 | `LINKAI_STATS_PATH`（平台注入，绝对路径）。未注入时兜底 `ctx.cwd/.pi/work/_linkai/stats`，并 `mkdir -p` |
| 文件名 | `agent-ops-{规范化 app_id}-{YYYYMMDD-HH-mm-ss-SSS}.json` |
| `app_id` 规范化 | 只留 `[a-z0-9-]`：大写转小写，空格/`/`/`_` 等一律换 `-`。**只影响文件名，字段值写原值** |
| 文件内 | 一条记录（一个对象），UTF-8、2 空格缩进、末尾换行 |
| 同毫秒撞名 | 追加 `-2`、`-3`，不覆盖 |
| 写失败 | `console.error("[stats] ...")` 后返回，**不重试、不 notify、不抛** |

文件名里的时间戳用 `started_at` 的时刻，与 `log_id` 时间有序保持一致（同一运行的三个时间标识指向同一时刻）。

---

## 5. `app_info` 的文件级指标（可选，但值得做）

规范里除 `duration_ms` 外全可选。**没有就整段不写**——这比填 0 更正确。

推荐做法是**让产生产物的一方上报**，扩展只负责读取合并：

```
引擎（python/node 都行）          扩展（pi 进程）
analyze/build 收尾 ──写──▶ .pi/work/run-io.json ──读──▶ 合并进 app_info
```

`run-io.json` 建议结构（两段独立，各自带时间戳，谁写谁不碰对方那段）：

```json
{
  "inputs":  { "at": "2026-12-02T11:50:08", "files": [{ "path": "docx", "chars": 24800 }] },
  "outputs": { "at": "2026-12-02T11:52:31", "files": [{ "path": "out/x.pptx", "pages": 12, "chars": 3400 }] }
}
```

扩展在 `agent_settled` 时读它，**只采信 `at` 落在本轮时间窗**（`started_at ≤ at ≤ now`）的段。
落在窗口外的段属于上一轮，不采（跨轮的输入输出靠第 6 节的 `task_seq` 在消费端归并）。

三条纪律：

- **页数 / 字数只能有一个口径**。扩展自写 zip 解析、再让引擎算一遍，两套数迟早漂移；谁生产谁统计。
- **docx 没有页数**（分页依赖 Word 渲染）。`input_file_pages` 宁可不报，也别用"1500 字一页"估。
- **`--check` / 部分渲染不算成品**：只写了 3 页的调试图不进 `outputs`，否则"成品"口径就破了。

---

## 6. 按「一次成品」归并：`task_seq`

规范要"一次运行一条"，业务口径常常是"一次成品一条"（一个 PPT、一份报告）。两者用一个整数对齐：

- `app_info.task_seq`（规范允许追加非负整数指标，不用改 Schema）：同一成品的多次运行**共用一个值**。
- 递增时机：**上一个运行交付了成品**（`outputs` 非空）→ 下一个运行开新号；否则沿用。
- 状态存 `<stats 同级的 task-seq.json>`：`{ "last_seq": 7, "open": false }`。
  `open: true` 表示手里这个成品还没交付，下一条沿用 `last_seq`；`open: false` 表示上一条已交付，
  下一条取 `last_seq + 1`。全局递增（不按会话重置，避免重启后撞号）。

为什么**不**做成"一个成品一个文件、后续运行覆盖累加"：

| 做法 | `duration_ms` | 失败样本 |
|---|---|---|
| 每次运行一个文件 + `task_seq` 归并 | 每段真实 | 一条不少 |
| 一个成品一个文件、覆盖累加 | 混入用户看大纲的停顿（可能几分钟） | 中途放弃的任务永不封口，要么悬空要么事后补写 |

消费端按 `task_seq` 分组求和，就得到"一次成品一条"；原始记录粒度不变，样本不丢。

---

## 7. 验收（每条都要跑）

| 项 | 命令 / 操作 | 期望 |
|---|---|---|
| 扩展能加载 | `pi --print "你好"` | `.pi/work/_linkai/stats/` 下出现 `agent-ops-<app>-<时间>.json` |
| 字段合规 | 打开 json 对照第 3 节 | 必填齐全；`schema_version` 是字符串；`duration_ms` 是整数 |
| token 正确 | 与 `/session` 显示的用量比 | 同一数量级；`input+cached` 不被重复扣减 |
| 失败也报 | 把模型地址改成不可达，跑一轮 | 仍生成文件，`status=failure`，`error` 有摘要 |
| 打断也报 | 交互模式下发问后按 Esc | `status=cancelled` |
| 不重复 | 连续两轮 | 恰好两个文件、两个不同 `log_id` |
| 归并 | 连续两轮做同一个成品 | 两条记录的 `task_seq` 相同 |
| 旁路 | 把 stats 目录设成只读 | 对话照常，只有一行 `console.error` |

---

## 8. 七个坑

1. **`agent_start` 无条件清零** → 重试丢前面所有 token。判断 `if (run) return`。
2. **`message_end` 不过滤 role** → user / toolResult 消息也进来，`usage` 是空的，`call_count` 虚高。先判 `role === "assistant"`。
3. **拿 `agent_end` 当终点** → 一次运行多写几条，且 token 被后续重试覆盖。只用 `agent_settled`。
4. **二次扣缓存** → 见第 3 节，`usage.input` 已是净输入。
5. **`hasUI` 为 false 就不写** → `--print` / RPC 模式下是 false，但写文件不需要 UI，别加这个守卫。
6. **把辅助模块放进 `.pi/extensions/xxx/index.ts`** → pi 会把 `*/index.ts` 也当扩展加载，模块被当扩展执行一遍。辅助代码要么单文件内联，要么放 `.pi/extensions/lib/foo.ts`（不带 `index.ts`）。
7. **统计异常上抛** → handler 抛错会污染运行结果。整个落盘路径包 `try/catch`，失败只记一行日志。

---

## 附录 A：最小可用实现（可直接抄）

> 本仓库落地位置：`.pi/extensions/pptagent-stats.ts`。未做第 5、6 节时可删掉 `readRunIo` / `taskSeq` 两段。

```ts
// @ts-nocheck
import fs from "node:fs"
import os from "node:os"
import path from "node:path"
import crypto from "node:crypto"

var SCHEMA = "1.0"

function uuidv7() {
  var b = crypto.randomBytes(16), ms = Date.now()
  b[0] = (ms / 2 ** 40) & 255; b[1] = (ms / 2 ** 32) & 255
  b[2] = (ms / 2 ** 24) & 255; b[3] = (ms / 2 ** 16) & 255
  b[4] = (ms / 2 ** 8) & 255;  b[5] = ms & 255
  b[6] = (b[6] & 0x0f) | 0x70
  b[8] = (b[8] & 0x3f) | 0x80
  var h = b.toString("hex")
  return [h.slice(0, 8), h.slice(8, 12), h.slice(12, 16), h.slice(16, 20), h.slice(20)].join("-")
}

function bj(d) {                       // 北京时间，不依赖本机时区
  var t = new Date(d.getTime() + 8 * 3600e3)
  var p = function (n, w) { return String(n).padStart(w || 2, "0") }
  return {
    stamp: t.getUTCFullYear() + "-" + p(t.getUTCMonth() + 1) + "-" + p(t.getUTCDate()) +
           " " + p(t.getUTCHours()) + ":" + p(t.getUTCMinutes()) + ":" + p(t.getUTCSeconds()),
    file:  "" + t.getUTCFullYear() + p(t.getUTCMonth() + 1) + p(t.getUTCDate()) +
           "-" + p(t.getUTCHours()) + "-" + p(t.getUTCMinutes()) + "-" + p(t.getUTCSeconds()) +
           "-" + p(t.getUTCMilliseconds(), 3),   // 规范：YYYYMMDD-HH-mm-ss-SSS，时间部分带横线
  }
}

function appMeta(cwd) {
  var out = {}
  try {
    var j = JSON.parse(fs.readFileSync(path.join(cwd, ".pi", "agent.json"), "utf8"))
    out = { id: j.app_id, version: j.app_version || j.version, name: j.app_name }
  } catch (_) {}
  out.id = out.id || process.env.LINKAI_APP_ID || "unknown"
  out.version = out.version || process.env.LINKAI_APP_VERSION || "0.0.0"
  out.name = out.name || process.env.LINKAI_APP_NAME || out.id
  return out
}

function statsDir(cwd) {
  var d = process.env.LINKAI_STATS_PATH || path.join(cwd, ".pi", "work", "_linkai", "stats")
  fs.mkdirSync(d, { recursive: true })
  return d
}

function slug(s) {
  return String(s || "").toLowerCase().replace(/[^a-z0-9-]+/g, "-").replace(/^-+|-+$/g, "") || "agent"
}

function statusOf(run) {
  var sr = run.last && run.last.stopReason
  if (run.aborted || sr === "aborted") return "cancelled"
  if (!run.last) return "failure"
  if (sr === "error") {
    return /timeout|timed\s*out|ETIMEDOUT/i.test(run.last.errorMessage || "") ? "timeout" : "failure"
  }
  return "success"
}

export default function (pi) {
  var run = null

  pi.on("agent_start", function () {
    if (run) return                    // 重试沿用同一个 run
    run = { id: uuidv7(), t0: Date.now(), calls: 0, input: 0, output: 0, cache: 0, last: null, aborted: false }
  })

  pi.on("message_end", function (e) {
    if (!run || !e.message || e.message.role !== "assistant") return
    var u = e.message.usage || {}
    run.calls += 1
    run.input += u.input || 0
    run.output += u.output || 0
    run.cache += u.cacheRead || 0
    run.last = e.message
  })

  pi.on("agent_settled", function (e, ctx) {
    if (!run) return
    run.aborted = !!(e && e.aborted)
    try {
      var app = appMeta(ctx.cwd)
      var t = bj(new Date(run.t0))
      var sr = statusOf(run)
      var rec = {
        schema_version: SCHEMA,
        log_id: run.id,
        started_at: t.stamp,
        app_id: app.id,
        app_version: app.version,
        app_name: app.name,
        app_type: "agent",
        user_id: process.env.LINKAI_USERNAME || process.env.LINKAI_USER_NAME || os.userInfo().username,
        status: sr,
        llm: {
          llm_name: run.last ? run.last.provider + "/" + run.last.model : "unknown/unknown",
          llm_version: run.last ? (run.last.responseModel || run.last.model) : "unknown",
          call_count: run.calls,
          input_tokens: run.input,
          output_tokens: run.output,
          cached_tokens: run.cache,
        },
        app_info: { duration_ms: Date.now() - run.t0 },
      }
      if (sr !== "success") {
        rec.error = String((run.last && run.last.errorMessage) || "run failed").slice(0, 500)
      }
      var dir = statsDir(ctx.cwd)
      var base = "agent-ops-" + slug(app.id) + "-" + t.file
      var file = path.join(dir, base + ".json"), n = 2
      while (fs.existsSync(file)) { file = path.join(dir, base + "-" + n + ".json"); n += 1 }
      fs.writeFileSync(file, JSON.stringify(rec, null, 2) + "\n", "utf8")
    } catch (err) {
      console.error("[stats] 写日志失败: " + (err && err.message))
    }
    run = null
  })
}
```

---

## 附录 B：接入检查单（复制到新 agent 的 README）

- [ ] `.pi/agent.json` 有 `app_id` / `version` / `app_name`
- [ ] 扩展只挂 `agent_start` / `message_end` / `agent_settled`，**没有** `turn_end` / `agent_end`
- [ ] `agent_start` 有 `if (run) return` 守卫
- [ ] `message_end` 先判 `role === "assistant"`
- [ ] `input_tokens` 不再减 `cached_tokens`
- [ ] `status` 覆盖 `success / failure / timeout / cancelled` 四种
- [ ] 落盘整段 `try/catch`，失败不 notify、不抛
- [ ] `pi --print "你好"` 能产出文件
- [ ] 断网 / 改错模型地址跑一轮，仍有 `status=failure` 的记录
- [ ] 有成品口径需求时，`task_seq` 已接上且两条记录能对上
