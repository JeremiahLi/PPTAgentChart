# Agent 运行统计上报（stats）实现指南

> 适用对象：**任何基于 pi coding-agent 的 agent**（不限本仓库）。照本文做完，每个 agent 都会在
> 每轮运行结束时落一份合规的 `agent-stats-*.json`。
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
| 2 | 把 `.pi/extensions/agent-stats-log-collector.ts` **整份拷进**目标项目的 `.pi/extensions/` | 事件钩子 + 字段装配 + 落盘（单文件，零依赖） |
| 3 | 引擎侧（Python/Node 均可）在产物生成后写 `run-io.json` | `app_info` 的页数/字数（可选，见第 5 节；不写也能从工具调用里推） |
| 4 | `pi --print "随便说句话"` 跑一轮 | 验证扩展能加载、能落盘 |
| 5 | 对照第 7 节逐项断言 | 字段、文件名、去重、打断场景 |

**不需要**：新依赖、改 `requirements.txt`、改主流程任何一处、改一行代码。

扩展是**自包含**的：只 import `node:` 内置模块，不引用本项目任何文件，也不依赖
python-pptx（OOXML 由自己解 zip）。所以拷贝是唯一的分发方式，别在别处再存一份副本
——两份实现迟早漂移。项目根、落盘目录、应用标识都在运行时自己发现（见第 4 节）。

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
  │      tool_result             ← 记文件路径（读=输入 / 写=输出），isError 的跳过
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
| `user_id` | `LINKAI_USER_NAME`（平台注入）；未注入时兜底 `os.userInfo().username` | 必填，**不要**因为缺失就跳过整条上报 |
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
| 目录 | `LINKAI_STATS_PATH`（平台注入，绝对路径）。未注入时退 `LINKAI_STATS_ROOT_PATH`，再兜底 `<项目根>/.pi/work/_linkai/stats`，并 `mkdir -p` |
| 项目根 | 从扩展自身所在目录上溯，第一个「自身含 `.pi` 子目录」的目录。**必须跳过用户主目录**——`~/.pi` 是 pi 的全局安装目录，不跳过会把任意深层 cwd 判成项目根 |
| 解析时机 | 路径**每次现算，不缓存**：本地打桩（`linkai-locals.ts`）的注入可能晚于本模块求值，模块顶层冻成常量会让注入失效 |
| 文件名 | `agent-stats-{规范化 app_id}-{YYYYMMDD-HH-mm-ss-SSS}.json` |
| `app_id` 规范化 | 只留 `[a-z0-9-]`：大写转小写，空格/`/`/`_` 等一律换 `-`。**只影响文件名，字段值写原值** |
| 文件内 | 一条记录（一个对象），UTF-8、2 空格缩进、末尾换行 |
| 同毫秒撞名 | 追加 `-2`、`-3`，不覆盖 |
| 写失败 | `console.error("[stats] ...")` 后返回，**不重试、不 notify、不抛** |

文件名里的时间戳用 `started_at` 的时刻，与 `log_id` 时间有序保持一致（同一运行的三个时间标识指向同一时刻）。

---

## 5. `app_info` 的文件级指标（可选，但默认采）

规范里除 `duration_ms` 外全可选。**没有就整段不写**——这比填 0 更正确。

采集分**两层，谁准用谁**，两段（输入/输出）各自独立判定：

| 层 | 来源 | 什么时候生效 |
|---|---|---|
| 1 | 生成方写的 `<项目根>/.pi/work/run-io.json` | 有这一段、且 `at` 落在本轮时间窗 → 用它 |
| 2 | pi 的 `tool_result` 事件 | 第 1 层没有该段 → 从工具入参里捞路径，自己量 |

第 1 层是本仓库的做法（`engine/stats_io.py` 在 `analyze` / `build` 收尾写入），
页数由 python-pptx 数，最准。**别的 agent 不用照做**——它有第 2 层兜底。

`run-io.json` 建议结构（两段独立，各自带时间戳，谁写谁不碰对方那段）：

```json
{
  "inputs":  { "at": "2026-12-02T11:50:08", "files": [{ "path": "docx", "chars": 24800 }] },
  "outputs": { "at": "2026-12-02T11:52:31", "files": [{ "path": "out/x.pptx", "pages": 12, "chars": 3400 }] }
}
```

扩展在 `agent_settled` 时读它，**只采信 `at` 落在本轮时间窗**（`started_at ≤ at ≤ now`）的段。
落在窗口外的段属于上一轮，不采（跨轮的输入输出靠第 6 节的 `task_seq` 在消费端归并）。

### 第 2 层的三条启发式（说清楚，免得把数当真理）

1. **只认文档类扩展名**：`docx/doc/pptx/ppt/xlsx/xls/pdf/md/markdown/txt/csv`。
   不设白名单的话，Agent 逐个 `read` 源码会被算成"输入 40 个文件"。
2. **只认语义明确的工具名**：`read/view/open/cat/extract` 记输入，
   `write/edit/create/append/patch/replace/save/insert` 记输出，其余（`bash`/`glob`/`grep`）忽略。
   认不出就不记——宁可少一个文件，不要凭猜测编。
3. **跳过工程内部目录**：`.pi/work`、`.pi/engine`、`.pi/docs`、`node_modules`、`.git` 等。
   放行 `.pi/out`（成品在那儿）。失败的写盘（`isError`）一票否决。

页数/字数由扩展自己解：pptx 数 `ppt/presentation.xml` 的 `<p:sldId>`、字数数各 slide 的 `<a:t>`；
docx 数 `word/document.xml` 的 `<w:t>`；xlsx 数 `sharedStrings.xml`。pdf 只数页。

三条纪律：

- **页数 / 字数只能有一个口径**。第 1 层存在时一律不量第二遍，防止两套数漂移。
- **docx 没有页数**（分页依赖 Word 渲染）。`input_file_pages` 宁可不报，也别用"1500 字一页"估。
- **`--check` / 部分渲染不算成品**：只写了 3 页的调试图不进 `outputs`，否则"成品"口径就破了。
- **超过 100 个文件就不报字数**：只量前 N 个再求和会偏小，比不报更误导，此时只报个数。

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
| 扩展能加载 | `pi --print "你好"` | `.pi/work/_linkai/stats/` 下出现 `agent-stats-<app>-<时间>.json` |
| 字段合规 | 打开 json 对照第 3 节 | 必填齐全；`schema_version` 是字符串；`duration_ms` 是整数 |
| token 正确 | 与 `/session` 显示的用量比 | 同一数量级；`input+cached` 不被重复扣减 |
| 文件指标 | 让它读一个 docx、写一个 pptx | 有 `input_file_nums/chars`、`output_file_nums/pages/chars`；源码文件不计数 |
| 附加指标（原文） | 设 `LINKAI_VALUABLE_INFO="表格数=3"` 跑一轮 | `app_info.valuable_info` 有原文、`表格数=3`、`schema_version="1.1"` |
| 附加指标（取数） | 设 `LINKAI_VALUABLE_INFO="@问题数=rows(out/x.xlsx!表#header=1)"` | `问题数` 等于表里的数据行数；指令不残留在 `valuable_info` 里 |
| 取数失败 | 指令里写不存在的表名 | 该指标**不出现**（不是 0），stderr 有一行 `[stats] 取数失败` |
| 自报指标 | 收尾写 `.pi/work/metrics.json` | 指标合并进 `app_info`；旧文件（窗口外）不采 |
| 不带附加指标 | 不设该变量跑一轮 | 记录里没有 `valuable_info`，`schema_version="1.0"` |
| 失败也报 | 把模型地址改成不可达，跑一轮 | 仍生成文件，`status=failure`，`error` 有摘要 |
| 打断也报 | 交互模式下发问后按 Esc | `status=cancelled` |
| 不重复 | 连续两轮 | 恰好两个文件、两个不同 `log_id` |
| 归并 | 连续两轮做同一个成品 | 两条记录的 `task_seq` 相同 |
| 旁路 | 把 stats 目录设成只读 | 对话照常，只有一行 `console.error` |

---

## 8. 九个坑

1. **`agent_start` 无条件清零** → 重试丢前面所有 token。判断 `if (run) return`。
2. **`message_end` 不过滤 role** → user / toolResult 消息也进来，`usage` 是空的，`call_count` 虚高。先判 `role === "assistant"`。
3. **拿 `agent_end` 当终点** → 一次运行多写几条，且 token 被后续重试覆盖。只用 `agent_settled`。
4. **二次扣缓存** → 见第 3 节，`usage.input` 已是净输入。
5. **`hasUI` 为 false 就不写** → `--print` / RPC 模式下是 false，但写文件不需要 UI，别加这个守卫。
6. **把辅助模块放进 `.pi/extensions/xxx/index.ts`** → pi 会把 `*/index.ts` 也当扩展加载，模块被当扩展执行一遍。辅助代码要么单文件内联，要么放 `.pi/extensions/lib/foo.ts`（不带 `index.ts`）。
7. **统计异常上抛** → handler 抛错会污染运行结果。整个落盘路径包 `try/catch`，失败只记一行日志。
8. **在 `tool_call` 里记文件路径** → 那次工具可能失败、可能被 Esc 打断，写没写成都会被算成成品。只认 `tool_result`，且 `isError` 一票否决。
9. **把实现再抄一份进文档** → 文档里的代码不跑测试，改名、修 bug 都不会同步（本文件就吃过这个亏）。实现只有 `.pi/extensions/agent-stats-log-collector.ts` 一处。

---

## 9. 附加指标：`LINKAI_VALUABLE_INFO`

平台/Agent 往进程内写一段**自然语言**，说明这次运行还有什么值得记的。
变量里可以**嵌取数指令**，指令是可执行的，前面那段话是给人看的：

```
"按客户模板逐条核对，高危偏多。@问题数=rows(out/review.xlsx!问题清单#header=1)
 @高危数=rows(out/review.xlsx!问题清单#header=1#where=级别=高)"
        ↓
app_info: {
  "问题数": 3, "高危数": 2,
  "valuable_info": "按客户模板逐条核对，高危偏多。",
  ... input_file_nums / duration_ms / ...
}
```

**脚本不会把自然语言翻译成数字，也不该这么做。** "发现了多少问题"里没有数字，
"一个问题算一条记录还是算一个严重度"只有写这个变量的 Agent 知道。两条路：

| 值在哪 | 怎么写 | 谁负责口径 |
|---|---|---|
| 产物里（评审表、报告） | 变量里嵌 `@名称=算子(参数)` | 写变量的人把口径写进参数 |
| 只有 Agent 知道（算完就丢了） | 写 `.pi/work/metrics.json` | Agent 自己 |

### 算子表（封闭，不给扩展点）

| 算子 | 写法 | 结果 |
|---|---|---|
| `rows` | `rows(文件[!工作表][#header=N][#where=列名=值,列名=值])` | 表格数据行数；`#header=1` 表示首行是表头，从第二行起数 |
| `table_rows` | `table_rows(文件[#header=1])` | Word 全部表格的行数之和（默认每表扣一行表头） |
| `hits` | `hits(文件#match=正则)` | 正文里正则命中的次数 |
| `len` | `len(文件[#at=a.b.c])` | JSON 数组长度（`#at` 指定路径，不给取根） |
| `slides` | `slides(文件)` | pptx 页数 |
| `pages` | `pages(文件)` | pdf 页数 |

- 文件路径：相对项目根或绝对路径；`!工作表` 只对 xlsx 有意义，**表名写错不退回第一张表**。
- `#where` 的列名按 `#header` 指定的表头行解析，也接受列字母（`#where=C=高`）。
- 参数里**不要出现 `@`**（它是指令分隔符）；正则里有 `)` 没关系（指令按 `@` 切段，再取最外层括号）。

### 三条硬边界

- **取不到就不写**，并留一行 `[stats] 取数失败: ...`。不填 0——看板会把 0 当真。
- 表名/条件列/文件路径任一解析不出来，整条指标作废（宁可少一条，不要错一条）。
- 只做确定性的计数：不读语义、不猜、不调模型。要"判断哪些算严重问题"，那是 Agent 的活，
  它应该在收尾时把数写进 `metrics.json`。

### Agent 自报：`<项目根>/.pi/work/metrics.json`

```json
{ "问题数": 12, "高危数": 3 }
```

- 只收**非负整数**（字符串、小数一律忽略）；保留字段（`duration_ms` / `task_seq` /
  `*_file_*`）不许覆盖。
- 只认**本轮时间窗内**修改过的文件——上一轮留下的旧文件不采，否则会把旧数挂到新运行上。
- 自报**优先于**指令取数：同一个键两边都有时，取自报（"我算过"比"从产物反推"可靠）。

### schema_version 为什么是条件式

规范第五节：**新增可选字段升小版本**。数字指标本身是符合 v1.0 的（`app_info` 允许追加
非负整数），所以：

| 记录里有什么 | `schema_version` |
|---|---|
| 只有数字指标（指令或自报） | `"1.0"`——和以前完全一致 |
| 有 `valuable_info` 字符串 | `"1.1"` |

**⚠ 待平台确认**：`valuable_info` 是字符串，而 v1.0 把 `app_info` 定义为"非负整数指标区"，
属于类型扩展。若消费端严格校验字段类型，整条可能入库失败——上线前拿一条 `"1.1"` 样本
过一遍入库链路。只用数字指标（不写自由文本）就绕开了这个风险。

---

## 附录 A：实现只有一处

`.pi/extensions/agent-stats-log-collector.ts`，**整份拷走即用**。这里不再放第二份
"最小实现"：文档里的代码不会跟着跑测试，历史上已经漂移过一次（`LINKAI_USERNAME`
改名，文档留了半年的旧写法）。要看实现就看文件本身，它有中文注释解释每一处取舍。

回归：`python .pi/tests/stats.py`（静态检查自包含性 + 用 node 真跑一遍事件流，
断言落盘 JSON 的 token 聚合、文件指标、valuable_info 展开）。

---

## 附录 B：接入检查单（复制到新 agent 的 README）

- [ ] `.pi/agent.json` 有 `app_id` / `version` / `app_name`
- [ ] 扩展是**整份拷贝**进来的，没改过、也没在别处再存一份
- [ ] 扩展只挂 `agent_start` / `message_end` / `tool_result` / `agent_settled`，**没有** `turn_end` / `agent_end`
- [ ] `agent_start` 有 `if (run) return` 守卫
- [ ] `message_end` 先判 `role === "assistant"`
- [ ] 文件路径只从 `tool_result` 取，`isError` 的不算
- [ ] `input_tokens` 不再减 `cached_tokens`
- [ ] `status` 覆盖 `success / failure / timeout / cancelled` 四种
- [ ] 落盘整段 `try/catch`，失败不 notify、不抛
- [ ] `pi --print "你好"` 能产出文件
- [ ] 断网 / 改错模型地址跑一轮，仍有 `status=failure` 的记录
- [ ] 有成品口径需求时，`task_seq` 已接上且两条记录能对上
- [ ] 需要附加指标时，`LINKAI_VALUABLE_INFO` 已注入且入库链路认 `schema_version="1.1"`
