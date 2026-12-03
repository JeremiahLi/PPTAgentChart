# PPTAgentChart运行上报规范 v1.0



## 一、三条硬规则

1. **每次运行一条，失败也报。** 以「运行开始」为触发点，**不以「产出文件」为触发点**。失败运行没有输出文件，若不报，收上来的样本全是成功数据，失败率和告警都是假的。
2. **一次运行一个 `log_id`。** 用于去重、串联日志。推荐 UUIDv7（RFC 9562，时间有序、入库索引局部性好）；拿不到 v7 时用 v4 也可，不要因此卡住接入。`log_id` 内嵌时间戳也不能替代显式上报的 `started_at`。
3. **`llm` 是本次运行所有调用的聚合。** `call_count` 记调用次数；tokens 三项均为求和，不是单次调用的值。

## 二、字段清单

| 分组 | 字段 | 类型 | 必选 | 说明 |
| --- | --- | --- | --- | --- |
| 运行 | `schema_version` | string | 是 | 固定 `"1.0"`，字符串。变更规则见第五节 |
| 运行 | `log_id` | string | 是 | 一次运行唯一 ID，推荐 UUIDv7；已有 OTel 时复用 trace_id；标准小写横线格式 |
| 运行 | `started_at` | string | 是 | 统一显示为北京时间，如 `2026-11-27 14:12:00` |
| 应用 | `app_id` | string | 是 | 应用唯一标识；首选从项目的.pi\agent.json取，次选进程内全局变量LINKAI_APP_ID取 |
| 应用 | `app_version` | string | 是 | 应用版本号；首选从项目的.pi\agent.json取，次选进程内全局变量LINKAI_APP_VERSION取 |
| 应用 | `app_name` | string | 否 | 展示用名称；首选从项目的.pi\agent.json取，次选进程内全局变量LINKAI_APP_NAME取 |
| 应用 | `app_type` | string | 是 | 枚举，固定为 `agent` |
| 用户 | `user_id` | string | 是 | 终端用户 ID，进程内全局变量LINKAI_USER_NAME取 |
| 结果 | `status` | string | 是 | 枚举 `success`/`failure`/`timeout`/`cancelled` |
| 结果 | `error` | string | 否 | 简短错误摘要，≤500 字符；不放堆栈或个人信息 |
| LLM | `llm.llm_name` | string | 是 | 模型标识，按统一清单填写，如 `openai/gpt-4o` |
| LLM | `llm.llm_version` | string | 是 | 模型版本/快照，如 `2024-08-06` |
| LLM | `llm.call_count` | integer | 是 | 调用次数；失败且未发起调用填 0 |
| LLM | `llm.input_tokens` | integer | 是 | 所有调用 input token 求和 |
| LLM | `llm.output_tokens` | integer | 是 | 所有调用 output token 求和 |
| LLM | `llm.cached_tokens` | integer | 否 | 缺省 0；缓存命中求和，不重复计入 input_tokens |
| 应用运行 | `app_info.input_file_nums` | integer | 否 | 输入文件个数，无文件填 0 |
| 应用运行 | `app_info.input_file_pages` | integer | 否 | 输入文件总页数，无文件填 0 |
| 应用运行 | `app_info.input_file_chars` | integer | 否 | 输入资料字数，不是 LLM token |
| 应用运行 | `app_info.output_file_nums` | integer | 否 | 输出文件个数，失败填 0 |
| 应用运行 | `app_info.output_file_pages` | integer | 否 | 输出文件总页数，无输出填 0 |
| 应用运行 | `app_info.output_file_chars` | integer | 否 | 输出资料字数，不是 LLM token |
| 应用运行 | `app_info.duration_ms` | integer | 是 | 运行耗时，整数毫秒；不要上报秒 |

> `app_info` 是开发者自定义指标区：除 `duration_ms` 必填外，其余字段按需上报，涉及时才填。还可追加其他非负整数指标（如 `reviewed_tables`），无需修改 Schema；但不要改动或省略 `duration_ms`。

## 三、最容易搞错的点

- **两组 token 不可相加。** 成本只按 `llm.*` 计算；`app_info.*_chars` 只表示资料规模，不计成本。
- **`cached_tokens` 不重复计入 `input_tokens`。** 两处是并列关系，不是包含关系。
- **文件与评审类字段是可选的。** 没有文件、没有评审动作时直接不报这些字段；报了就按实际值填，不要为了凑字段而填 0，也不要省略 `app_info` 对象本身。
- **`duration_ms` 必填且单位是毫秒。** 不要上报秒，避免亚秒运行记成 0。
- **`error` 可选且限长。** 完整堆栈和用户输入中的个人信息不要写进来。

## 四、示例

成功记录（含自定义指标）：

```json
{
  "schema_version": "1.0",
  "log_id": "7f3c9e2a-1b4d-4f8a-9c11-2e6d8a0b5c33",
  "started_at": "2026-11-27 14:12:00",
  "app_id": "PPTAgentChart",
  "app_version": "1.3.0",
  "app_name": "图表化PPTAgent",
  "app_type": "agent",
  "user_id": "u_10086",
  "status": "success",
  "llm": {
    "llm_name": "openai/gpt-4o",
    "llm_version": "2024-08-06",
    "call_count": 3,
    "input_tokens": 12500,
    "output_tokens": 3200,
    "cached_tokens": 4000
  },
  "app_info": {
    "input_file_nums": 2,
    "input_file_pages": 18,
    "input_file_chars": 24600,
    "output_file_nums": 1,
    "output_file_pages": 4,
    "output_file_chars": 5200,
    "duration_ms": 45320
  }
}
```

失败记录（没有输出文件，仍然上报；输出文件相关字段直接不报）：

```json
{
  "schema_version": "1.0",
  "log_id": "b21d0f44-8a3e-49c1-9f02-7c5a61de0b18",
  "started_at": "2026-11-27T14:15:03 08:00",
  "app_id": "data-check-workflow",
  "app_version": "0.9.2",
  "app_type": "workflow",
  "user_id": "u_10087",
  "status": "failure",
  "error": "step3: upstream API 504",
  "llm": {
    "llm_name": "deepseek/deepseek-chat",
    "llm_version": "v3",
    "call_count": 1,
    "input_tokens": 830,
    "output_tokens": 0,
    "cached_tokens": 0
  },
  "app_info": {
    "input_file_nums": 1,
    "input_file_pages": 3,
    "input_file_chars": 4100,
    "duration_ms": 6120
  }
}
```

## 五、版本与兼容

- `schema_version` 是字符串，不要写成数字 `1.0`——部分语言序列化后变成 `1`，按数值比较会解析错。
- 新增可选字段：升小版本（`1.0` → `1.1`）。
- 删除字段、改类型、改必选性、改枚举含义：升大版本（`1.0` → `2.0`）。
- 消费端按主版本路由解析。
- 本次字段调整（原 `io_info` 并入 `app_info`、部分字段改为可选、新增评审类字段、`run_id` 改名为 `log_id`）按上述规则属于破坏性变更；若已有 v1.0 数据入库，应升为 `2.0` 并同步改名 Schema 文件。本文按尚未上线处理，暂保持 `1.0`。

## 六、文件与格式

- 上报文件：`agent-stats-{app_id}-{YYYYMMDD-HH-mm-ss-SSS}.json`，**一次回答一个文件，文件内一条记录**。日志保存位置为进程内全局变量`LINKAI_STATS_PATH`。
- `app_id` 拼进文件名前需规范化：只允许 `[a-z0-9-]`，大写转小写，空格、`/` 等替换为 `-`；规范化只影响文件名，字段值仍用原始 `app_id`。

