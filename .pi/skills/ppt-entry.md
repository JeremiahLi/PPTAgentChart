---
name: ppt-entry
description: 把文档/思路做成演示文稿 —— 先定写作方向（研讨型/汇报型），再走渲染工作流。流程只在本文件。
---

# 做演示文稿

用户说「做 PPT / 演示文稿 / 汇报材料 / 研讨材料」时触发本技能。

**流程只在本文件。** 不要到别的技能里再找一套步骤。

| 要写什么 | 读哪份 |
|---|---|
| 版式何时用、质量铁律、配色与卡片、图标 | `ppt-common` |
| 研讨型能不能删论据 | `ppt-seminar`（默认） |
| 汇报型怎么砍、每页几条证据 | `ppt-briefing` |
| 页数提醒线、图表占比、warning 是否必须归零 | `.pi/briefs/<方向>.yaml` 的 `check` / `speed` |

两个方向**二选一**。生成时不要读 `pitfalls.md`、`deploy.md`、`.pi/docs/archive/`。

## 三个维度：用户没提就用默认值

不要把三个问题挨个问一遍。只有用户的话里出现下表这些词，才切换对应维度。

| 维度 | 默认值 | 换成 |
|---|---|---|
| **类型** `--brief` | 研讨型 `seminar` | 汇报型 `briefing` |
| **风格** `--style` | 经典藏青 `style-harness` | 深蓝商务 / 明亮宣讲 / 墨绿战略 / 紫灰科技 |
| **速度** `--speed` | 快 `fast` | 慢 `slow` |

| 用户的话 | 类型 | 风格 | 速度 |
|---|---|---|---|
| 研讨 / 一起过一遍 / 逐条讨论 / 评审 / 别漏内容 | `seminar` | | |
| 汇报 / 给领导看 / 结论先行 / 五分钟讲完 / 摘要 | `briefing` | | |
| 深蓝 / 正式 / 稳一点 / 对上汇报 | | `blue-business` | |
| 亮一点 / 宣讲 / 培训 / 对外交流 | | `bright` | |
| 绿色 / 战略 / 能源 / 可持续 | | `forest` | |
| 科技感 / 产品方案 / 技术平台 | | `violet-tech` | |
| 仔细点 / 要评审 / 别出错 / 大纲过目 | | | `slow` |

欢迎面板编号与词语同权：1/2 = seminar/briefing，3–7 = 五套风格（3 是默认藏青），8/9 = slow/fast（9 是默认）。没报的维度仍用默认值。

风格已绑定卡片。只有用户明确说「卡片换成描边的 / 带色条的」才加 `--card`。配色表在 `ppt-common`。出图命令把三个维度写在命令行上。

## 速度档

两档跑**同一套检查**。快档少的是打断和回炉，不是检查项。

| | 快 `fast`（默认） | 慢 `slow` |
|---|---|---|
| 打断用户 | 不打断 | 只在评审大纲时一次 |
| 大纲给用户过目 | 不要，直接写页出成品 | 要。页数 / 拆分 / 换类型并进这一次问完 |
| 覆盖度 `--source` | 必跑 | 同样跑 |
| warning | 同类折成一条，不要求归零 | 逐条归零（`RESULT ok=false, reason=warnings_not_zero`） |
| 回炉 | ≤1 轮，只改 error | ≤3 轮，按报告自己改，不问用户 |
| `--notes` | 不加 | 开（`--no-notes` 可关） |

不做骨架预览（`--from-outline` 再渲一版给自己看）。页序以 `outline.json` 为准。

页数超限（研讨 50 / 汇报 30，见 yaml 的 `askAbove`）只在慢档并进大纲那一次问完。快档不打断，按资料量写完。出图后不要再开一轮问答。

## 流程

不确定做到哪了：`python .pi/cli.py`（不带参数）。下一步以它打印的命令为准。打印出来的 build 命令带 `--speed fast`。用户要慢档时，只把 fast 改成 slow。

**成败看末行 `RESULT` 的 `ok` 和 `errors[].code`，不看退出码。** 校验拦截、上游过期是检查在工作，不是命令坏了。`ok=false` 就按 `hint` 做下一步。**不要为了读懂报错去翻 `cli.py` / `engine/` 源码。**

每次 `analyze` 换一份源文件，产物改写到新的 `.pi/work/runs/<名称>/`。`status` 第一行是当前任务。上一份留在原目录，不要去收拾它的过期状态。写页、改分析表都用 `RESULT` 里的 `work` 路径。

源文件没变时再跑 `analyze` 不会重切骨架。源文件变了才会重切，并按「章节 + 模块」保留已经写上的结论和缺口。分析表只是补过内容时，跑 `outline`，不要跑 `analyze`。

```bash
python .pi/cli.py analyze <源文件.docx|.md> --title "主题"
# 补当前任务目录里 analysis.md 的「核心结论 / 缺口」两列（在现文件上小步 edit）
python .pi/cli.py outline --title "主题" --brief seminar
# 快档不要停。慢档才把大纲给用户过目，通过后再往下
python .pi/cli.py budget
# 写当前任务目录里 slides/NN-batch.json（一个文件 5-8 页）
python .pi/cli.py build -o .pi/out/主题.pptx \
    --brief seminar --style style-harness --speed fast
```

`--speed fast` 不能省。引擎没收到这个参数时按慢档处理（大纲过目、warning 归零）。

`.docx` 的去修订和抽图由 `analyze` 做完，不要自己解析，也不要另跑 `docx_in`。EMF/WMF 用 `figure` 原样嵌入，规则在 `ppt-common`。

### 1. 补分析表

骨架已有章节 / 模块 / 论据 / 数字。只补「核心结论」「缺口」：

- 一行一个模块。可以改名，**不要删掉要上页的模块**（覆盖度按这张表核对）。
- 结论是判断句。论据保留数字、口径、限定条件。
- 缺口没有就写 `无`；有就写缺什么、找谁要。
- **在骨架文件上逐处 edit，禁止整段重写或一次性写盘。**

### 2. 大纲

`outline.json` 里每页有版式、标题、以及模块怎么合并的记录。标题是判断句，并能在分析表某一行找到依据。

快档不要在这里停，直接跑 budget。慢档停一次给用户看，问完一路做到交付，中间不再问。同一份文档没变、要复用上次大纲时，才用 `plan --check-cache`（单步调试，不是主路径）。

### 3. 预算，然后按批写页

```bash
python .pi/cli.py budget
```

写当前任务目录里的 `slides/NN-batch.json`（路径见 `RESULT` 的 `work`），内容是**页数组**，一个文件 5–8 页（约 12–20KB）。模型开始截断就降到 3–4 页。一个文件只装一页也能渲染，但 40 页就会变成 40 次往返。

- 写每一批前只读预算里这几页：先定条目数再写，定完别改；各字段写到预算目标的 **80～90%**，不低于密度下限。字数上限以预算和校验报错为准，不要背技能里的数字。
- 素材只从 `analysis.md` 取。写页时不要重读原文；缺了某一节再回去查那一节。
- 版式怎么选、铁律、图标在 `ppt-common`。范例不要整份预读：用到某个版式、又拿不准写法时，再读 `examples/` 里那一页。
- 不要写 `deck.json`，除非要 `--keep-deck`。slides 文件是单页对象或页数组，没有 `slides` 外层键。

### 4. 出图与回炉

`build` = 合并 + 质检 + 渲染 + 字体自检。`--source` 不用写，`analysis.md` 在就自动带上。丢了的数字和模块必须加页补回。

改完页想先看红线：`python .pi/cli.py check`。它只列出有问题的页（文件、第几项、字段）。只改那一个 batch，不要把完整报告再读进上下文。`--full-report` 才打印全文。不要另存 `qc_report.txt`。`--only 3,7` 只用于看版式，交稿必须整份渲染。

回炉按 `issues` 里点名的文件和字段，**一次改完**再重跑。慢档最多 3 轮，快档最多 1 轮且只改 error。

## 改 JSON 的纪律

- edit 的原文必须来自刚读过的文件。连续两次对不上就停下重读，不要猜。
- 禁止用 `python -c` / heredoc 改 JSON。
- `panel_2col` 的 points 是字符串数组，`statement` 的 points 是 `{label,text}`。

## 交付

给出 pptx 路径、本份的三个维度、每页一句（页码 / 版式 / 标题）。

研讨型另附落点表：分析表每一行落在第几页。缺口列有内容的，列出还缺什么、找谁要。

慢档交付时 warning 必须是 0。快档要写明还有几条 warning 未处理。

## 边界

- 出图只走 `.pi/cli.py`。不要手写 python-pptx / OOXML / HTML→pptx。
- 不要改任务目录里的 `state.json`。要硬闯用 `--force`，`RESULT` 里会留下 `forced: true`。
- 旧路径 `src/ppt/`、`.pi/renderer/`、`python -m engine.…` 已删除。模块调试用 `python .pi/cli.py run engine.<模块>`。
