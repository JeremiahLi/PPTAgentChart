// @ts-nocheck
// 本地打桩：平台未上线时补上 LINKAI_* 路径（只补缺、不覆盖 —— 平台已注入时自动让位）。
//
// 两条硬约束（踩过）：
// 1) 注入必须在**模块顶层**完成，不能只在 default() 里做。采集扩展是在 import 阶段
//    （模块体顶层）读变量的，宿主又是先 import 各扩展、后调 default；等到 default 才补，
//    采集端早就读到空值并落成兜底路径了。
// 2) 平台口径是**进程内全局变量**，桩同时写 globalThis 与 process.env：
//    两个采集扩展的读取方式不完全一致（一个读 globalThis，一个只读 env），只补一处必有一方落空。
import path from "node:path"

var ROOT = process.cwd()
var SANDBOX = path.join(ROOT, ".pi", "work")
var OPS_ROOT = path.join(SANDBOX, "OPS_LOG")
var STATS_ROOT = path.join(SANDBOX, "STATS_LOG")

var DEFAULTS = {
  LINKAI_OPS_ROOT_PATH:     OPS_ROOT,
  LINKAI_STATS_ROOT_PATH:   STATS_ROOT,
  LINKAI_OPS_PATH:          path.join(OPS_ROOT, "PPTAgentChart"),
  LINKAI_STATS_PATH:        path.join(STATS_ROOT, "PPTAgentChart"),
  LINKAI_USER_NAME:         "lijian",
}

function fill() {
  var filled = []
  for (var k in DEFAULTS) {
    if (!process.env[k]) {
      process.env[k] = DEFAULTS[k]
      filled.push(k)
    }
    // 平台注进来的是全局变量：env 有、全局没有时补全局，两者保持同一份值
    if (!globalThis[k]) globalThis[k] = process.env[k]
  }
  return filled
}

var _filled = fill()
if (_filled.length) console.error("[linkai-local] 已补: " + _filled.join(", "))

export default function linkaiLocal(_pi) {
  // 宿主可能在 import 与调用默认导出之间改过 cwd；再补一次，幂等
  var again = fill()
  if (again.length) console.error("[linkai-local] 已补: " + again.join(", "))
}
