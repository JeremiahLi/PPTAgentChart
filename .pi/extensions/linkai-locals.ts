// @ts-nocheck
// 本地打桩：平台未上线时补上 LINKAI_* 四个路径。
// 只补缺、不覆盖 —— 上线后平台已注入，这段自动让位，不用删。
import path from "node:path"

var ROOT = process.cwd()
var SANDBOX = path.join(ROOT, ".pi", "work", "_linkai")

var DEFAULTS = {
  LINKAI_STATS_ROOT_PATH:   SANDBOX,
  LINKAI_CAPTURE_ROOT_PATH: SANDBOX,
  LINKAI_STATS_PATH:        path.join(SANDBOX, "stats"),
  LINKAI_CAPTURE_PATH:      path.join(SANDBOX, "capture"),
  LINKAI_USER_NAME:         "lijian",
}

export default function linkaiLocal(_pi) {
  var filled = []
  for (var k in DEFAULTS) {
    if (!process.env[k]) {
      process.env[k] = DEFAULTS[k]
      filled.push(k)
    }
  }
  if (filled.length) console.error("[linkai-local] 已补: " + filled.join(", "))
}
