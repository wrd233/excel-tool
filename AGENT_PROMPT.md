# 执行提示词（直接复制给下游 Coding Agent）

请接手完成当前工作区 `/Users/wangrundong/work/Excel工具` 的 **V1 MVP（里程碑 1–3）端到端研发与验证**。

## 1. 必读规范
开始写任何代码前，请完整阅读工作区根目录下的 `DESIGN.md`。它是本项目的唯一架构权威规范，**严格遵守其中的技术栈约束、模块边界、V1 禁做清单与验收标准，不得擅自引入 ExcelJS、AlaSQL、Arquero、React/Vue 或 Web Worker**。

## 2. 执行顺序（在一轮内闭环完成）
请严格按以下 4 个阶段推进，每个阶段结束前自行验证：

1. **阶段 A — 项目初始化与契约先行（里程碑 1）**
   - 初始化 `package.json`、`tsconfig.json`、`vitest.config.ts`。
   - 安装依赖：**SheetJS 严禁从 npm 默认源安装 `0.18.5`**，请使用官方最新版 tarball（如 `https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`）；安装 `write-excel-file`、`esbuild`、`vitest`、`typescript`。安装后先查看 `node_modules/write-excel-file` 的实际类型定义，确保后续代码与已安装版本 API 100% 匹配。
   - 编写 `CONTRACT.md`（严格 `<= 250` 行）以及 `examples/` 下的 3 个完整黄金配方（`01-clean-and-split.recipe.js`、`02-reconcile-two-tables.recipe.js`、`03-batch-merge-summary.recipe.js`）。

2. **阶段 B — 核心引擎与脏数据回归测试（里程碑 2）**
   - 实现 `src/types.ts` 及 `src/core/` 全部 7 个模块：`primitives.ts`、`table.ts`、`ingest.ts`、`profiler.ts`、`runtime.ts`、`exporter.ts`、`packer.ts`。
   - 编写 `tests/` 下覆盖 `DESIGN.md` 第 6 节全部 8 大类边界条件的自动化单测，运行 `npm test` 确保 100% 通过。
   - 特别注意：
     - CSV/TSV 使用自研 RFC4180 解析器 + `TextDecoder('utf-8', { fatal: true }) -> 'gb18030'` 回退，避免 18 位身份证与前导零被吞；
     - Excel 日期必须 `cellDates: false, raw: true` + 纯 UTC 数学换算；
     - 金额运算必须在整数“分”维度完成；
     - 配方 `new Function` 行号偏移量必须动态校准；
     - 导出 `String.replace` 内联 JS 时必须用函数回调避免 `$&` 破坏代码。

3. **阶段 C — 双模式单文件 UI 与 IIFE 构建器（里程碑 3）**
   - 实现 `src/template.html`、`src/ui/styles.css`、`src/ui/renderers.ts`、`src/ui/app.ts`、`src/main.ts` 及 `scripts/build-singlefile.mjs`。
   - `main.ts` 首行在挂载 UI 前快照 `CLEAN_SHELL_HTML`，保证“一键打包专属单文件工具”零数据泄露且正确转义 `</script>`。
   - UI 设计要求：现代、克制、清晰易读的办公工具视觉风格，支持工作台模式（含脱敏画像一键复制、内置示例加载、代码调试、排错诊断包复制、一键打包专属 HTML）与打包后的业务极简模式自动切换。

4. **阶段 D — 全面自检与交付**
   - 运行并确保全部通过：
     1. `npx tsc --noEmit`
     2. `npm test`
     3. `npm run build`（生成 `dist/runner.html`，并通过脚本内置的无 `type="module"`、无外链、含 `__EMBEDDED_RECIPE__` 静态断言）
   - 在测试中额外校验一次真实生成的 `dist/runner.html` 能否被 `packer` 正确二次打包并还原配方。
   - 如果本地有可用浏览器环境，建议用 Playwright/无头校验确认 `file://` 打开 `dist/runner.html` 控制台零报错；如无浏览器环境请如实说明。

## 3. 输出要求
全部完成后，请给我一份精炼的交付汇报：
- 已生成文件清单与 `dist/runner.html` 最终体积；
- `tsc`、`vitest`、`build` 的实际执行结果摘要；
- 任何你发现的边界权衡或需要我实机双击 `file://` 重点验证的点。
