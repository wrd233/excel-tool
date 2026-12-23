# 纯离线 Excel 定制化处理底座（V1）工程设计文档

> **文档定位**：本设计文档覆盖 **里程碑 1（契约与黄金配方）+ 里程碑 2（核心引擎与回归测试）+ 里程碑 3（单文件离线 UI 与专属工具打包器）** 的全部架构决策、模块契约、边界约束与验收标准，供执行 Agent 一次性端到端落地实现。

---

## 1. 目标与硬性约束

### 1.1 核心形态
构建一个 **纯本地、纯离线、单 HTML 文件（`dist/runner.html`）** 的 Excel 定制化处理底座：
- **厚底座（Runtime）**：固化文件读取、编码探测、脏数据防御、脱敏结构画像生成、微 DSL 执行、异常分流、对账审计、带基础样式的 `.xlsx` 导出，以及**将底座+指定配方打包为独立专属单文件工具**的能力。
- **薄配方（Recipe）**：由外部 Agent 依据 `CONTRACT.md` 极速生成的几十行受限 JavaScript 脚本，粘贴或导入底座即可执行，也可一键打包成 `<任务名>_专用工具.html` 发给非技术同事双击即用。

### 1.2 硬性环境约束（不可违背）
1. **绝对零运行环境依赖**：最终交付物 `dist/runner.html` 及打包出的 `<任务名>_专用工具.html` 均为**单个独立 HTML 文件**，双击即可在浏览器运行，不依赖任何本地 server、Node.js、Python 或外链资源。
2. **完全断网与 `file://` 协议兼容**：
   - 严禁任何 CDN 链接、外链字体、外链脚本或 `fetch()` 外部请求。
   - **严禁输出 `<script type="module">`**，必须构建为**经典 IIFE `<script>` 并内联在 `</body>` 之前**，保证在 Chrome、Edge 及 360 极速内核的 `file://` 协议下 100% 正常双击打开。
   - 不依赖 `localStorage` 作为主存储（对 `localStorage` 的任何读写必须 `try/catch` 降级，因为 `file://` 下部分浏览器会抛出 `SecurityError` 或不持久化）。
3. **体积与性能**：`dist/runner.html` 总体积尽量控制在 **1.2MB 以内**（硬上限 2MB）；支持 3~5 万行表格流畅处理，预览区强制截断前 100 行防止 DOM 卡死。

### 1.3 V1 严格范围边界（禁止越界）
- ✅ **要做**：
  - `.xlsx` / `.xls` / `.csv`（UTF-8 & GB18030）/ 伪 `.xls`（HTML/XML/TSV 改后缀）读取
  - 多文件批量上传（`multiple: true`）与行级来源溯源（`_file` / `_sheet` / `_row`）
  - 脱敏表结构画像一键复制（供 Agent 写配方）
  - 极薄自研不可变 `Table` 微 DSL（12~15 个正交原语）+ 金融/日期/键归一化原语
  - 异常收集与自动生成 `异常排查` Sheet + 对账审计卡片 + Agent 友好报错诊断包
  - 带专业可读样式的新 `.xlsx` 导出（冻结首行、表头底色加粗、边框、列宽自适应、条件高亮、长数字强制文本防科学计数法）
  - 双模式单文件 UI（工作台模式 + 打包后的业务极简模式）+ 无数据泄露的一键打包器
- ❌ **V1 坚决不做（禁止引入）**：
  - 禁止引入 ExcelJS、AlaSQL、Arquero、DuckDB-WASM
  - 禁止引入 React / Vue / Angular / AntD / ElementUI / Tailwind CDN 等重型框架
  - 禁止实现“公司复杂原模板无损回填”（V1 只导出干净的新 `.xlsx`）
  - 禁止引入内联 Web Worker（用 Map 索引 $O(N)$ Join + 分步 `setTimeout` 让出主线程 + 预览截断 100 行代替）

---

## 2. 技术栈与工程结构

### 2.1 依赖清单
| 用途 | 选型 | 关键说明 |
| :--- | :--- | :--- |
| 语言与类型检查 | `typescript` (`strict: true`) | 全项目强类型 |
| 单文件打包器 | `esbuild` + 自研 `scripts/build-singlefile.mjs` | 将 TS 打包为单份 IIFE JS，将 CSS 内联进 `src/template.html`，彻底规避 Vite ESM `type="module"` 在 `file://` 下的坑 |
| 单元测试 | `vitest` | 覆盖全部内核模块、脏数据边界、配方执行与打包完整性 |
| Excel 读取引擎 | **SheetJS 官方最新版社区版**（`>= 0.20.x`） | **严禁**直接 `npm i xlsx`（npm 默认源为停更且有 CVE 的 `0.18.5`）。使用官方 tarball：`npm i --save https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`（若网络受限无法拉取 CDN，必须在最终报告中明确说明） |
| Excel 样式写出 | `write-excel-file` | 纯浏览器、零 Node polyfill、约 60KB，支持多 Sheet、冻结窗格、表头样式、边框、列宽、文本/数字格式。**写代码前必须先查阅 `node_modules/write-excel-file` 的实际类型定义（`index.d.ts`）确保 API 调用完全匹配已安装版本** |

### 2.2 推荐目录结构
```text
.
├── CONTRACT.md                     # 【里程碑1】写给未来 Agent 的配方开发契约（<= 250行）
├── examples/                       # 【里程碑1】3个可直接运行的黄金配方（同时供 UI 内置示例与测试验证）
│   ├── 01-clean-and-split.recipe.js        # 单表清洗 + 合并单元格填充 + 按条件拆多Sheet
│   ├── 02-reconcile-two-tables.recipe.js   # 双表财务对账 + 金额定点比较 + 异常分流
│   └── 03-batch-merge-summary.recipe.js    # 多文件批量合并 + 分组汇总 + 来源溯源
├── src/
│   ├── types.ts                    # 全局共享类型定义
│   ├── core/
│   │   ├── primitives.ts           # 办公/金融原语：money/eqMoney/addMoney/subMoney/num/date/key/str
│   │   ├── table.ts                # 极薄不可变 Table 类（12~15 个正交原语）
│   │   ├── ingest.ts               # 文件魔数嗅探、UTF-8/GB18030解码、SheetJS读取、合并单元格展开、表头清洗
│   │   ├── profiler.ts             # 脱敏表结构画像生成器（输出 Markdown）
│   │   ├── runtime.ts              # 配方解析、受限执行、行号校准报错器、异常收集、对账审计统计
│   │   ├── exporter.ts             # write-excel-file 封装层（样式、列宽、冻结、长数字文本保护、公式注入防御）
│   │   └── packer.ts               # 干净 HTML 模板快照替换与专属单文件打包器
│   ├── ui/
│   │   ├── app.ts                  # 双模式 UI 控制器（工作台模式 / 业务极简模式）
│   │   ├── renderers.ts            # 轻量纯 DOM 渲染组件（上传卡、参数表单、审计卡片、100行预览表、错误诊断面板）
│   │   └── styles.css              # 现代清爽办公风原生 CSS（不依赖外链字体/图标）
│   ├── template.html               # 单文件 HTML 骨架（含内联占位符与 __EMBEDDED_RECIPE__）
│   └── main.ts                     # 入口：首行即快照 CLEAN_SHELL_HTML，随后挂载 UI
├── scripts/
│   └── build-singlefile.mjs        # esbuild 构建脚本 -> 生成 dist/runner.html
├── tests/
│   ├── primitives.test.ts          # 金融精度、日期序列号、键归一化测试
│   ├── ingest.test.ts              # 脏数据读取测试（GBK CSV、伪xls、非首行表头、合并单元格、多文件）
│   ├── table-runtime.test.ts       # Table API、3个黄金配方端到端运行、行号报错、0%匹配审计告警
│   ├── profiler.test.ts            # 脱敏规则与 Markdown 画像结构测试
│   ├── exporter.test.ts            # 导出 Blob 有效性、重读校验（Sheet名/长数字类型/公式防御）
│   └── packer.test.ts              # 单文件打包零数据泄露、</script>转义、二次解析还原测试
├── dist/
│   └── runner.html                 # 最终构建产物（可直接双击运行）
├── package.json
└── tsconfig.json
```

---

## 3. 里程碑 1 详细设计：`CONTRACT.md` 与黄金配方规范

`CONTRACT.md` 是**直接粘贴给未来编写配方的 Agent 看的唯一契约文档**，必须满足以下硬要求：
- **篇幅严格控制在 250 行以内**（高信噪比，避免废话稀释模型注意力）。
- **API 极简且全量具名对象传参**（禁止多位置布尔参数）。
- **必须包含**：配方顶层结构、`ctx` 办公原语、14 个 `Table` 原语速查表、导出配置说明、**5 条红线禁令**、**3 个完整黄金配方范例**。

### 3.1 配方顶层结构（Recipe Schema）
配方是一段调用全局 `defineTask(spec)` 的 JS 脚本（支持纯注释和局部辅助函数）：

```js
defineTask({
  name: "月度台账对账与异常分流",
  description: "核对主台账与财务实收表，输出平账/差异明细与未匹配异常行",
  inputs: [
    {
      key: "main",                // ctx.table("main") 引用键
      label: "主台账表",           // UI 展示名
      multiple: false,            // 可选，默认 false；为 true 时允许拖入多个同结构文件并自动纵向合并
      sheet: undefined,           // 可选：string | RegExp | number(0-based)，省略时取第一个可见 Sheet
      headerRow: "auto",          // 可选："auto" | number(1-based 行号)，默认 "auto"
      fillMerged: true,           // 可选，默认 true（自动展开纵向/横向合并单元格值）
      requiredCols: ["单号", "金额", "部门"] // 可选，缺失时运行前直接拦截并提示实际列名
    }
  ],
  params: [                       // 可选，底座自动渲染为表单供业务人员调整
    { key: "tolerance", label: "平账容差(元)", type: "number", default: 0 },
    { key: "month", label: "统计月份", type: "text", default: "" },
    { key: "mode", label: "模式", type: "select", options: ["严格", "宽松"], default: "严格" }
  ],
  run(ctx) {
    // 使用 ctx.table / ctx.params / ctx.money / ctx.date / ctx.key / ctx.reject / ctx.exportSheet
  }
});
```

### 3.2 `ctx` 运行时上下文 API（精准冻结清单）
| 方法 / 属性 | 签名与行为 |
| :--- | :--- |
| `ctx.table(key)` | 返回对应输入槽位清洗后的不可变 `Table` 实例 |
| `ctx.params` | 只读对象，包含所有已填参数值（已按 `type` 做好类型转换） |
| `ctx.str(v)` | 安全转字符串：`null/undefined` $\rightarrow$ `""`，其他转 string 并 `trim()` |
| `ctx.key(v)` | **关联键归一化**：转字符串、去首尾空白、去不可见零宽字符（`\u200B`/`\uFEFF`）、纯数字去掉 `.0` 尾部小数，保留前导零（如 `"00123"` 仍为 `"00123"`） |
| `ctx.num(v, fallback = null)` | 宽容数值解析：去除千分位逗号、空格、常见货币符号（`¥`/`￥`/`$`/`元`）、百分号（`"12.5%"` $\rightarrow$ `0.125`）；无法解析时返回 `fallback` |
| `ctx.money(v, fallback = 0)` | **财务安全金额**（单位：元，保留 2 位小数，底层以整数“分”做四舍五入运算规避 IEEE 754 误差）；无法解析返回 `fallback` |
| `ctx.addMoney(a, b)` / `ctx.subMoney(a, b)` | 基于整数“分”精确加减，返回精确到 2 位小数的 `number`（彻底消除 `0.1 + 0.2 = 0.30000000000000004`） |
| `ctx.eqMoney(a, b, tolerance = 0)` | 精确金额比较：`Math.abs(cents(a) - cents(b)) <= Math.round(tolerance * 100)` |
| `ctx.date(v, format = "YYYY-MM-DD")` | 统一日期格式化：支持 Excel 序列号（纯 UTC 数学换算，兼容 1900 闰年 Bug，杜绝时区 1 天/43 秒偏移）、`YYYY/M/D`、`YYYY.M.D`、`YYYY年M月D日`、`YYYYMMDD`、`Date` 对象；非法返回 `""` |
| `ctx.reject(row, reason)` | 将脏数据行或业务异常行收集到底座统一的 `异常排查` 缓冲区（自动附带 `异常原因` 以及该行的 `_file`/`_sheet`/`_row` 溯源信息） |
| `ctx.warn(message)` | 向对账审计面板追加一条人类可读警告 |
| `ctx.exportSheet(name, tableOrRows, options?)` | 注册一个输出 Sheet。`options`: `{ columns?: string[], freezeHeader?: boolean (默认 true), highlightIf?: (row) => boolean, highlightColor?: string, textCols?: string[], moneyCols?: string[] }` |

> 注：如果配方调用了 `ctx.reject(...)` 且最终存在异常行，**且**配方未手动导出名为 `"异常排查"` 的 Sheet，底座在 `run(ctx)` 结束后自动追加一个 `"异常排查"` Sheet，确保异常行绝不静默丢失。

### 3.3 `Table` 不可变微 DSL（严格限制 14 个正交原语）
所有变换方法**均返回新的 `Table` 实例**，绝不原地修改原表或行对象。每行均为普通 JS 对象 `Record<string, any>`，同时通过不可枚举或约定属性保留溯源信息（`_file`, `_sheet`, `_row`，导出默认不输出下划线开头的内部字段，除非用户显式在 `columns` 中列出）。

1. `table.rows()` $\rightarrow$ 返回浅拷贝行数组 `Row[]`（便于降级原生 JS）
2. `table.count()` $\rightarrow$ 返回行数
3. `table.columns()` $\rightarrow$ 返回当前列名数组
4. `table.filter(predicate: (row, idx) => boolean)` $\rightarrow$ 过滤行
5. `table.map(fn: (row, idx) => Row)` $\rightarrow$ 映射新行（自动继承原行溯源信息）
6. `table.select(cols: string[])` $\rightarrow$ 仅保留指定列并按顺序排列
7. `table.rename(mapping: Record<string, string>)` $\rightarrow$ 批量重命名列
8. `table.trimAll()` $\rightarrow$ 对所有字符串单元格做去首尾空白与去零宽字符
9. `table.fillDown(cols: string | string[])` $\rightarrow$ 对指定列向下填充空值（处理分类/分组空行）
10. `table.dropEmptyRows()` / `table.dropFooter(predicate?)` $\rightarrow$ 删除全空行，或删除匹配表尾“合计/总计/小计”特征的行（默认检测首列或任意前两列文本以 `合计`/`总计`/`小计` 开头）
11. `table.dedupe(opts: { by: string | string[], keep?: "first" | "last", onDuplicate?: (dupRow, keptRow) => void })` $\rightarrow$ 按归一化的 `ctx.key()` 去重，支持回调把重复行送进 `ctx.reject`
12. `table.leftJoin(rightTable, opts: { on: string | [string, string], onMatch?: (left, right) => Row, onUnmatched?: (left) => Row | null })` $\rightarrow$ 基于 `Map` 的 $O(N)$ 索引连接（默认使用 `ctx.key()` 归一化键）。返回 `{ matched: Table, unmatched: Table, all: Table }`（若未提供 `onMatch`，默认 `{ ...right, ...left }`；若未提供 `onUnmatched`，原样归入 `unmatched`）。**若输入非空但 `matched` 为 0 行，自动向审计面板记录强警告！**
13. `table.groupBy(opts: { by: string | string[], agg: Record<string, (rows: Row[]) => any> })` $\rightarrow$ 分组聚合，返回每个分组一行的新 `Table`
14. `table.sort(opts: { by: string, dir?: "asc" | "desc", numeric?: boolean })` $\rightarrow$ 排序（返回新表）
15. *(辅助)* `table.split(keyFn: (row) => string)` $\rightarrow$ 按组名拆分为 `Record<string, Table>`（用于一键按部门/状态拆多 Sheet）
16. *(静态/实例)* `table.concat(otherTable)` $\rightarrow$ 纵向拼接两表

*(注：共 14 个核心变换 + `rows/count/columns` 3 个只读查询，总计极度克制，全部采用具名对象传参。)*

### 3.4 `CONTRACT.md` 必须写入的 5 条红线禁令
1. **禁止用 `Number()` / `parseFloat()` / `+` / `-` / `===` 直接处理金额**：一律使用 `ctx.money()`、`ctx.addMoney()`、`ctx.subMoney()`、`ctx.eqMoney()`。
2. **禁止直接用 `===` 比较未归一化的单号/编码**：一律使用 `ctx.key(a) === ctx.key(b)`。
3. **禁止用 `new Date(excelVal)` 解析 Excel 日期**：一律使用 `ctx.date(val)`。
4. **禁止原地修改输入行对象**（如 `row["新列"] = 1`）：一律在 `map` 中返回 `{ ...row, 新列: 1 }`。
5. **禁止静默丢弃异常数据**：遇到缺关键字段、金额非法、重复单号、未匹配行时，必须调用 `ctx.reject(row, "清晰中文原因")` 或单独导出异常 Sheet。

---

## 4. 里程碑 2 详细设计：核心模块实现与脏数据防线

### 4.1 `src/core/ingest.ts`（脏数据读取防线）
1. **格式嗅探与编码解码**：
   - 读取 `ArrayBuffer` 前 64 字节判断魔数：
     - `50 4B 03 04`（ZIP/XLSX）或 `D0 CF 11 E0`（OLE2/BIFF8 `.xls`） $\rightarrow$ 直接交由 `XLSX.read(buffer, { type: 'array', cellDates: false, raw: true, cellFormula: false })`。
     - 其他文本类文件（`.csv`、`.tsv`、或伪装成 `.xls` 的 HTML `<table>` / XML 2003 文本）：
       - 先尝试 `new TextDecoder('utf-8', { fatal: true }).decode(bytes)`；
       - 若抛 `TypeError`，立即回退 `new TextDecoder('gb18030').decode(bytes)`；
       - 若解码后去除 BOM 与空白以 `<html` / `<table` / `<?xml` 开头，按文本交由 `XLSX.read(text, { type: 'string', raw: true })` 解析；否则按 CSV/TSV 解析（注意保护 15 位以上纯数字字符串不被自动转浮点！CSV 解析必须保持长数字/前导零为字符串，不可让 `XLSX.read` 把 `"001234567890123456"` 吃成科学计数法——可通过 `raw: true` 或自定义轻量 RFC4180 CSV 解析器确保长数字和前导零 100% 保持 string！**强烈建议对 CSV/TSV 使用自研 ~80 行 RFC4180 严谨解析器**，支持逗号/制表符自动探测、引号转义与单元格内换行，彻底掌控字符串类型不被 SheetJS 自动转数字毁掉）。
2. **隐藏 Sheet 过滤**：
   - 读取 `wb.Workbook?.Sheets` 中的 `Hidden` 属性（`Hidden === 1 || Hidden === 2` 为隐藏），默认选第一个**可见** Sheet（除非配方显式按名称指定）。
3. **合并单元格展开（`fillMerged: true`）**：
   - 遍历 `sheet['!merges']`，将左上角主单元格的值复制到该合并区域的每个坐标单元格中（在转二维矩阵阶段完成），避免合并分类列变成空白。
4. **非首行表头探测（`headerRow: "auto"`）与列名规范化**：
   - 默认扫描前 15 行二维矩阵：
     - 如果配方声明了 `requiredCols`，优先匹配**包含最多 `requiredCols` 命中数**的那一行作为表头行；
     - 否则选择非空唯一字符串单元格数量最多且不为明显大标题（如只有 1 个非空列）的首行作为表头行。
   - **表头清洗**：对每个表头单元格执行：去首尾空白 + 将内部 `\r\n`/`\n`/`\t` 折叠为单个空格（或去多余空格）+ 去除零宽字符；若存在重复表头，自动重命名为 `列名_2`、`列名_3` 并在日志中记录映射，绝不静默覆盖列！
5. **行级溯源元数据**：
   - 每条数据行通过 `Object.defineProperty`（不可枚举，防止 `Object.keys(row)` / `exportSheet` 意外导出，或通过显式内部符号/字段）挂上 `_file`、`_sheet`、`_row`（原始 Excel 1-based 行号），同时允许用户直接访问 `row._file`、`row._sheet`、`row._row`！
   - > **关键设计细节**：用 `Object.defineProperty(row, '_file', { value: ..., enumerable: false })` 同时满足：**`row._file` 可直接读取**，且 **`{ ...row }` 和 `Object.keys(row)` 不会污染正常业务列**；在 `Table.map` 中自动把原行的 `_file/_sheet/_row` 不可枚举地复制到新行上！

### 4.2 `src/core/primitives.ts`（金融与日期安全原语）
1. **日期换算（Pure UTC Math）**：
   - Excel 1900 日期系统序列号 `serial`（数字）：
     - 处理著名的 Lotus 1-2-3 闰年 Bug：当 `serial > 59` 时实际偏移天数减去 1（即以 UTC `1899-12-30` 为基准：`Date.UTC(1899, 11, 30) + Math.floor(serial) * 86400000`）；注意对于带小数的时间戳，按纯 UTC 换算时分秒并做毫秒四舍五入防止 `23:59:59.999` 漂移。
   - 字符串日期解析：兼容 `YYYY-MM-DD`、`YYYY/M/D`、`YYYY.M.D`、`YYYY年M月D日`、`YYYYMMDD`，按纯数字提取年月日构造，**严禁调用受本地时区影响的 `new Date("2024-1-5")`**。
2. **金额定点运算**：
   - `toCents(v)`: 先用 `ctx.num(v)` 解析为数值，使用 `Math.round((num + Number.EPSILON) * 100)` 转为整数“分”；`fromCents(c) = c / 100`。
   - `money(v)` / `addMoney(a, b)` / `subMoney(a, b)` / `eqMoney(a, b, tol)` 全部在整数“分”维度完成运算。

### 4.3 `src/core/profiler.ts`（给 Agent 用的脱敏结构画像器）
输入一个或多个已解析文件，输出一段紧凑的 Markdown（适合直接复制发给外部大模型），包含：
- 文件名、Sheet 列表（标注隐藏状态与行列数）
- 探测到的表头行号及前 3 行原始标题预览（脱敏）
- 精确列名表（若原列名包含换行/前后空格，显式以 `JSON.stringify` 标出原始字符与清洗后名称）
- 每列的画像摘要：`列名 | 主导类型(string/number/excel_date/money_str/empty) | 非空率 | 脱敏样例(最多3个)`
- **内置本地脱敏规则**（确保真实敏感信息绝不泄露）：
  - 18 位身份证号 $\rightarrow$ 保留前 3 后 4，中间打码（如 `110***********1234`）
  - 11 位手机号 $\rightarrow$ `138****5678`
  - 银行卡/超长编号（12~25 位数字） $\rightarrow$ 保留前 4 后 4
  - 邮箱 $\rightarrow$ `a***@domain.com`
  - 2~4 字中文姓名（当列名包含 `姓名`/`联系人`/`收款人`/`员工`/`客户`） $\rightarrow$ 保留首字（`张*`）
  - 金额数字 $\rightarrow$ 保留数量级与格式特征（如原样保留格式结构 `"1,234.50"` 改为同位数随机脱敏数字 `"8,412.50"`，或标记格式特征 `money_str("X,XXX.XX")`）

### 4.4 `src/core/runtime.ts`（安全执行、行号校准报错与对账审计）
1. **受限作用域执行**：
   - 使用 `new Function('defineTask', '"use strict";\n' + recipeCode)` 加载配方，并在外部参数列表屏蔽 `window`, `document`, `fetch`, `XMLHttpRequest`, `localStorage`, `eval`, `Function`（作为 `undefined` 传入，防止 Agent 幻觉写出操作 DOM 或网络请求的代码）。
2. **行号校准与 Agent 友好报错诊断包**：
   - 计算包装函数头部偏移行数（在运行时通过探针函数实测当前浏览器的 `new Function` 行号偏移量，不要写死 `2`！因为 V8 / SpiderMonkey / JavaScriptCore 的偏移量可能不同）。
   - 运行出错时捕获异常，组装 `DiagnosticReport`：
     - 错误类型与中文提示
     - 校准后的**配方行号 + 前后 3 行源码切片**
     - 如果缺失必需列或疑似访问错列名，输出**实际存在的全部列名 + 最接近的相似列名推荐**
     - 如果错误发生在某一行处理中，附带该行的**脱敏类型快照**（`{ "单号": "number(10023)", "金额": "string('1,200.50')" }`）
     - 一键生成 Markdown 排错包供复制发给 Agent 一轮修复。
3. **自动对账审计（Audit Summary）**：
   - 记录每个输入表的原始行数、清洗后行数、表头行号、合并单元格数量；
   - 记录每个输出 Sheet 的行数，以及对所有纯数值列自动计算的合计值（使用整数分防漂移）；
   - 记录 `异常排查` 行数、执行耗时（ms）、所有审计告警（包括 `leftJoin` 0% 命中告警、输出列全为 `NaN`/`undefined` 告警）。

### 4.5 `src/core/exporter.ts`（办公级样式导出层）
- 封装 `write-excel-file` 为统一接口 `exportWorkbook(sheets: ExportSheetSpec[], fileName: string): Promise<Blob>`（既支持浏览器触发下载，也支持在 Vitest 中直接返回 `Blob`/`ArrayBuffer` 供 SheetJS 重读验证！）。
- **默认专业办公样式**：
  - 表头行：深蓝灰背景 `#1F4E78`（或清爽蓝 `#2F5597`）、白色加粗文字、居中对齐、细边框 `#D9D9D9`、**默认冻结首行（`stickyRowsCount: 1`）**。
  - 数据行：细浅灰边框，若 `highlightIf(row)` 命中则整行浅红/浅黄底色高亮（默认 `#FFF2CC` 或自定义 `highlightColor`）。
  - 自适应列宽：按中文字符宽 2、ASCII 宽 1 扫描前 200 行计算每列最佳宽度（限制在 `min: 10, max: 50` 之间）。
  - **长数字与前导零保护**：若单元格属于 `textCols`，或字符串为纯数字且长度 `>= 12`（如身份证/银行卡/长单号）或以 `0` 开头的多位数字（如 `"00123"`），强制以 `String` 类型写出并附带文本格式 `'@'`。
  - **公式注入防御**：任何以 `=`, `+`, `-`, `@` 开头的普通字符串单元格（非纯负数），确保作为纯字符串写入而非公式。
  - **金额列格式**：`moneyCols` 默认设置 `#,##0.00` 数字格式与右对齐。

### 4.6 `src/core/packer.ts`（零数据泄露单文件打包器）
- `src/template.html` 中在 `<head>` 内固定放置：
  ```html
  <script id="__EMBEDDED_RECIPE__" type="application/json">{}</script>
  ```
- `src/main.ts` **第一行可执行代码**（在任何 DOM 渲染之前）：
  ```ts
  const CLEAN_SHELL_HTML = '<!DOCTYPE html>\n' + document.documentElement.outerHTML;
  ```
- `packStandaloneHtml(cleanShellHtml: string, payload: EmbeddedRecipePayload): string`：
  1. 校验 `cleanShellHtml` 包含 `<script id="__EMBEDDED_RECIPE__" type="application/json">` 标记（否则抛错）；
  2. 将 `payload`（含 `recipeCode`, `packedAt`, `appTitle`, `lockMode: true`）做 `JSON.stringify`，并将所有 `</` 替换为 `<\/`（同时转义 `\u2028`/`\u2029`）；
  3. 仅替换该 `<script id="__EMBEDDED_RECIPE__">...</script>` 标签体内容，绝不触碰页面其他区域；
  4. 替换 `<title>...</title>` 为 `<任务名> - 纯离线 Excel 处理工具`；
  5. 返回新的完整 HTML 字符串触发浏览器下载 `<安全文件名>_专用工具.html`。

---

## 5. 里程碑 3 详细设计：单文件双模式 UI 与构建产物

### 5.1 双模式自动切换
启动时读取 `#__EMBEDDED_RECIPE__` 中的 JSON：
1. **工作台模式（默认 `runner.html`，无内置配方）**：
   - 顶部状态栏：应用名 + 绿色信任徽章 **“纯离线本地运行 · 数据不出本机内存”** + **“清空当前数据”** 按钮。
   - **区域 A（配方与调试区）**：
     - 下拉快捷加载 3 个内置黄金配方示例；
     - 支持粘贴配方代码 / 拖入 `.js` 配方文件；
     - **“加载配方”** 按钮（解析 `defineTask` 元数据并立即生成下方上传槽位与参数表单）；
     - **“打包为专属单文件工具”** 按钮（一键下载已内置当前配方的独立 `.html`）。
   - **区域 B（数据脱敏画像工具 — 折叠/标签页）**：
     - 拖入任意真实脏表格 $\rightarrow$ 立即本地生成脱敏 Markdown 画像 $\rightarrow$ **“一键复制画像（发给 AI 写配方）”**（同时可选择“连同 CONTRACT.md 一起复制”或单独复制，体验极佳）。
   - **区域 C（文件上传 & 参数 & 执行）**：
     - 按配方的 `inputs` 动态渲染拖拽上传卡片（显示必需列提示、`multiple` 多文件列表、可选 Sheet 下拉框）；
     - 按 `params` 动态渲染参数表单；
     - **“开始处理”** 主按钮。
   - **区域 D（审计结果 & 预览 & 导出）**：
     - **对账审计卡片**：输入行数、输出各 Sheet 行数、异常行数、耗时、数值列汇总、审计告警列表；
     - **Sheet 切换标签 + 前 100 行表格预览**（突出高亮行与异常排查表）；
     - **“下载结果 Excel (.xlsx)”** 主按钮；
     - **报错诊断面板**（仅出错时显示）：带行号源码高亮 + **“一键复制排错诊断包（发给 AI 修复）”**。
2. **业务极简模式（打包出的 `<任务名>_专用工具.html`，检测到内置配方）**：
   - 自动隐藏代码编辑器与画像工具；
   - 顶部直接展示该专属工具的任务名、业务说明与绿色“纯离线本地运行”信任徽章；
   - 页面极度清爽：**① 拖入数据文件 $\rightarrow$ ② 确认参数（如有） $\rightarrow$ ③ 一键处理并下载结果**；
   - 底部角落保留一个极低调的“查看当前配方（只读）”折叠开关，方便 IT/作者核对版本，不干扰普通同事。

### 5.2 构建脚本要求（`scripts/build-singlefile.mjs`）
1. 使用 `esbuild` 将 `src/main.ts` 编译为单份 IIFE 字符串（`bundle: true, format: 'iife', target: ['chrome88', 'edge88'], minify: true`）；
2. 将 `src/ui/styles.css`（及内嵌的 `CONTRACT.md` 文本常量，便于 UI 一键复制契约）全部打入 bundle；
3. 读取 `src/template.html`，将 CSS 内联到 `<style>`，将 IIFE JS 内联到 `</body>` 前的经典 `<script>` 标签中（**注意替换时使用函数回调 `() => code` 而非直接 `String.replace(pattern, code)`，防止 JS 代码里的 `$&` / `$'` 被正则替换误解析！**）；
4. 输出 `dist/runner.html`，并自动在构建脚本末尾执行静态体检断言：
   - 断言产物中**不包含** `type="module"`；
   - 断言产物中**不包含** `http://` 或 `https://` 外链 `<script src=` / `<link href=`；
   - 断言产物中**包含** `<script id="__EMBEDDED_RECIPE__" type="application/json">{}</script>`；
   - 打印最终文件体积（KB / MB）。

---

## 6. 强制自动化回归测试矩阵（Vitest）

以下测试用例必须全部编写并在 `npm test` 中 100% 通过：
1. **金融精度**：`0.1 + 0.2 === 0.3`、`100.10 - 100.00 - 0.10 === 0`、千分位 `"¥1,234.50"` 解析、百分数 `"12.5%"`、非法字符串兜底。
2. **日期无偏移**：Excel 序列号 `45321`（`2024-01-30`）、`1900-02-28` 与 `1900-03-01`（闰年 Bug 边界）、带小数时间序列号、`2024/1/5`、`2024年1月5日`、`20240105`。
3. **脏数据读取**：
   - GB18030（GBK）编码的中文 CSV；
   - UTF-8 BOM CSV，且含 18 位身份证号和 `"00123"` 前导零（验证读取后仍为精确字符串，无科学计数法、无精度截断）；
   - 伪 `.xls`（实际内容为 HTML `<table>` 的文件）；
   - 非首行表头（前 3 行为大标题+制表日期，第 4 行为表头）自动探测；
   - 表头含换行符与前后空格（`"金额\n(元) "` $\rightarrow$ `"金额 (元)"`）及重复列名自动去重命名；
   - 纵向合并单元格自动向下填充；
   - 多文件合并时每行正确携带 `_file`/`_sheet`/`_row` 且不可枚举。
4. **3 个黄金配方端到端执行**：分别用构造的脏数据跑通 `examples/01~03` 三个黄金配方，断言输出 Sheet 数量、行数、差额计算、`异常排查` Sheet 自动生成与审计统计准确。
5. **异常与审计告警**：
   - 配方语法/运行时报错能返回校准后的源码行号与诊断包；
   - 缺失 `requiredCols` 时执行前拦截并列出实际列名；
   - `leftJoin` 出现 0% 匹配率时触发审计告警；
   - 尝试在配方内调用 `fetch` / `window` 时被遮蔽拦截。
6. **脱敏画像器**：验证手机号、身份证号、银行卡、邮箱、姓名均已被打码，输出 Markdown 绝不包含原始敏感明文。
7. **导出与重读闭环**：用 `exporter` 导出多 Sheet `.xlsx` Blob 后，立即用 SheetJS 重读，断言 Sheet 名称、冻结配置/数据内容、18 位身份证号仍为精确文本、`=SUM(A1)` 文本不作为公式计算。
8. **单文件打包器安全测试**：
   - 打包包含 `</script><script>alert(1)</script>` 恶意测试字符串的配方，验证输出 HTML 结构完好且重新提取后代码一字不差还原；
   - 验证打包产物基于干净模板，不包含任何运行时 DOM 预览数据（零数据泄露）；
   - 验证真实构建产物 `dist/runner.html` 可被 `packer` 成功二次打包。

---

## 7. 最终验收清单（Definition of Done）

执行 Agent 在宣布完成前，必须逐项执行并输出验证证据：
1. `npx tsc --noEmit` — 0 错误；
2. `npm test` — 全部 Vitest 回归测试 100% 通过；
3. `npm run build` — 成功生成 `dist/runner.html`，静态体检通过（无 `type="module"`、无外链、含 `__EMBEDDED_RECIPE__`、体积报告）；
4. **产物核验**：确认 `CONTRACT.md` 行数 `<= 250` 行、`examples/` 下 3 个黄金配方均可被 `runtime` 直接跑通、`dist/runner.html` 在无网络 `file://` 环境下可直接双击运行（如有条件可用 headless 浏览器或 jsdom 验证初始化无报错）。
