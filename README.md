# DataManager Table 样式与公式继承

本示例展示如何把已格式化的普通单元格模板扩展为绑定 DataManager 记录中数组字段的工作表 Table。导入的 SJS 不含工作表 Table，标题在第 4 行，下一行为样式和公式模板。工作表绑定及字段拖拽使用 Designer 原生 UI；拖拽完成后自动清除 Table 主题，并扩展模板样式与公式。


## 运行环境

- Node.js 18 或更高版本
- SpreadJS 与 SpreadJS Designer 19.2.1
- 使用项目有效的 SpreadJS 授权；本示例不包含授权密钥

```bash
npm install
npm start
```

打开 <http://127.0.0.1:5178/>。

## 操作步骤

1. 点击页面上的“下载 SJS 示例”，然后在 Designer 的“文件”菜单中打开下载的 `demo.sjs`。也可以导入自己的 SJS 工作簿。
2. 选中模板的连续两行 `A4:D5`，或点击行头选中第 4～5 整行，再点击“采集标题和模板行”。整行选区会根据标题行首尾的非空标题自动收窄为实际模板列。第一行为标题，第二行为样式 / 公式示例。标题可位于任意行列，公式示例为 `=B5*C5*(1+$F$1)`。
3. 在 Designer“数据 → 工作表绑定”的下拉菜单中选择“绑定数据源表”，选中 DataManager 表 `products` 和记录索引 `0`，确认绑定。
4. 保持 `A4:D5` 选中，将右侧字段列表中**第二层、带表格图标的 `products` 数组节点**拖到 A4。此节点下面有 `product`、`quantity`、`price` 三个字段。Designer 会创建 4 列 Table，绑定 3 个源字段，保留额外的公式列。请保持“自动生成标签”未勾选。
5. 拖拽完成后，示例自动将 Table 主题设为 None，用格式粘贴扩展表头 / 数据样式，并用共享公式扩展“含税金额”。列名沿用 Designer 的绑定结果，列宽保持当前值；行高按模板设置。8 条商品全部显示格式和金额，末行公式为 `=B12*C12*(1+$F$1)`。可用“应用模板到已绑定 Table”手动重试；结果和错误输出到浏览器控制台。

预置数据保留外层记录和内层数组：

```js
// DataManager 表 products 的第 0 条记录包含 products 数组。
[{ products: [
  { product: '铅笔', quantity: 3, price: 2.5 },
  // 其余商品记录……
] }]
```

工作表绑定外层记录，Table 通过 `bindingPath('products')` 展示子数组。它与把整个 DataManager 表的全部记录直接绑定到 Table 是两种场景。

模板列有公式时，通过 `sheet.getRange(...).formula(firstFormula, true)` 设置当前数据范围的共享公式，保留 Designer 创建的字段绑定关系。模板不能包含合并单元格；Table 表头须位于采集的标题行或下一行，起始列和列数须与模板一致，标题非空且不重复。整行选区若包含多块独立标题，请改选具体两行区域。导入其他 SJS 后需重新采集模板。代码不创建或绑定工作表 Table。

共享公式和格式粘贴作用于应用时的当前数据范围。Table 后续增加行或切换数据记录时，应再次应用模板。验证使用随附的 8 条商品数据，涵盖原位 / 表头下移一行的样式与公式、绑定字段列的公式、相对 / 绝对引用和异常恢复；大文件、远程加载和复杂条件格式未验证。

## 实现要点

- `captureTemplate()` 在绑定前缓存标题、`getActualStyle(...).clone()`、公式和尺寸。
- 字段面板使用 HTML 原生 `drop`。监听器不干预 Designer 的拖拽绑定，在最多 5 秒内等待 Table 绑定及行数稳定，再应用一次模板；超时可手动应用。`DragDropBlockCompleted` 用于工作表内的单元格范围拖放。
- `table.style(null)` 对应 None。还原源 sheet 的模板行样式后，以该 sheet 为 `fromSheet` 执行 `clipboardPaste`，`pasteOption` 为 `ClipboardPasteOptions.formatting`，一行格式重复粘贴到数据范围，不复制绑定值。
- 模板公式先平移到实际首行，再以 `range.formula(firstFormula, true)` 扩展。此操作覆盖目标范围内的旧单元格公式，无需先清空数据；范围外的公式保持不变。
- 批量处理暂停绘制、事件、计算和数据标脏，在 `finally` 中恢复。`suspendDirty()` 暂停的是数据修改记录；`suspendCalcService(false)` 仍保留计算依赖标记。先恢复事件，再恢复计算，最后恢复绘制；不强制全工作簿重算。

### 两种方案的区别

源码保留了原 Table 方案的注释代码，默认执行格式粘贴与共享公式方案。对比时应重新导入同一份 SJS，避免前次运行的 Table 列配置影响结果。

| 项目 | Table 列方案 | 当前方案 |
| --- | --- | --- |
| 样式 | `columnLayoutStyle()` 保存 Table 列布局 | `clipboardPaste` 复制到当前单元格范围 |
| 公式 | `setColumnDataFormula()` 设置 Table 计算列 | `range.formula(..., true)` 设置指定范围的共享公式 |
| 数据范围变化 | 由 Table 列配置管理 | 本示例需重新应用模板 |
| 内存 / 耗时 | 需使用同一工作簿与数据量实测 | 需实测，不能仅凭 API 判断性能差异 |

### 查看性能计时

打开浏览器开发者工具的 Console，筛选 `模板性能`。每次 drop 或手动应用会生成编号，先输出“开始某阶段”，完成后输出耗时（秒），并用表格列出阶段耗时（`ms`）及从开始累计的时间（`elapsedMs`）：

- drop 至 Table 就绪：包括 Designer 绑定、主线程等待、轮询和稳定检查。
- 数据行 / 标题行格式粘贴、每个公式列的共享公式写入、行高恢复。
- `resumeCalcService(false)` 同步部分及 `resumePaint()` 返回耗时。
- 同步阶段结束后，使用 `waitForAllCalculations()` 记录工作簿当前计算队列完成及 drop 后总耗时。启用增量计算时，另节流输出 `CalculationProgress`。

控制台执行 `templateBindingDemo.lastPerformance` 可查看最近一次计时对象（含行列数、写入公式单元格数、计算模式和全部阶段）。代码保持原计算模式，不额外触发全量计算。手动 / 按需计算下，队列完成不代表所有公式已重算；工作簿其他计算、计时期间继续编辑、导入文件或切换模板都会影响测量。新任务会使旧任务的异步计时失效。绘制 API 耗时不等于屏幕实际呈现耗时。

若长时间停住，查看最后一条“开始”日志：停在 `clipboardPaste` 说明格式粘贴 API 尚未返回；停在某列共享公式说明公式写入 / 依赖更新尚未返回；停在恢复计算或等待队列完成，则重点检查公式及其依赖。计时输出本身也会带来少量开销，应在相同浏览器、数据量和计算模式下比较。

## 代码入口

- `public/data/demo.sjs`：无工作表 Table 的可导入模板
- `public/index.html`：Designer UI、SJS 下载链接和模板操作按钮
- `public/template-binding.js`：预置 DataManager 表、采集模板、监听拖拽并应用样式与公式
- `public/styles.css`：页面布局
- `server.js`：本地静态资源服务

源码仓库：<https://github.com/qianbeichenchen/table-style-formula-binding-demo>
