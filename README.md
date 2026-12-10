# DataManager Table 样式与公式继承

本示例展示如何把已格式化的普通单元格模板扩展为绑定 DataManager 记录中数组字段的工作表 Table。导入的 SJS 不含工作表 Table，标题在第 4 行，下一行为样式和公式模板。工作表绑定及字段拖拽使用 Designer 原生 UI；拖拽完成后自动清除 Table 主题，并扩展模板样式与公式。

![拖拽绑定后自动继承样式和整列公式](docs/images/bound-template.jpg)

![末行金额和公式引用](docs/images/formula-extension.jpg)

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
5. 拖拽完成后，示例自动将 Table 主题设为 None，恢复中文标题、表头 / 数据样式、列宽和行高，并把“含税金额”设置为整列公式。8 条商品全部显示格式和金额，末行公式为 `=B12*C12*(1+$F$1)`。可用“应用模板到已绑定 Table”手动重试；结果和错误输出到浏览器控制台。

预置数据保留外层记录和内层数组：

```js
// DataManager 表 products 的第 0 条记录包含 products 数组。
[{ products: [
  { product: '铅笔', quantity: 3, price: 2.5 },
  // 其余商品记录……
] }]
```

工作表绑定外层记录，Table 通过 `bindingPath('products')` 展示子数组。它与把整个 DataManager 表的全部记录直接绑定到 Table 是两种场景。

模板列有公式时，通过 `setColumnDataFormula()` 扩展整列，保留 Designer 创建的字段绑定关系。模板不能包含合并单元格；Table 需与采集范围位置及列数一致，标题非空且不重复。整行选区若包含多块独立标题，请改选具体两行区域。导入其他 SJS 后需重新采集模板。代码不创建或绑定工作表 Table。

已验证上述 SJS 导入、两整行选区采集、原生 UI 绑定、数组节点拖拽、8 行样式继承、绑定字段列的公式扩展及公式相对 / 绝对引用。行高在应用模板时设置；后续独立增删行的行高、切换记录、远程异步加载和复杂条件格式不属于本示例的验证范围。

## 实现要点

- `captureTemplate()` 在绑定前缓存标题、`getActualStyle(...).clone()`、公式和尺寸。
- 字段面板使用 HTML 原生 `drop`。监听器不干预 Designer 的拖拽绑定，在下一任务中读取已创建的 Table，自动调用 `applyTemplate()`；`DragDropBlockCompleted` 用于工作表内的单元格范围拖放。
- `table.style(null)` 对应 None，清除 Table 主题；`columnLayoutStyle()` 保存各列模板格式，`setColumnDataFormula()` 将模板公式应用到整列。相对引用随行调整，绝对引用保持不变。

## 代码入口

- `public/data/demo.sjs`：无工作表 Table 的可导入模板
- `public/index.html`：Designer UI、SJS 下载链接和模板操作按钮
- `public/template-binding.js`：预置 DataManager 表、采集模板、监听拖拽并应用样式与公式
- `public/styles.css`：页面布局
- `server.js`：本地静态资源服务

源码仓库：<https://github.com/qianbeichenchen/table-style-formula-binding-demo>
