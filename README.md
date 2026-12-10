# 普通单元格模板与 Designer Table 绑定

演示如何在**工作簿尚无 Table** 时，从任意位置的相邻标题行与模板行保留标题、单元格样式、行高和公式；再用 SpreadJS Designer 右侧字段列表原生拖拽创建 Table，恢复模板并扩展公式列。适用于导入的工作簿只有表头与公式/样式示例行、且表头不在首行的场景。

## 运行环境

- Node.js 18 或更高版本
- SpreadJS / SpreadJS Designer 19.2.1（项目依赖已锁定）
- 使用项目有效的 SpreadJS 授权；本示例不包含授权密钥

```bash
npm install
npm start
```

浏览器访问 <http://localhost:5178/>。

## 操作步骤

1. 使用顶部按钮采集选中的连续两行。第一行是非空且不重复的标题，第二行是样式和公式模板；选择范围须覆盖所有数据列和公式列。初始示例标题在第 4 行。
2. 在右侧“字段列表”展开 `records`，将 `records` 表节点拖到采集区域的标题左上角。保持 Designer 的“自动生成标签”关闭，Table 列数需与模板列数相同。使用真实业务数据时，在 Designer 中按需调整字段映射。
3. 点击“应用到拖拽创建的 Table”，恢复标题、表头/数据样式、公式和行高；点击示例绑定按钮，可在 8 条与 5 条记录之间切换。
4. 打开浏览器控制台查看采集、应用模板和 `setDataSource` 结果。金额公式使用相对行引用和绝对引用：`=B5*C5*(1+$F$1)`。

实际运行效果：

![Table 继承标题、样式和扩展公式后的运行效果](docs/images/bound-template.jpg)

## 接入业务数据

完成采集和 Designer 拖拽建表后，可从页面入口 `window.templateBindingDemo` 使用缓存模板绑定业务数据源：

```js
window.templateBindingDemo.bindDataSource(
  new GC.Spread.Sheets.Bindings.CellBindingSource({ records })
)
```

其中 `records` 的对象字段应与 Designer 中配置的 `dataField` 对应。公式列会解除数据字段绑定，并由 Table 列公式生成；普通列保留 Designer 的字段映射。重新导入文件会清空旧模板缓存，需要重新选择标题和相邻模板行并采集。模板区域不支持合并单元格。

## 代码入口

- `public/index.html`：Designer 依赖与操作按钮
- `public/template-binding.js`：模板采集、原生建表后应用样式/公式、绑定数据源
- `public/styles.css`：页面布局
- `server.js`：本地静态资源服务
