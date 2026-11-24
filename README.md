# SpreadJS 跨工作簿协同示例

本仓库包含两套独立运行的跨工作簿刷新方案，使用 SpreadJS 19.1.4。两套项目分别保留依赖、启动命令和使用说明。

| 项目 | 数据刷新方式 | 默认端口 | 说明 |
| --- | --- | --- | --- |
| `spreadjs-cross-workbook-dependency-demo` | 使用 `sourceWorkbook.toJSON()` 刷新完整外部源 | 8096 | [项目 README](spreadjs-cross-workbook-dependency-demo/README.md) |
| `spreadjs-cross-workbook-collaboration-demo` | 根据公式引用组装工作表、行、列数据 | 8095 | [项目 README](spreadjs-cross-workbook-collaboration-demo/README.md) |

[方案对比](方案对比.md)说明取值方式、刷新触发、功能和性能边界。

## 本地运行

使用 Node.js 24，在目标项目目录安装依赖并启动。

```powershell
cd spreadjs-cross-workbook-dependency-demo
npm ci
npm start
```

需要运行另一套方案时，在另一个终端执行。

```powershell
cd spreadjs-cross-workbook-collaboration-demo
npm ci
npm start
```

两个服务使用独立端口和内存协同文档。停止服务会重置对应的演示数据。
