# 财务底稿跨工作簿协同（按引用单元格刷新版）

Book1 汇总表默认引用 Book2 收入底稿和 Book3 应收底稿的 `Sheet1!F3`。三个工作簿各有独立协同房间。user1 编辑 Book1 并只读订阅两个源，user2 和 user3 分别编辑自己的源工作簿。

## 启动

在本项目目录使用 Node.js 24 执行以下命令。

```powershell
npm ci
npm start
```

默认端口为 8095。需要自定义端口时，先设置 `$env:PORT='8097'`，再执行 `npm start`。

- 汇总：http://127.0.0.1:8095/?user=user1
- 收入：http://127.0.0.1:8095/?user=user2
- 应收：http://127.0.0.1:8095/?user=user3

打开不同用户的窗口，编辑源表 E6:E10 的明细金额，Book1 的本期金额与汇总会跟随更新。

仓库中的另一个项目提供 [整本刷新方案](../spreadjs-cross-workbook-dependency-demo/README.md)。两种实现的取值、调度与性能边界见 [方案对比](../方案对比.md)。

## 技术与配置

SpreadJS 与协同包保持 19.1.4。服务端注册 documentFeature 和 presenceFeature。源码包含 `src/presence.js`，当前 `src/app.js` 入口未调用该模块，页面暂不显示协同头像和远端选区。

## 外部引用刷新

1. 用 SpreadJS 的 `getExternalReferences(true)` 读取 Book1 公式的外部文件名、路径、源工作表及行列范围。
2. 在对应源表中计算并读取引用范围内的值，按工作表名、零基行索引和零基列索引组装稀疏对象。例如，源公式引用 `Sheet1!F3` 时，数据形如 `{ Sheet1: { 2: { 5: sourceValue } } }`。区域引用与源表的数据、公式已用范围取交集，重叠坐标合并。
3. 调用 `updateExternalReference(name, data, filePath, false)`，用本次采集的值替换所提交工作表的外部缓存，再重算 Book1。源单元格清空后，下一次刷新会移除相应的缓存值。

源表本地或远程变化会触发刷新。编辑 Book1 的公式后，引用范围变化时会立即读取新增依赖。例如，将 `B5` 改为 `=SUM('[Book2.xlsx]Sheet1'!E6:E10)` 后，应用会读取这五格的值。方案覆盖 SpreadJS 能报告明确源区域的公式，引用区域本身很大时，取值和目标公式重算仍会消耗时间。

默认房间前缀为 `cross-workbook-finance-demo-v2`，可用 URL 的 `room` 参数隔离演示。`server` 参数可指定协同 WebSocket。服务端使用内存数据库，重启会清空文档。页面角色是演示用途的客户端权限，不提供生产环境身份认证。

单独构建前端使用 `npm run build`。运行示例使用组件的评估模式，正式使用需配置相应授权。
