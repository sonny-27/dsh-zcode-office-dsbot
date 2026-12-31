# 兼容性与验证边界

## DSBot 0.5.0（DSH 0.4.0-rc.1）

2027-01-01 使用本机 Windows x64 安装版 **DS Bot 0.5.0**（内嵌 `@deepseek-ai/dsh@0.4.0-rc.1`、`dsbot-engine@0.2.1`）启动独立测试配置，并在真实浏览器中验证：

- 通过 `package.json` 中的 `dsBot.ui` 声明由 DS Bot 0.5.0 原生 `/api/ui-plugins/manifest` 发现并加载 ESM `dsbot-client.js`，不再修改入口模块或争夺根路由；
- 原生设置页中的「Office 工作台」与「Magpie 订阅」共存渲染，右侧工作区原生「Office 工作台」标签页正常打开，真实 XLSX 解析与网格点选正常，未认证请求返回 HTTP 401；
- 草稿追加同时兼容 DS Bot 0.5 的 `textarea[data-bt-composer-input]` 与 DS Bot 0.4 的 `textarea[data-composer-input]`，并支持 DS Bot 0.5 的多标签 `rightPanel.previews`。

## DSBot 0.4.1

2026-11-28 使用 Windows x64 发布版 **0.4.1** 启动独立的测试配置，并在浏览器中验证原生设置入口、右侧 Office 工作台、真实 XLSX 解析及选取单元格的界面。将 Magpie 订阅一同载入并确认两个插件 UI 均激活。未提供会话模型，真实 DSBot 测试限于面板和文件处理；草稿追加与新会话由下面的 DSH 测试覆盖。DSBot 的设置页适合查看和管理模板，从右侧工作台进入才会关联当前会话。

## DSH 1.3.0 基线

记录日期：2026-11-07。插件公开版：1.3.0。适用对象是官方 DeepSeek Harness，不是第三方 Tauri 包装版。

## 官方版本状态

- npm 官方 `@deepseek-ai/dsh` 的 `latest`：**0.2.1-rc.5**。
- 官方 GitHub 最新发布标签：**dsh-v0.2.2-rc.1**，2026-11-04 发布，提交 `66491b05e3f05ad35bcdd4f6cd7ed26041d9e3db`。
- 发布准备时，npm 官方源查询 `@deepseek-ai/dsh@0.2.2-rc.1` 返回 E404。因此不能把 npm 测试写成完整 0.2.2-rc.1 应用验收，也不建议用 alpha 包冒充该 RC。

来源：[官方发布记录](https://github.com/deepseek-ai/deepseek-harness/releases/tag/dsh-v0.2.2-rc.1)、[npm 包](https://www.npmjs.com/package/@deepseek-ai/dsh)。版本会继续变化，本记录是日期固定的证据，不承诺永久“最新”。

## 本版适配

| 接口 | 处理 |
| --- | --- |
| 宿主 HTTP 路由 | 使用 `kind: exact`，各路由显式限制 GET/POST，错误方法返回 405 |
| 插件卸载/HMR | 路由清理绑定 Cordis effect；卸载后 HTTP 与工具注册均消失 |
| 会话绑定 | 通过 `sessions.binding(id)` 和 `conversation.input.for(binding.ctx)` 获取输入框 |
| 草稿追加 | 优先 `requestDraftInitialization(..., whenDraftExists: append)`，不扁平化引用/附件；锁定时不降级覆盖 |
| 当前会话 | 使用公开会话列表的 `retainedBy.mainView`；不读取 uiWorkspace 私有 selection 字段，不按最近活动猜测 |
| 新会话 | 显式 workspaceId、预留 ID、防重入、失败复用、retain/release；不发送 prompt |
| 文件入口 | 使用原生 deliverables.file.actions 与 document.actions；不劫持默认文件预览 |

对 0.2.2-rc.1 固定源码核对了会话列表/创建 facade、绑定、引用生命周期、工作区、右侧 tab、交付卡 action、文件预览 absolutePath、输入初始化、工具 schema、文件读取和审批接口。没有把内部 manager 的 RemoteResult 当作公开 sessions.create 返回值。

## 实际执行的检查

- Windows x64、Node 24、Python 3.12。
- **65 项 JavaScript 单元/边界测试通过**，含目标会话变化、草稿保留、锁定拒绝、引用保护、工作区创建、模板并发版本与路径隔离。
- **20 项 Python 原生测试通过**，含 OPC Default/Override、缺失/A1 worksheet dimensions、合并与空表。
- 用 **0.2.1-rc.5 官方 SDK**实际启动 Cordis、HTTP WebServer、Tools；验证 3 个原创模板/4 个基础技能、精确路径/405、只读策略拒绝且零源文件读取、导入/list、真实 XLSX 解析、卸载后路由与工具清理。
- 浏览器运行真实插件前端和真实 Office 解析/LibreOffice+PDFium 渲染，验证制作页、模板页、指定工作区新建、Word 图片、Excel 单元格、PPT 对象选择、保留草稿且零发送，1280/420/320 宽度无页面溢出。会话/工作区服务和图标由隔离夹具提供，不是完整原生桌面外壳。
- 3 个原创参考件均实际经 LibreOffice 转 PDF、PDFium 渲染生成预览图。公开图文不含真实用户文件。
- 开发依赖因主源下载中断，曾经由镜像下载；**48 个包的完整性值全部与 npm 官方缓存元数据核对一致**，最终 lockfile 指向 npm 官方源，不发布镜像修改版 SDK。

本轮没有模型请求、生产会话写入、生产模板入库、现有 DSH 安装替换或重启；不会把本机配置迁移包上传到此仓库。

## 尚未验证

- **0.2.2-rc.1 完整官方应用运行、生产桌面入口、真实会话端到端**：未执行，仅固定源码接口核对。
- 0.2.1-rc.5 完整桌面外壳中的全部生产交互：未执行；SDK 真实宿主测试和隔离浏览器测试不是它的替代证据。
- macOS/Linux、远程主机文件映射、旧 Tauri 或未来版本。此版只承诺本地文件工作流，不声明远程文件可被本机解析。
- 实际模型生成质量、Office 原生分页一致性、Excel 重算、复杂 PPT 动画/分组、任何恶意文档完全隔离。

出现宿主 API 变化时应更新此矩阵并复测，不仅扩大 engines/peer 范围。本仓库中的兼容范围是实现目标，不等于每个版本都已逐项完整桌面验收。
