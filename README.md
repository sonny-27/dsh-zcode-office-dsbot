# DSH ZCode Office

在 DSH 右侧栏查看 Office 文件、点选具体内容提出修改，把要求追加到指定会话草稿；也可以管理自己的模板库，选择工作区新建会话。

**非官方独立插件。** 名称沿用早期本地项目，不代表 DeepSeek 或 ZCode 官方产品。公开版 `1.3.0` 不包含旧本地版许可不明的 20 个模板、受限技能或任何个人配置。随包提供的是重新编写的四种基础制作技能及 3 个原创、虚构数据示例。

![Office 制作工作台](docs/images/workbench.png)

## 能做什么

| 场景 | 行为 |
| --- | --- |
| Word | 点选文字、段落、图片、表格单元格及页眉页脚，反馈带源文档定位信息 |
| Excel | 点选、拖选、Shift 范围、多区域、合并单元格及工作表切换 |
| PPT | 渲染换页、缩放，点选文字/图形并记录页码和形状 ID |
| PDF | 打开后填写页码/位置和修改要求；不提供 PDF 对象点选 |
| 模板 | 导入 DOCX/XLSX/PPTX/PDF、分类搜索、版本更新、归档恢复 |
| Agent 入库 | `office_templates` 查询/导入/更新/归档/恢复，写入遵守宿主沙箱与审批 |
| 会话 | 自动识别当前打开会话，或指定已有会话；可选工作区创建新会话 |

**反馈只写草稿，不自动发送。** 插件本身不会执行这些修改；你确认并发送后，由会话中的 Agent 使用现有工具制作新文件，默认不覆盖原件。引用和附件通过新版原生追加接口保留；输入框锁定时明确报错。

## 安装

面向官方 DSH，Windows x64 是当前验证平台。2026-11-07 核对：npm `latest` 是 **0.2.1-rc.5**；GitHub 最新发布标签是 **0.2.2-rc.1**，但其同版本 npm 包尚未取得。两者验证范围不同，见[兼容性记录](docs/COMPATIBILITY.md)。不支持旧 Tauri 私有 API，不声称未来版本自动兼容。

1. 从 [Releases](https://github.com/sonny-27/dsh-zcode-office/releases) 获取 `dsh-zcode-office-1.3.0.tgz`。也可克隆本仓库，在根目录运行 `npm pack --ignore-scripts`。
2. 在 DSH 插件管理中添加本地 TGZ 包，确认插件已启用。任务空闲时正常退出并重开 DSH，避免打断正在运行的任务。本仓库不附带会自动覆盖 profile 的安装脚本。
3. 插件解析 Office 文件需要 Python 3.11+。建议独立虚拟环境，按 `native/requirements.txt` 安装依赖，再设置 `DSH_OFFICE_PYTHON` 为该环境 Python 的绝对路径。PPT 渲染另需 LibreOffice；可用 `DSH_OFFICE_SOFFICE` 指定 `soffice` 的绝对路径。

```powershell
py -3 -m venv "$env:USERPROFILE\.dsh-office-python"
& "$env:USERPROFILE\.dsh-office-python\Scripts\python.exe" -m pip install -r .\native\requirements.txt
[Environment]::SetEnvironmentVariable('DSH_OFFICE_PYTHON', "$env:USERPROFILE\.dsh-office-python\Scripts\python.exe", 'User')
```

以上依赖安装需要你主动执行，不由 Agent 或插件静默安装。设置环境变量后重开 DSH。自动发现宿主 Python 不代表所需第三方库一定已安装。排错步骤见[图文教程](docs/TUTORIAL.md)。

## 点选反馈

在会话生成的 Office 文件卡片或原生文件预览旁，点击带提示 **「Office 编辑」** 的检查图标。默认点击文件仍由原生预览处理，插件不会接管所有文件链接。

![Word 图文点选](docs/images/word.png)

![Excel 范围反馈](docs/images/excel.png)

![PPT 对象点选](docs/images/ppt.png)

## 模板库

模板保存在 `$DSH_HOME/dsh-zcode-office/templates`，独立于插件安装目录；更新插件不应删除该目录。内置示例只读。导入保留原件字节，**不会自动脱敏**；先移除真实业务值、个人信息或密钥，再导入可复用样板。请确认你有权使用和存储参考件。

可以对 Agent 说：

> 把这个 Excel 整理成可复用预算模板。保留公式和格式，用占位值替换客户与项目数据，另存新文件；向我说明整理结果后，用 office_templates 加入我的模板库，分类为财务。不要覆盖原件。

![模板库](docs/images/templates.png)

## 开发与验证

```sh
npm ci --ignore-scripts
npm test
python -m unittest discover -s test -p "native*_test.py"
npm run test:host
npm run test:browser
npm run check:public
```

浏览器测试需要本机 Chrome 或 Playwright Chromium，Python 依赖同上。测试只使用原创示例和临时库，不调用模型。公开截图来自插件真实前端与真实 Office 解析/渲染的隔离演示；会话/工作区由测试夹具模拟，**不是实际生产 DSH 全流程验收截图**。详见[测试边界](docs/COMPATIBILITY.md)。

## 限制与安全

- Word 是内容结构视图，不是 Word 原生分页编辑器；复杂浮动图形、图表、矢量对象可能仅显示占位。
- Excel 读取格式和公式，但不计算公式、不刷新外部数据；缓存结果可能缺失。
- PPT 的原生版式由 LibreOffice 渲染，字体或特殊效果可能与 PowerPoint 不同；复杂分组的定位需人工复核。
- 不执行宏。用户模板含外链/嵌入对象时跳过自动预览。请只打开可信文件；LibreOffice/PDF/图片解析器不是安全沙箱。
- 本地文件预览路由服务于可信本地用户，不应直接暴露到公网；保持 DSH 原有认证与访问控制。详细威胁边界见 [SECURITY.md](SECURITY.md)。
- 模型、token 与费用：点选、解析、模板管理不调用模型；发送生成草稿后按当前模型正常计费。较大引用和模板会增加上下文，插件不会承诺固定 token 消耗。

## 许可与来源

原创集成代码、公开版四种基础技能及原创示例以 **Apache-2.0** 发布；完整许可在 [LICENSE](LICENSE)。[NOTICE.md](NOTICE.md)、[ATTRIBUTION.md](ATTRIBUTION.md) 和[依赖声明](THIRD-PARTY-NOTICES.md)区分项目代码、外部库与早期 ZCode 参考。没有把第三方材料改署名或统一重新授权。DSH、LibreOffice 和 Python 库不随此仓库再打包。
