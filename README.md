# Univer Community：群晖开源在线 Office 工作台

面向群晖的开源 Office 工作台维护与发布仓库。基于官方 Workspace 的账号、文件与权限代码，接入 Univer Sheets、Univer Docs 和 PPTist，提供 Excel、Word、PPT 三类文件的新建、编辑、保存以及 `.xlsx`、`.docx`、`.pptx` 导入导出。共用可配置的登录来源、SQLite 用户与空间、分享权限。项目由社区维护，不是 Univer 官方发行版。

浏览器登录后可管理文件夹、个人空间和团队空间，给同事授予只读或编辑权限，再打开对应的编辑器。配置文件通过 `OFFICE_IDENTITY_PROVIDER` 在 GitLab 与企业微信之间选择全站登录及群组来源。账号和文件权限由本应用管理，不需要接入 FileBrowser，也不需要部署 ONLYOFFICE。

从 GitLab 切换到企业微信后，若首次企微登录进入了一个新的空账号，可以在个人设置中选择“关联原 GitLab 账号”：验证原 GitLab 身份、核对双方账号后显式确认，之后企微登录进入原账号，沿用原文件和团队权限。需要保留原 GitLab 的 issuer、Application ID 和 Secret；新账号已有业务数据或授权时会阻止迁移，不自动合并或删除内容。详细步骤见 [企业微信登录配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/企业微信登录配置)。

## 与官方项目是什么关系

| 部分 | 本项目使用方式 |
| --- | --- |
| 官方 [Univer Workspace](https://github.com/dream-num/univer-workspace) | 选取开源账号、SQLite、空间、目录与权限代码，并应用显式兼容补丁 |
| 官方 [Univer](https://github.com/dream-num/univer) | 使用社区 SDK、绿色多行 grid Ribbon 和公开功能预设 |
| [PPTist](https://github.com/pipipi-pikachu/PPTist) | 独立的开源演示编辑器、放映与可编辑 PPTX 转换，使用 AGPL-3.0 |
| 本仓库适配层 | 接入 GitLab、Yjs 协同、文档版本保存、OOXML 转换与图片，提供群晖镜像发布流程 |

Excel 协同使用 **Yjs + 本应用的版本化提交服务**，XLSX 转换使用 **ExcelJS + fflate + fast-xml-parser + OOXML 适配代码**。Word 使用 Univer Docs 开源预设与本项目的 DOCX 转换；PPT 使用 PPTist、pptxtojson 与 PptxGenJS。

Word/PPT 采用整份文档的版本校验保存。保存期间继续输入会排队提交；同时修改同一文件会提示版本冲突并保留本页草稿，不会实时合并。下载的编辑草稿是 JSON 快照，尚无直接导入或自动合并入口，需人工处理。Excel 继续使用原有 Yjs 通道。现有表格、账号、空间与分享数据保持兼容。

同目录新建或导入文件撞名时，自动使用 `名称 (2)`、`名称 (3)` 等可用序号；新建弹窗直接预填可用名称，手动输入后离开名称框时也会检查并建议序号。多人同时新建时以服务器最终分配为准。手动重命名撞名会提示冲突并保留原文件。名称比较忽略首尾空格、英文大小写及 Unicode 的等价写法，文档类型与文件夹共用目录名称。不同目录或空间可以同名；历史已有的重名文件保留原名，不在升级时批量修改。

删除文件或父文件夹、移动文件和修改权限，会与正在提交的编辑按顺序处理：已获准的保存先完成，随后删除或撤权生效；之后旧页面的保存、导入和资源请求会重新校验权限，不会把文件写回回收站外。网页在前台约每 3 秒复核目录与访问权限，回到标签页时立即复核；网络和后台标签页节流可能增加延迟。失去权限时停止继续编辑，保留本页未保存草稿供下载，权限恢复后需重新打开或读取服务器版本。

应用不依赖商业 SDK，不需要填写商业 License。构建检查拒绝商业 SDK、Univer CLI SDK 和 labs 包进入运行依赖或应用产物。它采用官方开源代码和公开 API，但不等于完整复制官方 Workspace 全部产品功能。

## 能做什么

| 功能 | 当前应用范围 |
| --- | --- |
| 账号 | 本地账号注册/密码登录；配置选择 GitLab OAuth 或企业微信登录；已有账号显式关联外部身份 |
| 文件工作台 | 文件夹、个人/团队空间、重命名、文档与文件夹多选移入回收站、恢复、只读/编辑分享权限 |
| 回收站管理 | 空间所有者可单项或批量永久删除、清空当前空间及设置保留天数；自动清理初始关闭，启用时建议 30 天 |
| 表格编辑 | 多工作表、文字/数字/公式、常见格式、行列操作、合并、冻结和隐藏 |
| 开源功能预设 | 条件格式、筛选、排序、数据验证、超链接、查找替换、备注、表格、讨论批注 |
| Word 编辑 | 文字、常见字体格式、段落、列表、普通表格和行内图片；DOCX 导入/导出 |
| PPT 编辑 | 幻灯片、文字、图片、形状、表格、图表与放映；PPTX 导入/可编辑导出 |
| 协同与保存 | Excel 多浏览器同步；Word/PPT 自动保存及版本冲突保护；服务端确认后显示已保存 |
| 文件与图片 | `.xlsx` / `.docx` / `.pptx` 导入/导出；Excel 独有单元格/浮动图片菜单，Word/PPT 使用自身图片入口 |
| 可选分享 | 配置自建应用后，在企业微信内选择联系人或群分享文件链接，沿用工作台登录和文件权限 |

文档分享可以选择“拿到链接”“指定用户”或“指定群组”，并设置只读／可编辑；也可关闭额外分享，仅保留原有权限。“拿到链接”仍须登录，未登录不能读写文件。团队空间内也可只分享某个 Excel、Word 或 PPT 给空间外的账号，接收者不会因此成为整个团队的成员。GitLab 模式使用 GitLab 群组，企业微信模式使用应用可见的通讯录部门／标签；普通企微群聊仅用于转发链接。成员资格缓存最多 5 分钟，过期验证失败时不授予群组访问；原有空间权限仍有效。详见 [文档分享与权限](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/文档分享与权限)。

具体兼容形态以该版本的适配和验证记录为准。复杂 Office 文件可能包含未支持的对象或出现排版差异；请先用实际文件验证。详见下方[支持边界](#支持边界)。

## 部署与使用文档

部署步骤已集中到 [GitHub Wiki](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/)。群晖默认使用 `linux/amd64` 离线镜像，先从 [Releases](https://github.com/EternalSunLhx/Univer-Community-Publish/releases) 下载同次镜像包与 `SHA256SUMS`，再按部署文档校验、导入并创建 Container Manager 项目。

- [群晖部署：目录、完整 YAML、镜像导入、启动与排错](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/群晖部署)
- [GitLab 登录配置与已有账户绑定](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/GitLab登录配置)
- [企业微信登录及部门／标签授权](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/企业微信登录配置)
- [文档分享：登录后链接访问、指定用户和群组](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/文档分享与权限)
- [企业微信分享配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/企业微信分享配置)
- [回收站管理：永久删除、清空与自动清理](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/回收站管理)
- [升级、完整备份与回退](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/升级与备份)

代码仓库继续提供 [Compose 模板](deploy/compose.yaml)、[发布与兼容策略](docs/releases.md)及[应用结构与本地构建](overlay/experiments/oss-office/README.md)。

## 自动更新与发布

[release-config.json](release-config.json) 维护以下 **15 个官方 GitHub 来源**。企业微信 SDK 另从官方 npm 包 `@wecom/jssdk` 检查正式版本，不把 npm 包当作 GitHub 仓库来源：

| 官方 GitHub 仓库 | 在本项目中的作用 |
| --- | --- |
| [dream-num/univer-workspace](https://github.com/dream-num/univer-workspace) | 账号、SQLite、目录、空间与权限产品代码 |
| [dream-num/univer](https://github.com/dream-num/univer) | 编辑器、公式与开源功能预设 |
| [yjs/yjs](https://github.com/yjs/yjs) | 多人协同状态 |
| [exceljs/exceljs](https://github.com/exceljs/exceljs) | XLSX 基础读写 |
| [101arrowz/fflate](https://github.com/101arrowz/fflate) | XLSX ZIP 包处理 |
| [NaturalIntelligence/fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser) | OOXML 解析 |
| [expressjs/express](https://github.com/expressjs/express) | HTTP 与登录接口 |
| [websockets/ws](https://github.com/websockets/ws) | WebSocket 同步通道 |
| [pinojs/pino](https://github.com/pinojs/pino) | 服务日志 |
| [pinojs/pino-http](https://github.com/pinojs/pino-http) | HTTP 请求日志 |
| [prometheus/client_js](https://github.com/prometheus/client_js) | 运行指标 |
| [react/react](https://github.com/react/react) | 编辑器界面；React 与 React DOM 一起对齐 |
| [nodejs/node](https://github.com/nodejs/node) | 服务运行时与镜像基础环境 |
| [apostrophecms/apostrophe](https://github.com/apostrophecms/apostrophe) | `sanitize-html@版本` 独立标签对应的 PPT 富文本清理包 |
| [pipipi-pikachu/PPTist](https://github.com/pipipi-pikachu/PPTist) | 演示编辑器；目前没有正式 Release，记录 `master` 的完整提交与源码树 |

这 15 个 GitHub 来源由原有定时工作流每小时检查一次。原有 13 个来源检查正式 Release，忽略草稿和预发布；sanitize-html 检查包自己的稳定标签，不使用 Apostrophe 主程序版本；PPTist 检查 `master` 提交。任一所监控版本或 PPTist 提交改变都会触发候选构建。标签或发布身份被改写会停止并要求人工核实。所有耦合的 `@univerjs/*` 包使用同一个精确 SDK 版本。

企业微信 SDK 使用独立的定时检测流程，默认每小时第 41 分钟检查官方 npm `dist-tags.latest` 指向的正式 `x.y.z` 版本。核验包归档 SHA-512、MIT 许可与本项目使用的 SDK 接口契约后，只更新固定版本资源、来源与完整性记录，再触发现有镜像构建流程。它不追踪 beta 等预发布或带构建元数据的版本，不自动降级；同一版本的完整性身份被改写会停止并要求核实。应用测试、生产构建和镜像验证全部通过后才发布新日期镜像，失败不会发布。镜像内的 SDK 仍以固定版本、同源资源及 SRI 提供，不在运行时加载浮动版本；该镜像的实际 SDK 版本、版本变化和官方 npm 链接列在对应 Release 中。具体调度以 [企业微信 SDK 工作流](.github/workflows/wecom-sdk-watch.yml)为准，实际运行见 [Actions](https://github.com/EternalSunLhx/Univer-Community-Publish/actions)。

上游变化通过验证并正式发布后，会产生带新构建日期时间的发行包。即使官方 Workspace 版本没变，其他组件更新也可产生新的日期发行；全部上游的实际版本或提交仍逐项列在 Release 正文中，不由本项目的日期标签替代。PPTist 会显示自身版本和提交短码，不虚构不存在的官方 Release。

候选版本必须通过兼容补丁、依赖边界、类型检查、测试、生产构建及容器验证，才会发布镜像和 `linux/amd64` 离线镜像包。Release 会按发生变化的组件提供官方更新说明与链接，并列出本次社区适配内容、验证结果及构建身份。发布复用已验证的镜像字节，不重新构建另一份产物。

监听新版本不等于承诺自动兼容。当前 Workspace 兼容层将官方稳定基线的 V25 产品接口前向移植到本应用所需的 V37；后续上游补丁冲突或接口变化会阻止发布，需要先完成适配。详见 [发布与兼容策略](docs/releases.md)。

## 支持边界

- 文字文档仅接入 `.docx`：支持常见字体、段落、列表、普通表格及行内图片。浮动图片、页眉页脚、脚注、修订、域、复杂合并等高级内容暂不支持转换，遇到此类文件会明确报错。
- 演示文稿仅接入 `.pptx`：导出保留可编辑的常见文字、图片、形状、表格等对象。复杂母版、动画、SmartArt、特殊图表及排版可能不能完整往返；音视频、宏、OLE、外部资源暂不接受导入。旧版 `.doc` / `.ppt` / `.xls` 需先转换成对应 OOXML 格式。
- Word/PPT 不提供逐字实时协同合并；并发编辑采用整文档版本冲突保护。未提交的草稿可下载为 JSON 快照（非 DOCX/PPTX），当前不支持直接导回或自动合并，需人工处理。建议编辑复杂文稿前先确认无人同时修改。
- XLSX 支持常见数据、样式、公式、多工作表和已接入资源；宏、图表、透视表、外部数据、工作簿保护等高级对象不在当前范围，不能当作完整 Microsoft Office 替代。
- 单元格图片导出使用原生入格元数据，浮动图片使用绘图锚点；两者分别保存。上传入口支持不超过 5 MiB 的 PNG/JPEG/GIF，图片宽高上限 4096 像素；裁剪、旋转和组合等效果未接入。
- 工作台讨论可随应用数据及扩展信息保留，但不等同于所有 Excel 原生 threaded comments 的互通；含未支持对象的文件会明确拒绝转换。
- 当前上限为每工作簿 20 张工作表、合计 50,000 个含内容或格式的单元格及 100 张图片，每张表最多 1,000 行、100 列。实际可用性能需结合文件和并发测试。
- 手机操作与复杂排版请用实际设备和样例检查，不承诺移动端与桌面 Excel 完全一致。
