# 更新监听与发布验证

发布配置以根目录 [release-config.json](../release-config.json) 为准。`upstream-watch.yml` 每小时检查正式上游 Release；`synology-release.yml` 构建并发布通过验证的候选版本。GitHub 定时任务可能排队或延迟，因此不是实时更新承诺。

## 监听范围

| 组件 | 官方发布源 |
| --- | --- |
| Workspace | `dream-num/univer-workspace` |
| Univer 全部耦合编辑器包 | `dream-num/univer` |
| Yjs | `yjs/yjs` |
| ExcelJS | `exceljs/exceljs` |
| fflate | `101arrowz/fflate` |
| fast-xml-parser | `NaturalIntelligence/fast-xml-parser` |
| Express | `expressjs/express` |
| ws | `websockets/ws` |
| Pino | `pinojs/pino` |
| pino-http | `pinojs/pino-http` |
| prom-client | `prometheus/client_js` |
| React / React DOM | `react/react` |
| Node.js | `nodejs/node` |

共 13 个发布源。选择符合配置标签格式的正式 Release，排除 draft、prerelease 和非稳定版本标签。候选矩阵记录版本、发布身份及指纹；任一组件出现新的稳定版本都可触发构建，即使 Workspace 版本未变。

同一版本的标签、提交或发布身份被改写时会停止并要求人工核实，不当作普通更新自动重建；仅修改官方说明文案不会触发新构建。

Watcher 只在本仓库的 `main` 上调度固定工作流，并传入核对过的上游身份。已有成功发布或已有构建尝试时避免重复调度；失败或取消的尝试需要手动重试。每次构建还会重新核对矩阵，防止检查后上游又发生变化。

## 适配与验证

流水线按以下顺序执行，任一阶段失败即停止发布：

1. 固定官方 Workspace Release 的提交与源码树，只在临时目录拉取。
2. 严格检查并应用显式兼容补丁，抽取清单中的产品文件，再叠加本仓库 overlay。
3. 按 13 组件矩阵更新运行依赖，所有 `@univerjs/*` 固定为同一精确 SDK 版本；生成并记录该次锁文件。
4. 执行类型检查、应用测试、生产构建及源码/运行依赖边界审计。
5. 构建 `linux/amd64`、`1026:100` 的镜像，验证实际镜像，再从同一镜像导出离线 `.tar`。
6. 发布已经通过验证的镜像与归档，保留来源、校验和及验证记录；不在发布阶段重新构建镜像。

Release 正文按**发生变化的组件**列出官方更新摘要和原始 Release 链接，并直接展示组件清单、本次 Community 适配功能、修复、验证结果、镜像标签与摘要及离线包 SHA-256。官方新增某功能不代表社区适配立即具备该功能，必须以本次适配和验证说明为准。

Release 大标题为 `workspace-vX.Y.Z`，不显示构建号；内部 Release tag 和 Docker 镜像标签仍为唯一的 `workspace-vX.Y.Z-build.N`。手动上传的附件只有 `univer-community-vX.Y.Z-linux-amd64.tar` 与 `SHA256SUMS` 两个，tar 文件名保持不变，校验文件只包含该镜像包的一行 SHA-256。相同 Workspace 版本的依赖更新可产生标题相同、tar 文件同名的不同 Release；请从同一个 Release 下载两个附件，使用 `sha256sum -c SHA256SUMS` 校验，并保存页面地址和正文中的完整镜像标签。

Compose 从[README 完整示例](../README.md#4-填写-yaml)或[仓库模板](../deploy/compose.yaml)复制，并填写 Release 正文或导入镜像列表中的真实标签。Release 不另附 YAML、JSON 清单或日志；完整构建来源、锁文件和验证日志保留在对应 Actions 工件中。构建记录可追溯官方组件身份、维护提交、兼容补丁与文件清单摘要、锁文件摘要、基础镜像摘要、实际镜像身份和归档 SHA-256。当前只发布固定镜像标签，没有浮动 `latest`，实际产物以对应 Release 的两个附件为准。

包管理器对未选定的依赖保留 24 小时发布年龄策略。准备阶段只对官方版本矩阵明确映射的**直接包名与精确版本**生成排除项，使刚正式发布的上游直接依赖可进入验证；不生成通配排除，也不整体关闭其他新依赖的等待策略。

## Workspace V25 → V37 的含义

当前 [产品文件清单](../ci/product-files.json) 以官方稳定 `v0.7.1` 的 SQLite V25 为基线。显式前向移植补丁补入所需的较新产品接口，再应用 Community 的 GitLab 与依赖边界适配，使本应用使用 V37。补丁来源涉及 V36 产品接口，不应描述成“原版稳定版已经包含这些接口”。

这是**源码兼容补丁**，不是用户数据库自动升级器。应用只创建新 Community 数据库，或打开已有、归属本应用的 V37 数据库；拒绝直接接管原官方 V25–V36 数据库。

新上游 Release 不保证能自动应用这份补丁。补丁冲突、产品接口变化、数据库不兼容、SDK 版本耦合变化或验证失败都会阻止发布；维护者需修改适配、补齐测试后重新构建。自动监听负责发现候选版本，不能代替兼容维护。
