# 更新监听与发布验证

发布配置以根目录 [release-config.json](../release-config.json) 为准。`upstream-watch.yml` 每小时检查配置的官方 Release、包标签及 PPTist 分支提交；`synology-release.yml` 构建并发布通过验证的候选版本。GitHub 定时任务可能排队或延迟，因此不是实时更新承诺。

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
| sanitize-html | `apostrophecms/apostrophe` 的 `sanitize-html@MAJOR.MINOR.PATCH` 标签与包内版本 |
| PPTist | `pipipi-pikachu/PPTist` 的 `master` 提交及包内版本 |

共 15 个官方来源。原有 13 个选择正式 Release，排除 draft、prerelease 和非稳定版本标签；sanitize-html 使用包自身稳定标签；PPTist 目前没有 GitHub Release，因此检查分支提交，记录完整 SHA 和源码树，不伪装成正式发行。候选矩阵记录版本、来源身份及指纹；任一被监控版本或 PPTist 提交改变都可触发构建，即使 Workspace 版本未变。

同一版本的标签、提交或发布身份被改写时会停止并要求人工核实；PPTist 分支的新提交属于正常候选更新，即使其 package.json 版本未变。仅修改 Release 说明文案不会触发新构建。

Watcher 只在本仓库的 `main` 上调度固定工作流，并传入核对过的上游身份。已有成功发布或已有构建尝试时避免重复调度；失败或取消的尝试需要手动重试。每次构建还会重新核对矩阵，防止检查后上游又发生变化。

## 适配与验证

流水线按以下顺序执行，任一阶段失败即停止发布：

1. 固定官方 Workspace Release 的提交与源码树，只在临时目录拉取。
2. 严格检查并应用显式兼容补丁，抽取清单中的产品文件，再叠加本仓库 overlay。
3. 按组件矩阵更新运行依赖，所有 `@univerjs/*` 固定为同一精确 SDK 版本；PPTist 使用所选提交的锁文件，严格应用独立适配并构建，记录依赖与对应源码摘要。
4. 执行类型检查、应用测试、生产构建及源码/运行依赖边界审计。
5. 构建 `linux/amd64`、`1026:100` 的镜像，验证实际镜像，再从同一镜像导出离线 `.tar`。
6. 发布已经通过验证的镜像与归档，保留来源、校验和及验证记录；不在发布阶段重新构建镜像。

Release 正文按**发生变化的组件**列出官方更新摘要和原始 Release 链接，并直接展示组件清单、本次 Community 适配功能、修复、验证结果、镜像标签与摘要及离线包 SHA-256。官方新增某功能不代表社区适配立即具备该功能，必须以本次适配和验证说明为准。

## 日期发行标识与上游版本

本项目使用北京时间（UTC+8）的构建日期时间作为发行标识，格式为 `YYYYMMDD-HHmm`，精确到分钟。日期标识对应本次构建，全部上游组件的版本单独记录。新发行不会覆盖旧附件；若同一分钟的标识已经被占用，发布会停止，不覆盖原镜像或附件。

| 项目 | 格式 |
| --- | --- |
| Release 标题示例 | `Univer Community 20261128-0834` |
| 实际 Git 标签 | `univer-community-YYYYMMDD-HHmm` |
| 离线 Docker 镜像名称 | `univer-community` |
| Docker 镜像标签 | `YYYYMMDD-HHmm` |
| 群晖本地镜像引用 | `univer-community:YYYYMMDD-HHmm` |
| 可选在线 GHCR 引用 | `ghcr.io/eternalsunlhx/univer-community:YYYYMMDD-HHmm` |
| 离线镜像附件 | `univer-community-YYYYMMDD-HHmm-linux-amd64.tar` |
| 校验附件 | `SHA256SUMS`，只含上方 tar 的一行 SHA-256 |

例如，构建时间是北京时间 `20261128-0834`，Git 标签就是 `univer-community-20261128-0834`，tar 文件名为 `univer-community-20261128-0834-linux-amd64.tar`，包内镜像是 `univer-community:20261128-0834`。这只是格式示例，真实时间以实际 Release 为准。全部官方上游的版本仍逐项保留在正文和构建记录中。请从同一个 Release 下载两个附件，并运行 `sha256sum -c SHA256SUMS`。

Compose 从[README 完整示例](../README.md#4-填写-yaml)或[仓库模板](../deploy/compose.yaml)复制，填写正文或导入镜像列表中的真实日期。默认使用本地 `univer-community:日期` 和 `pull_policy: never`，不会自动查询 Docker Hub 或 GHCR。Release 不另附 YAML、JSON 清单或日志；完整构建来源、锁文件和验证日志保留在对应 Actions 工件中。构建记录可追溯官方组件身份、维护提交、兼容补丁与文件清单摘要、锁文件摘要、基础镜像摘要、实际镜像身份和归档 SHA-256。当前只发布固定镜像标签，没有浮动 `latest`，实际产物以对应 Release 的两个附件为准。

包管理器对未选定的依赖保留 24 小时发布年龄策略。准备阶段只对官方版本矩阵明确映射的**直接包名与精确版本**生成排除项，使刚正式发布的上游直接依赖可进入验证；不生成通配排除，也不整体关闭其他新依赖的等待策略。

## Workspace V25 → V37 的含义

当前 [产品文件清单](../ci/product-files.json) 以**官方 Workspace 稳定 `v0.7.1`** 的 SQLite V25 为基线；这里是上游版本，和前文按日期生成的社区发行标识属于两套记录。显式前向移植补丁补入所需的较新产品接口，再应用 Community 的 GitLab 与依赖边界适配，使本应用使用 V37。补丁来源涉及 V36 产品接口，不应描述成“原版稳定版已经包含这些接口”。

这是**源码兼容补丁**，不是用户数据库自动升级器。应用只创建新 Community 数据库，或打开已有、归属本应用的 V37 数据库；拒绝直接接管原官方 V25–V36 数据库。

新上游 Release 不保证能自动应用这份补丁。补丁冲突、产品接口变化、数据库不兼容、SDK 版本耦合变化或验证失败都会阻止发布；维护者需修改适配、补齐测试后重新构建。自动监听负责发现候选版本，不能代替兼容维护。
