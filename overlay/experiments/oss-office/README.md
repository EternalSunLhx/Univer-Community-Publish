# Community Office 应用 Overlay

本目录包含开源工作台、Sheets/Docs 编辑器适配、协同及 XLSX/DOCX 转换代码。PPTist 演示编辑器由根目录 `integrations/pptist` 独立构建到 `dist/client/presentation`。本应用需要经过兼容补丁处理的官方 Workspace 产品文件，不能把本目录单独复制出去直接构建。仓库不会提交完整官方上游检出、运行数据、凭据或镜像归档。

应用复用官方开源账号、空间、文件目录与权限服务，使用独立 SQLite 数据库；支持本地账号及 GitLab OAuth。编辑器仅加载社区 SDK 的公开预设与 API，采用绿色 grid Ribbon。Yjs 负责状态同步；公式、结构及插件资源等位置相关操作使用带版本的原子提交。服务器持久化确认后才显示已同步，权限仍由服务端校验。

XLSX 转换采用 ExcelJS 与明确的 OOXML 适配，区分真正的单元格图片与浮动图片。筛选、验证、条件格式、批注等资源由适配层保存；具体支持形态和未支持场景以该次 Release 验证记录为准。没有商业 SDK、CLI SDK 或 labs 运行依赖。

## 配置与数据

| 环境变量 | 用途与默认值 |
| --- | --- |
| `POC_HOST` | 监听地址，源码默认 `127.0.0.1`；容器设为 `0.0.0.0` |
| `POC_PORT` | 默认 `18084` |
| `POC_PUBLIC_ORIGIN` | 浏览器访问原点，含协议及端口，不带路径；写接口和 WebSocket 做同源校验 |
| `POC_DATA_DIR` | 数据目录；容器固定为 `/data` 并挂载到宿主机 |
| `POC_PUBLIC_DIRECTORY` | 可选静态产物目录；默认加载 `dist/client` |
| `PASSWORD_AUTH_ENABLED` | 默认 `true` |
| `REGISTRATION_ENABLED` | 默认 `true`，控制本地账号注册 |
| `OFFICE_SESSION_COOKIE_NAME` | 可选会话 Cookie 名，适合区分同一主机上的不同实例 |
| `GITLAB_ISSUER_URL` | 启用 GitLab 时填写实际实例地址 |
| `GITLAB_CLIENT_ID` / `GITLAB_CLIENT_SECRET` | Application ID 与 Secret，必须成对配置 |
| `GITLAB_CALLBACK_URL` | 可选，默认公开原点加 `/api/auth/gitlab/callback` |

布尔值使用 `true` / `false`。凭据不提供默认值。GitLab 配置与账号绑定见 [登录文档](../../../docs/gitlab.md)，群晖模板见 [compose.yaml](../../../deploy/compose.yaml)。

数据目录包含 `community-product.sqlite`、`community-install.json` 以及文档/附件存储。只允许一个进程拥有该目录，升级前停服并完整备份。应用拒绝原官方 Workspace 的 V25–V36 数据库，详见 [V25 → V37 兼容说明](../../../docs/releases.md#workspace-v25--v37-的含义)。

旧表格的 `state.bin` 和 Yjs 协同保持兼容。Word/PPT 在各自文档目录使用 `content.json` 保存原生编辑快照，执行带版本号的原子写入；并发保存冲突会返回 409，客户端保留草稿。所有类型复用同一套账号、文件目录与服务端权限，Excel 的单元格图片菜单不会出现在 Word/PPT 中。

## 本地构建

先在发布仓库根目录准备来源计划，并物化到仓库之外的新目录：

```sh
python ci/prepare.py plan --output ../univer-plan.json
python ci/prepare.py materialize --plan ../univer-plan.json --output ../univer-community-source
```

Node.js 版本必须与计划中选定的精确版本一致，且不低于 24；包管理器为 `pnpm@11.24.0`。正式镜像构建入口：

```sh
bash ci/build-image.sh ../univer-community-source ../univer-community-source/source-provenance.json ../univer-build-output
```

输出目录必须为空。该入口依次解析锁文件、使用冻结锁文件安装依赖、执行 `pnpm typecheck`、`pnpm test`、`pnpm build`，审计依赖并验证最终镜像。构建需要 Linux x64 与可用 Docker。

发行使用北京时间（UTC+8）的日期时间标识 `YYYYMMDD-HHmm`，精确到分钟，不带构建序号。Git 标签为 `univer-community-YYYYMMDD-HHmm`，Release 标题如 `Univer Community 20261128-0834`；包内 Docker 镜像名称固定为 `univer-community`，镜像标签只有日期。同一分钟的发行标识已占用时会停止发布而不覆盖已有产物。官方 Workspace 与其他依赖的版本单独记录。

手动上传的附件只有 `univer-community-YYYYMMDD-HHmm-linux-amd64.tar` 与 `SHA256SUMS` 两个，校验文件只含该 tar 的一行 SHA-256。新发行使用新日期时间标识，不覆盖旧附件。从同一个 Release 下载两个文件，并运行 `sha256sum -c SHA256SUMS` 校验。全部上游组件的真实版本、镜像摘要和验证结果直接列在正文，详细日志在对应 Actions 工件中。

部署 YAML 从[主 README](../../../README.md#4-填写-yaml)或[仓库模板](../../../deploy/compose.yaml)复制，镜像引用填写 `univer-community:日期`，例如 `univer-community:20261128-0834`。默认 `pull_policy: never`，必须先导入 tar；群晖镜像列表应显示名称 `univer-community` 与单独的日期标签。可选在线引用为 `ghcr.io/eternalsunlhx/univer-community:YYYYMMDD-HHmm`，在线拉取需调整拉取策略或先手动拉取。

开发时在物化后的 `experiments/oss-office` 中工作，不修改临时检出的官方上游；改动应回到本仓库 overlay 或显式补丁。已安装与该次计划匹配的锁定依赖后，可运行：

```sh
pnpm typecheck
pnpm test
pnpm build
POC_HOST=127.0.0.1 POC_PORT=18084 POC_PUBLIC_ORIGIN=http://127.0.0.1:18084 pnpm start
```

HTTP 本机地址可用于本地账户调试；正式 GitLab 非本机回调需 HTTPS。手机界面、复杂 Excel 格式与大型文件需要针对性验证，不作完整兼容或固定并发容量承诺。
