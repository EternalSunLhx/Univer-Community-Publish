# Univer Community：群晖开源在线 Office 工作台

面向群晖的开源 Office 工作台维护与发布仓库。基于官方 Workspace 的账号、文件与权限代码，接入 Univer Sheets、Univer Docs 和 PPTist，提供 Excel、Word、PPT 三类文件的新建、编辑、保存以及 `.xlsx`、`.docx`、`.pptx` 导入导出。共用 GitLab 登录、SQLite 用户与空间、分享权限。项目由社区维护，不是 Univer 官方发行版。

浏览器登录后可管理文件夹、个人空间和团队空间，给同事授予只读或编辑权限，再打开对应的编辑器。账号和权限由本应用管理，不需要接入 FileBrowser，也不需要部署 ONLYOFFICE。旧版镜像仅支持表格；三类编辑器以包含本次适配的新发行版为准。

## 与官方项目是什么关系

| 部分 | 本项目使用方式 |
| --- | --- |
| 官方 [Univer Workspace](https://github.com/dream-num/univer-workspace) | 选取开源账号、SQLite、空间、目录与权限代码，并应用显式兼容补丁 |
| 官方 [Univer](https://github.com/dream-num/univer) | 使用社区 SDK、绿色多行 grid Ribbon 和公开功能预设 |
| [PPTist](https://github.com/pipipi-pikachu/PPTist) | 独立的开源演示编辑器、放映与可编辑 PPTX 转换，使用 AGPL-3.0 |
| 本仓库适配层 | 接入 GitLab、Yjs 协同、文档版本保存、OOXML 转换与图片，提供群晖镜像发布流程 |

Excel 协同使用 **Yjs + 本应用的版本化提交服务**，XLSX 转换使用 **ExcelJS + fflate + fast-xml-parser + OOXML 适配代码**。Word 使用 Univer Docs 开源预设与本项目的 DOCX 转换；PPT 使用 PPTist、pptxtojson 与 PptxGenJS。

Word/PPT 采用整份文档的版本比较保存。保存期间继续输入会排队提交；同时修改同一文件会提示版本冲突并保留本页草稿，需下载草稿或重新读取后处理。它们暂未接入逐字实时协同合并，Excel 继续使用原有 Yjs 通道。现有表格、账号、空间与分享数据保持兼容。

同目录新建或导入文件撞名时，自动使用 `名称 (2)`、`名称 (3)` 等可用序号；新建弹窗直接预填可用名称，手动输入后离开名称框时也会检查并建议序号。多人同时新建时以服务器最终分配为准。手动重命名撞名会提示冲突并保留原文件。名称比较忽略首尾空格、英文大小写及 Unicode 的等价写法，文档类型与文件夹共用目录名称。不同目录或空间可以同名；历史已有的重名文件保留原名，不在升级时批量修改。

删除文件或父文件夹、移动文件和修改权限，会与正在提交的编辑按顺序处理：已获准的保存先完成，随后删除或撤权生效；之后旧页面的保存、导入和资源请求会重新校验权限，不会把文件写回回收站外。网页在前台约每 3 秒复核目录与访问权限，回到标签页时立即复核；网络和后台标签页节流可能增加延迟。失去权限时停止继续编辑，保留本页未保存草稿供下载，权限恢复后需重新打开或读取服务器版本。

应用不依赖商业 SDK，不需要填写商业 License。构建检查拒绝商业 SDK、Univer CLI SDK 和 labs 包进入运行依赖或应用产物。它采用官方开源代码和公开 API，但不等于完整复制官方 Workspace 全部产品功能。

## 能做什么

| 功能 | 当前应用范围 |
| --- | --- |
| 账号 | 本地账号注册/密码登录、GitLab OAuth、已有账号显式绑定 GitLab |
| 文件工作台 | 文件夹、个人/团队空间、重命名、回收站与恢复、只读/编辑分享权限 |
| 表格编辑 | 多工作表、文字/数字/公式、常见格式、行列操作、合并、冻结和隐藏 |
| 开源功能预设 | 条件格式、筛选、排序、数据验证、超链接、查找替换、备注、表格、讨论批注 |
| Word 编辑 | 文字、常见字体格式、段落、列表、普通表格和行内图片；DOCX 导入/导出 |
| PPT 编辑 | 幻灯片、文字、图片、形状、表格、图表与放映；PPTX 导入/可编辑导出 |
| 协同与保存 | Excel 多浏览器同步；Word/PPT 自动保存及版本冲突保护；服务端确认后显示已保存 |
| 文件与图片 | `.xlsx` / `.docx` / `.pptx` 导入/导出；Excel 独有单元格/浮动图片菜单，Word/PPT 使用自身图片入口 |

具体兼容形态以该版本的适配和验证记录为准。复杂 Office 文件可能包含未支持的对象或出现排版差异；请先用实际文件验证。详见下方[支持边界](#支持边界)。

## 群晖部署：先导入镜像，再创建项目

适用于 **`linux/amd64` 群晖**，需要 Container Manager。默认服务名 `office-univer`、端口 `18084`、运行身份 `1026:100`、重启策略 `always`。

镜像与离线包只在完整构建验证通过后发布，以 [Releases](https://github.com/EternalSunLhx/Univer-Community-Publish/releases) 实际出现的附件为准。群晖无法访问 GHCR 时，直接使用离线包，不必先解决在线拉取。

### 1. 准备目录和权限

在 File Station 中创建项目目录 `/volume1/docker/univer-community`，持久化数据放在它的 `data` 子目录。首次部署使用全新目录。

通过 SSH 执行 `id 实际群晖用户名` 确认 UID/GID。下面按 `1026:100` 配置；若不同，Compose 的 `user` 和目录属主必须一起调整：

```sh
sudo mkdir -p /volume1/docker/univer-community/data
sudo chown 1026:100 /volume1/docker/univer-community/data
sudo chmod 700 /volume1/docker/univer-community/data
```

### 2. 下载镜像包并记录 Release 信息

发行标识采用**北京时间（UTC+8）的构建日期和时间**，格式为 `YYYYMMDD-HHmm`，例如 `20261128-0834`。Release 标题显示为 `Univer Community 20261128-0834`，实际 Git 标签为 `univer-community-20261128-0834`。时间精确到分钟，用来区分同一天的多次构建，不带构建序号。

手动上传的附件只有两个：离线 `.tar` 镜像包和 `SHA256SUMS` 校验文件。从同一个 Release 下载两个文件，放在同一目录。`SHA256SUMS` 只包含该镜像包的一行 SHA-256；上游组件各自的版本、真实镜像标签、摘要及验证结果直接列在 Release 正文。离线包文件名采用：

```text
univer-community-YYYYMMDD-HHmm-linux-amd64.tar
# 例如：univer-community-20261128-0834-linux-amd64.tar
```

**Release 标题、Git 标签和 tar 文件名都没有构建序号。** 新发行使用新的日期时间标识，不覆盖旧附件。上述时间只是格式示例，不是固定下载文件名；请保存实际 Release 页面地址，并确保镜像包和 `SHA256SUMS` 来自同一次发行。详细日志保留在对应 Actions 工件中。

### 3. 在 Container Manager 导入 tar

打开 **Container Manager → 镜像 → 操作 → 导入 → 从文件添加**，选择下载的 `.tar`。等镜像出现在列表后，核对它的仓库和标签。这里导入的是镜像文件，使用镜像页面的导入入口。[群晖镜像操作说明](https://kb.synology.com/index.php/en-us/DSM/help/ContainerManager/docker_image?version=7)

导入后，群晖镜像列表中的**名称是 `univer-community`，标签只包含日期时间**，例如 `20261128-0834`。离线部署使用：

```text
univer-community:YYYYMMDD-HHmm
# 例如：univer-community:20261128-0834
```

Docker 标签与 Git 标签分开：Docker 是 `名称:日期`，Git 标签保留项目名前缀，例如 `univer-community-20261128-0834`；tar 文件名再加平台后缀。不要把完整 Git 标签或 tar 文件名填入 Docker 标签位置。官方 Workspace、Univer SDK 及其他依赖的版本另列在 Release 正文中。目前只发布固定日期标签，没有浮动 `latest`。

### 4. 填写 YAML

从以下完整示例或[仓库模板](deploy/compose.yaml)复制 YAML，保存为 `/volume1/docker/univer-community/compose.yaml`，再填入所选 Release 的真实镜像标签和实际环境值：

```yaml
services:
  office-univer:
    # 【必改】先导入 tar，再填写 Release 正文中的日期标签，例如 20261128-0834。
    image: univer-community:REPLACE_WITH_DATE_TAG
    pull_policy: never
    container_name: office-univer
    platform: linux/amd64
    # 【按实际确认】与 data 目录的 UID:GID 一致。
    user: "1026:100"
    restart: always
    ports:
      # 【可选】只改左侧可改变群晖对外端口；同步修改下面的访问地址。
      - "18084:18084"
    environment:
      NODE_ENV: production
      POC_HOST: "0.0.0.0"
      POC_PORT: "18084"
      POC_DATA_DIR: /data
      # 【必改】浏览器实际访问地址，含协议和端口，不带路径。
      # 192.0.2.10 是文档示例，必须换成真实 NAS IP 或访问域名。
      POC_PUBLIC_ORIGIN: "http://192.0.2.10:18084"
      # 【可选】首次保留本地登录/注册，验证 GitLab 后再关闭。
      PASSWORD_AUTH_ENABLED: "true"
      REGISTRATION_ENABLED: "true"
      OFFICE_SESSION_COOKIE_NAME: office_community_session
      # 【可选】不用 GitLab 时保持空；启用时填写 issuer、ID 和 secret。
      GITLAB_ISSUER_URL: ""
      GITLAB_CLIENT_ID: ""
      GITLAB_CLIENT_SECRET: ""
      # 留空自动使用 POC_PUBLIC_ORIGIN + /api/auth/gitlab/callback。
      GITLAB_CALLBACK_URL: ""
    volumes:
      - /volume1/docker/univer-community/data:/data
```

配置值填写方法：

| 值 | 怎么填 |
| --- | --- |
| `image` | 默认离线使用 `univer-community:日期`，例如 `univer-community:20261128-0834`；日期从同次 Release 正文或导入列表复制 |
| `pull_policy` | 默认 `never`，必须先导入对应 tar；本地没有镜像时直接报错，不尝试 Docker Hub 或 GHCR |
| `user` | 与数据目录属主一致，模板为 `1026:100` |
| `ports` | 左侧是群晖端口，右侧 `18084` 为容器端口 |
| `POC_PUBLIC_ORIGIN` | 浏览器真正使用的协议、主机名和端口，例如 `https://office.example.test:18443`；示例域名需替换 |
| `GITLAB_ISSUER_URL` | GitLab 的 HTTPS 根地址，含实际端口，不加路径、查询或片段 |
| `GITLAB_CLIENT_ID` | OAuth Application ID，不是用户名 |
| `GITLAB_CLIENT_SECRET` | OAuth Secret，不是登录密码、PAT 或 JWT；不用时留空 |
| `GITLAB_CALLBACK_URL` | 可留空自动生成；显式填写时须与 GitLab Application 中的回调完全一致 |
| `PASSWORD_AUTH_ENABLED` | `true` 开启本地密码登录；GitLab 调通后可改 `false` |
| `REGISTRATION_ENABLED` | 控制本地账号注册；关闭后不阻止 GitLab 首次登录创建身份 |

默认 YAML 已设置 `pull_policy: never`，所以必须先导入同次 tar。如果提示找不到镜像，检查镜像列表中是否确有名称 `univer-community` 和填写的日期标签。服务名和容器名仍为 `office-univer`，它们不影响镜像名称。

可选在线部署使用 `ghcr.io/eternalsunlhx/univer-community:YYYYMMDD-HHmm`，同样只用日期作标签。在线模式需把 `image` 改为这个完整地址，并将 `pull_policy` 改为 `missing`；也可以先手动拉取，再保留 `never`。能访问 GHCR 时也可固定 Release 记录的仓库摘要。离线部署无需使用 GHCR 名称或依赖其可访问性。

### 5. 创建并启动群晖项目

打开 **Container Manager → 项目 → 新增/创建**，项目名填写 `univer-community`，路径选择 `/volume1/docker/univer-community`，来源选择上传现有 Compose，上传刚修改的 `compose.yaml`。确认后启动项目。[群晖项目向导说明](https://kb.synology.com/en-global/DSM/help/ContainerManager/docker_project)

在项目或容器详情中检查：`office-univer` 正在运行、健康检查变成健康、日志没有权限或配置错误。启动后若访问地址不一致，请先核对 `POC_PUBLIC_ORIGIN`；它也用于写接口和 WebSocket 同源校验。本文不涉及反向代理软件的设置。

SSH 等价流程如下，文件名按实际下载版本替换：

```sh
cd /volume1/docker/univer-community
sha256sum -c SHA256SUMS
# 确认镜像包显示 OK 后，再导入。
sudo docker image load -i univer-community-20261128-0834-linux-amd64.tar
sudo docker compose -f compose.yaml config --quiet
sudo docker compose -f compose.yaml up -d --pull never
sudo docker compose -f compose.yaml ps
sudo docker compose -f compose.yaml logs --tail=100 office-univer
```

### 6. 首次登录与 GitLab

先打开配置的访问地址，用本地注册创建账户，验证能登录和创建文件。

启用 GitLab 时，在 GitLab 创建 OAuth Application，开启 **Confidential**，勾选 **`read_user`**。回调填写工作台公开地址加 `/api/auth/gitlab/callback`，例如 `https://office.example.test:18443/api/auth/gitlab/callback`；把 Application ID 和 Secret 填入 YAML，重新创建容器。

非本机 GitLab 回调需 HTTPS，普通 NAS 内网 IP 的 HTTP 地址适合先测试本地账号。已有本地账户应先在个人设置中显式绑定 GitLab；系统不会仅凭同名或同邮箱合并账户。GitLab 用户进入后，仍由本工作台的空间和文件权限决定能访问哪些内容，不自动按 GitLab 群组授权。

验证授权、回调、退出再登录成功后，可将 `PASSWORD_AUTH_ENABLED` 和 `REGISTRATION_ENABLED` 都改为 `"false"`，只保留 GitLab。详细步骤见 [GitLab 配置](docs/gitlab.md)。

### 7. 验证一次完整文档流程

分别新建 Excel、Word、PPT，编辑后等待显示“已保存”，返回文件列表再重新打开。导入实际 XLSX、DOCX、PPTX，修改后导出，并用桌面 Office 检查内容和排版。Excel 另测试单元格图片、浮动图片和双浏览器协同；Word/PPT 用双浏览器测试并发修改的冲突提示。用另一账号验证只读和编辑分享，最后重启容器确认文件、图片和权限仍在。

PPT 编辑器的“源码 / AGPL-3.0”入口提供运行版本的对应源码；部署产物内同时包含 `/presentation/source.tar.gz` 和 `/presentation/LICENSE.txt`，无需额外联网下载。PPTist 及其适配按 AGPL-3.0 提供，其他组件各自保留原许可证。

升级前**停服务并完整备份 data 目录**，再导入新镜像、更新版本标签并启动。回退时同时恢复旧镜像和与之匹配的数据备份，不能只换回镜像。具体操作见 [部署、备份与回退](docs/deployment.md)。

- [群晖部署、离线导入与备份](docs/deployment.md)
- [GitLab 登录配置](docs/gitlab.md)
- [更新监听、发布验证与兼容补丁](docs/releases.md)
- [应用结构与本地构建](overlay/experiments/oss-office/README.md)

## 自动更新与发布

[release-config.json](release-config.json) 维护以下 **15 个官方来源**：

| 官方仓库 | 在本项目中的作用 |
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

GitHub Actions 每小时检查一次。原有 13 个来源检查正式 Release，忽略草稿和预发布；sanitize-html 检查包自己的稳定标签，不使用 Apostrophe 主程序版本；PPTist 检查 `master` 提交。任一所监控版本或 PPTist 提交改变都会触发候选构建。标签或发布身份被改写会停止并要求人工核实。所有耦合的 `@univerjs/*` 包使用同一个精确 SDK 版本。

上游变化通过验证并正式发布后，会产生带新构建日期时间的发行包。即使官方 Workspace 版本没变，其他组件更新也可产生新的日期发行；全部上游的实际版本或提交仍逐项列在 Release 正文中，不由本项目的日期标签替代。PPTist 会显示自身版本和提交短码，不虚构不存在的官方 Release。

候选版本必须通过兼容补丁、依赖边界、类型检查、测试、生产构建及容器验证，才会发布镜像和 `linux/amd64` 离线镜像包。Release 会按发生变化的组件提供官方更新说明与链接，并列出本次社区适配内容、验证结果及构建身份。发布复用已验证的镜像字节，不重新构建另一份产物。

监听新版本不等于承诺自动兼容。当前 Workspace 兼容层将官方稳定基线的 V25 产品接口前向移植到本应用所需的 V37；后续上游补丁冲突或接口变化会阻止发布，需要先完成适配。详见 [发布与兼容策略](docs/releases.md)。

## 支持边界

- 文字文档仅接入 `.docx`：支持常见字体、段落、列表、普通表格及行内图片。浮动图片、页眉页脚、脚注、修订、域、复杂合并等高级内容暂不支持转换，遇到此类文件会明确报错。
- 演示文稿仅接入 `.pptx`：导出保留可编辑的常见文字、图片、形状、表格等对象。复杂母版、动画、SmartArt、特殊图表及排版可能不能完整往返；音视频、宏、OLE、外部资源暂不接受导入。旧版 `.doc` / `.ppt` / `.xls` 需先转换成对应 OOXML 格式。
- Word/PPT 不提供逐字实时协同合并；并发编辑采用版本冲突保护，未提交的草稿可以下载保存。建议编辑复杂文稿前先确认无人同时修改。
- XLSX 支持常见数据、样式、公式、多工作表和已接入资源；宏、图表、透视表、外部数据、工作簿保护等高级对象不在当前范围，不能当作完整 Microsoft Office 替代。
- 单元格图片导出使用原生入格元数据，浮动图片使用绘图锚点；两者分别保存。上传入口支持不超过 5 MiB 的 PNG/JPEG/GIF，图片宽高上限 4096 像素；裁剪、旋转和组合等效果未接入。
- 工作台讨论可随应用数据及扩展信息保留，但不等同于所有 Excel 原生 threaded comments 的互通；含未支持对象的文件会明确拒绝转换。
- 当前上限为每工作簿 20 张工作表、合计 50,000 个含内容或格式的单元格及 100 张图片，每张表最多 1,000 行、100 列。实际可用性能需结合文件和并发测试。
- 手机操作与复杂排版请用实际设备和样例检查，不承诺移动端与桌面 Excel 完全一致。
