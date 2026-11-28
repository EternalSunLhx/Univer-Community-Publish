# 群晖部署与升级

使用支持 `linux/amd64` 的群晖 Container Manager。应用以 `1026:100` 运行；若实际群晖用户 UID/GID 不同，应同步调整 Compose 与目录权限。一个数据目录只运行一个应用进程，不要用多个容器共享写入同一目录。

## 首次部署

1. 确认 CPU 架构为 `amd64`，安装 Container Manager。通过 SSH 的 `id 实际用户名` 确认 UID/GID。
2. 在 File Station 创建项目目录 `/volume1/docker/univer-community`，并准备全新的持久化目录。下面以 `1026:100` 为例，让运行用户可以读写：

```sh
sudo mkdir -p /volume1/docker/univer-community/data
sudo chown 1026:100 /volume1/docker/univer-community/data
sudo chmod 700 /volume1/docker/univer-community/data
```

3. 打开 [Releases](https://github.com/EternalSunLhx/Univer-Community-Publish/releases)，从同一个 Release 下载 `.tar` 镜像包和 `SHA256SUMS`，放在同一目录。这是全部两个手动上传的附件；校验文件只包含该镜像包的一行 SHA-256。Release 正文直接列出完整镜像标签、摘要、组件版本及验证结果；保存页面地址和这些信息。
4. 在这两个文件所在目录运行 `sha256sum -c SHA256SUMS`，确认镜像包显示 `OK`，再在 **Container Manager → 镜像 → 操作 → 导入 → 从文件添加** 中导入镜像包，等镜像出现在列表。离线导入不要求 NAS 先能访问 GHCR。[群晖镜像导入说明](https://kb.synology.com/index.php/en-us/DSM/help/ContainerManager/docker_image?version=7)
5. 从[主 README 的完整示例](../README.md#4-填写-yaml)或[仓库模板](../deploy/compose.yaml)复制 YAML，保存为项目目录中的 `compose.yaml`。把 `REPLACE_WITH_DATE_TAG` 换成 Release 正文或导入列表中的日期，例如 `20261128-0834`；完整镜像引用是 `univer-community:20261128-0834`。默认 `pull_policy: never` 要求先完成镜像导入。填写实际 `POC_PUBLIC_ORIGIN`；例如 `http://192.0.2.10:18084` 中的文档示例 IP 必须替换。HTTPS 地址也须包含实际端口，不加路径。
6. 打开 **Container Manager → 项目 → 新增/创建**，项目名用 `univer-community`，路径选项目目录，来源上传修改好的 Compose，然后启动。[群晖项目向导](https://kb.synology.com/en-global/DSM/help/ContainerManager/docker_project)
7. 在项目详情检查容器状态、健康检查和日志。后续配置变更可通过项目的 YAML 配置页面应用；不能只修改一份未被项目采用的本地文件。

SSH 的等价启动步骤在离线导入后执行：

```sh
cd /volume1/docker/univer-community
sudo docker compose -f compose.yaml config --quiet
sudo docker compose -f compose.yaml up -d --pull never
sudo docker compose -f compose.yaml ps
sudo docker compose -f compose.yaml logs --tail=100 office-univer
```

打开配置的访问地址创建本地账户。密码登录和本地注册默认开启，首次不要在没有其他登录方式时关闭。GitLab 配好并验证授权、回调、退出再登录成功后，可以按 [GitLab 文档](gitlab.md) 关闭本地入口。

最后新建一份文档，验证文字/数字编辑、保存状态、第二个浏览器协同、只读分享、图片插入、XLSX 导出及重新打开。重启容器后再检查文件仍然存在。日志出现 `permission denied` 时，检查 `data` 的属主和群晖共享文件夹 ACL 是否允许该 UID/GID 读写。

`18084:18084` 左侧是群晖端口，右侧是容器端口。只改左侧可以避开宿主机端口冲突，同时更新 `POC_PUBLIC_ORIGIN`。容器中的 `POC_HOST=0.0.0.0`、`POC_PORT=18084` 和 `/data` 挂载保持模板值即可。

反向代理需支持 WebSocket，并与 `POC_PUBLIC_ORIGIN` 的协议、主机名和端口一致；浏览器跨域访问写接口会被拒绝。镜像内置健康检查访问容器内部 `/poc/health`。

## 离线镜像

离线镜像使用命名格式 `univer-community-YYYYMMDD-HHmm-linux-amd64.tar`，例如 `univer-community-20261128-0834-linux-amd64.tar`。日期时间为北京时间（UTC+8），精确到分钟，是本项目的构建发行标识，不是官方 Workspace 版本。Git 标签是 `univer-community-YYYYMMDD-HHmm`；Docker 镜像名称固定为 `univer-community`，标签只有 `YYYYMMDD-HHmm`。将同一 Release 的镜像包与 `SHA256SUMS` 放在同一目录，校验通过后再导入，或执行以下示例：

```sh
sha256sum -c SHA256SUMS
sudo docker image load -i univer-community-20261128-0834-linux-amd64.tar
```

示例日期时间换成实际附件名。每次新的正式构建，包括只有依赖更新的构建，都会记录精确到分钟的发行时间，用于区分同一天的不同产物；不替换旧附件。13 个官方组件的实际版本另列在 Release 正文中。Release 不另附 Compose、JSON 清单或日志；详细日志可在对应 Actions 工件中查看。

离线导入后，镜像列表应显示名称 `univer-community`、标签如 `20261128-0834`。Compose 使用 `image: univer-community:20261128-0834`，模板已带 `pull_policy: never`；SSH 也可执行 `docker compose -f compose.yaml up -d --pull never`。找不到对应名称和日期时先检查导入结果，不要把 Git 标签中的 `univer-community-` 前缀放到 Docker 标签中。

可选在线地址是 `ghcr.io/eternalsunlhx/univer-community:YYYYMMDD-HHmm`。在线模式更换 `image` 后，把 `pull_policy` 改为 `missing`，或先手动拉取再保留 `never`。也可固定 Release 中的完整仓库摘要 `ghcr.io/eternalsunlhx/univer-community@sha256:…`；离线模式直接使用导入的本地名称和日期标签即可。

## 升级与回退

升级顺序是：停止项目 → 完整备份 → 导入新 tar → 在当前 YAML 中更新为新 Release 正文列出的完整固定标签 → 启动 → 验证登录、保存和导出。更新前核对 README 或仓库模板的配置变更，保留已填写的访问地址与 GitLab 配置。数据包含 SQLite 账号与权限库、安装归属标记、文档状态与附件，不能只备份数据库文件，也不要在应用仍写 SQLite 时直接复制单个库文件。

SSH 备份示例，先把时间后缀替换为本次备份标识：

```sh
cd /volume1/docker/univer-community
sudo docker compose -f compose.yaml stop
sudo tar -czf /volume1/docker/univer-community-data-YYYYMMDD-HHMM.tar.gz -C /volume1/docker/univer-community data
```

另存当前采用的 YAML、Release 页面地址，以及正文中的镜像标签与 SHA-256。若 DSM 项目使用的是 `docker-compose.yml`，保存那一份实际配置。备份完成后再更新镜像并启动；备份应和原数据一样限制访问。

当前兼容层只创建或打开本应用拥有的 V37 数据库，不迁移原官方 Workspace 的 V25–V36 数据库。旧官方数据目录不能直接接入；应用会拒绝缺少 Community 归属标记或版本不符的已有数据库。

回退时先停止新容器，保留新数据目录以便排查，在空的 `data` 路径恢复备份并核对属主，再使用旧镜像与旧配置启动。必须恢复匹配的数据备份和旧镜像，不能只改镜像标签后让旧程序打开已变化的数据库。

新上游版本只有通过补丁与全部验证后才进入 Release；失败的候选版本不会替换已发布镜像。

当前不发布 `latest`。若未来增加可选浮动标签，也只能指向已经验证、已经发布的固定镜像；正式部署仍建议固定版本或摘要。
