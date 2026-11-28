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

3. 从 [Releases](https://github.com/EternalSunLhx/Univer-Community-Publish/releases) 下载**同一个 Release** 的 `.tar`、`compose.yaml`、`SHA256SUMS` 与 `release-manifest.json`。只有验证通过的构建才会产生发布附件。
4. 核对 `.tar` 的 SHA-256 后，在 **Container Manager → 镜像 → 操作 → 导入 → 从文件添加** 中导入镜像包，等镜像出现在列表。离线导入不要求 NAS 先能访问 GHCR。[群晖镜像导入说明](https://kb.synology.com/index.php/en-us/DSM/help/ContainerManager/docker_image?version=7)
5. 将 Compose 放到项目目录。Release 附件版已经填好内部镜像标签；使用[仓库模板](../deploy/compose.yaml)时，把 `REPLACE_WITH_RELEASE_TAG` 换成清单中的完整固定标签。填写实际 `POC_PUBLIC_ORIGIN`；例如 `http://192.0.2.10:18084` 中的文档示例 IP 必须替换。HTTPS 地址也须包含实际端口，不加路径。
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

发布产物中的离线镜像使用固定命名格式 `univer-community-vX.Y.Z-linux-amd64.tar`，例如 `univer-community-v0.7.1-linux-amd64.tar`，文件名不含 `build.N`。先按同一 Release 的 `SHA256SUMS` 核对，再在镜像页面导入，或执行：

```sh
sha256sum univer-community-v0.7.1-linux-amd64.tar
sudo docker image load -i univer-community-v0.7.1-linux-amd64.tar
```

示例版本换成实际下载版本。**同一 Workspace 版本的不同 Release 可提供同名 tar**，但镜像内仍是唯一标签 `workspace-vX.Y.Z-build.N`。因此必须连同该次 `release-manifest.json`、Compose 和校验文件一起保存，不能只凭 tar 文件名判断构建版本。

离线导入后，Compose 使用镜像内完整标签，执行 `docker compose -f compose.yaml up -d --pull never`。支持该设置的 Compose 版本也可在服务下增加 `pull_policy: never`。在线部署可固定 Release 的完整仓库摘要 `ghcr.io/eternalsunlhx/univer-community@sha256:…`；离线 `docker load` 后优先使用其保留的标签，不能假设清单摘要已经注册为本地仓库引用。

## 升级与回退

升级顺序是：停止项目 → 完整备份 → 导入新 tar → 换成对应 Release 的 YAML/固定标签 → 启动 → 验证登录、保存和导出。数据包含 SQLite 账号与权限库、安装归属标记、文档状态与附件，不能只备份数据库文件，也不要在应用仍写 SQLite 时直接复制单个库文件。

SSH 备份示例，先把时间后缀替换为本次备份标识：

```sh
cd /volume1/docker/univer-community
sudo docker compose -f compose.yaml stop
sudo tar -czf /volume1/docker/univer-community-data-YYYYMMDD-HHMM.tar.gz -C /volume1/docker/univer-community data
```

另存当前采用的 YAML、Release 清单和校验信息。若 DSM 项目使用的是 `docker-compose.yml`，保存那一份实际配置。备份完成后再更新镜像并启动；备份应和原数据一样限制访问。

当前兼容层只创建或打开本应用拥有的 V37 数据库，不迁移原官方 Workspace 的 V25–V36 数据库。旧官方数据目录不能直接接入；应用会拒绝缺少 Community 归属标记或版本不符的已有数据库。

回退时先停止新容器，保留新数据目录以便排查，在空的 `data` 路径恢复备份并核对属主，再使用旧镜像与旧配置启动。必须恢复匹配的数据备份和旧镜像，不能只改镜像标签后让旧程序打开已变化的数据库。

新上游版本只有通过补丁与全部验证后才进入 Release；失败的候选版本不会替换已发布镜像。

当前不发布 `latest`。若未来增加可选浮动标签，也只能指向已经验证、已经发布的固定镜像；正式部署仍建议固定版本或摘要。
