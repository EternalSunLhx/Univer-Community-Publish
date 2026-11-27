# 群晖部署与升级

使用支持 `linux/amd64` 的群晖 Container Manager。应用以 `1026:100` 运行；若实际群晖用户 UID/GID 不同，应同步调整 Compose 与目录权限。一个数据目录只运行一个应用进程，不要用多个容器共享写入同一目录。

## 首次部署

1. 在 [Releases](https://github.com/EternalSunLhx/Univer-Community-Publish/releases) 选择验证通过的版本，下载该版本的 Compose，或复制 [模板](../deploy/compose.yaml)。
2. 修改 `image` 的 `REPLACE_WITH_RELEASE_TAG`，填入完整固定标签 `workspace-vX.Y.Z-build.N`。
3. 修改 `POC_PUBLIC_ORIGIN`，填浏览器真正访问的地址，例如 `http://192.0.2.10:18084`；这里的文档示例 IP 必须换成实际 NAS 地址。使用 HTTPS 域名时填写包含协议、端口的域名原点，不加路径。
4. 创建全新的持久化目录，并让运行用户可以读写：

```sh
sudo mkdir -p /volume1/docker/univer-community/data
sudo chown 1026:100 /volume1/docker/univer-community/data
sudo chmod 700 /volume1/docker/univer-community/data
```

5. 在 Container Manager 中以该 Compose 创建项目，或在 Compose 所在目录执行：

```sh
sudo docker compose up -d
sudo docker compose logs --tail=100 office-univer
```

打开配置的访问地址创建本地账户。密码登录和本地注册默认开启；GitLab 配好并验证登录成功后，可以按 [GitLab 文档](gitlab.md) 关闭本地入口。

`18084:18084` 左侧是群晖端口，右侧是容器端口。只改左侧可以避开宿主机端口冲突，同时更新 `POC_PUBLIC_ORIGIN`。容器中的 `POC_HOST=0.0.0.0`、`POC_PORT=18084` 和 `/data` 挂载保持模板值即可。

反向代理需支持 WebSocket，并与 `POC_PUBLIC_ORIGIN` 的协议、主机名和端口一致；浏览器跨域访问写接口会被拒绝。镜像内置健康检查访问容器内部 `/poc/health`。

## 离线镜像

Release 提供 `linux/amd64` 的 Docker 镜像 `.tar`，用于 NAS 无法访问 GHCR 的情况。先按 Release 附带的 SHA-256 校验值核对文件，再在 Container Manager 的镜像页面导入，或执行：

```sh
sudo docker image load -i univer-community-workspace-vX.Y.Z-build.N-linux-amd64.tar
```

文件名中的版本占位符换成实际下载文件名。导入后，Compose 使用该镜像包内的完整标签，执行 `docker compose up -d --pull never`，避免再次联网拉取。固定标签与校验信息以该次 Release 为准。

## 升级与回退

升级前停止服务，完整备份 `/volume1/docker/univer-community/data`，再更换固定镜像标签并启动。数据包含 SQLite 账号与权限库、安装归属标记、文档状态与附件，不能只备份数据库文件。

当前兼容层只创建或打开本应用拥有的 V37 数据库，不迁移原官方 Workspace 的 V25–V36 数据库。旧官方数据目录不能直接接入；应用会拒绝缺少 Community 归属标记或版本不符的已有数据库。

回退时恢复匹配的数据备份和旧镜像。新上游版本只有通过补丁与全部验证后才进入 Release；失败的候选版本不会替换已发布镜像。

当前不发布 `latest`。若未来增加可选浮动标签，也只能指向已经验证、已经发布的固定镜像；正式部署仍建议固定版本或摘要。
