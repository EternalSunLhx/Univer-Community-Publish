# Univer Community Publish

面向群晖的开源 Office 工作台维护与发布仓库。基于官方 Workspace 的账号、文件与权限代码，加上社区编辑器和本仓库适配层，提供 GitLab 登录、SQLite 用户与空间、分享权限、Yjs 协同、XLSX 导入导出，以及单元格图片。项目由社区维护，不是 Univer 官方发行版。

应用不依赖商业 SDK；构建检查会拒绝商业 SDK、Univer CLI SDK 和 labs 包进入运行依赖或应用产物。编辑器采用官方开源预设与公开 API，功能和兼容范围以对应 Release 的验证记录为准。

## 部署

从 [Releases](https://github.com/EternalSunLhx/Univer-Community-Publish/releases) 选择已验证的版本，下载 Compose，或使用仓库中的 [部署模板](deploy/compose.yaml)。镜像地址：

```text
ghcr.io/eternalsunlhx/univer-community:workspace-vX.Y.Z-build.N
```

`X.Y.Z` 是这次构建采用的官方 Workspace 版本，`N` 区分社区构建。同一 Workspace 版本也会因其他组件更新而产生新构建。模板中的 `REPLACE_WITH_RELEASE_TAG` 必须替换成 Release 给出的完整标签；目前只发布固定构建标签，不提供浮动 `latest`。

- [群晖部署、离线导入与备份](docs/deployment.md)
- [GitLab 登录配置](docs/gitlab.md)
- [更新监听、发布验证与兼容补丁](docs/releases.md)
- [应用结构与本地构建](overlay/experiments/oss-office/README.md)

默认端口 `18084`，服务名 `office-univer`，运行身份 `1026:100`，数据目录 `/volume1/docker/univer-community/data`，重启策略 `always`。首次使用全新数据目录，不能直接挂载原官方 Workspace 的数据库。

## 自动更新与发布

[release-config.json](release-config.json) 列出 **13 个官方上游发布源**：Workspace、Univer、Yjs、ExcelJS、fflate、fast-xml-parser、Express、ws、Pino、pino-http、prom-client、React、Node.js。

GitHub Actions 每小时检查这些仓库的正式 Release，忽略草稿和预发布。任一组件出现新的稳定版本都会触发候选构建，不只监听 Workspace；同一版本的标签或发布身份被改写时会停止并要求人工核实。所有耦合的 `@univerjs/*` 包使用同一个精确 SDK 版本。

候选版本必须通过兼容补丁、依赖边界、类型检查、测试、生产构建及容器验证，才会发布镜像和 `linux/amd64` 离线镜像包。Release 会按发生变化的组件提供官方更新说明与链接，并列出本次社区适配内容、验证结果及构建身份。发布复用已验证的镜像字节，不重新构建另一份产物。

监听新版本不等于承诺自动兼容。当前 Workspace 兼容层将官方稳定基线的 V25 产品接口前向移植到本应用所需的 V37；后续上游补丁冲突或接口变化会阻止发布，需要先完成适配。详见 [发布与兼容策略](docs/releases.md)。

手机操作、复杂 Excel 排版和大文件请用自身样例验证；本项目不承诺完整 Excel 功能覆盖、移动端格式完全一致或特定人数下的性能。
