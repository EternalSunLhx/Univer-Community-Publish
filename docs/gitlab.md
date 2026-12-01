# GitLab 登录文档已移至 Wiki

本文件保留原有文档链接入口。OAuth 应用创建、环境变量、HTTPS 回调、已有账号绑定、关闭本地登录及排错步骤，统一在 [GitLab 登录配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/GitLab登录配置)维护。

`OFFICE_IDENTITY_PROVIDER=gitlab` 时，GitLab 提供登录身份与群组成员资格；文件权限由工作台按分享设置校验。OAuth 应用需要 `read_user` 和 `read_api`。先完成 [群晖部署](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/群晖部署)并验证本地登录，再按 Wiki 接入 GitLab。

如选择 `wecom`，请改看 [企业微信登录配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/企业微信登录配置)。两种身份源不按相同姓名或邮箱自动合并账号。

- [完整 Compose 与首次部署](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/群晖部署)
- [升级与备份](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/升级与备份)
- [企业微信分享配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/企业微信分享配置)
