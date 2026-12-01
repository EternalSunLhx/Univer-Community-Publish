# 文档分享与登录来源

使用说明集中在 Wiki：

- [文档分享与权限](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/文档分享与权限)：登录后链接访问、指定用户、指定群组、只读／可编辑及撤销。
- [GitLab 登录配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/GitLab登录配置)：OAuth 的 `read_user`、`read_api`，群组数字 ID 与授权凭据备份。
- [企业微信登录配置](https://github.com/EternalSunLhx/Univer-Community-Publish/wiki/企业微信登录配置)：CorpID、AgentID、Secret、可信域名、可信 IP 与应用可见范围。

`OFFICE_IDENTITY_PROVIDER` 在 `gitlab` 和 `wecom` 中选择全站使用的登录及群组来源。企微转发按钮独立于此设置：使用 GitLab 登录时仍可在企微里转发链接。发送链接不改变分享策略，修改范围或权限后须先保存。
