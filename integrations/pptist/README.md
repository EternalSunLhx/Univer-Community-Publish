# PPTist 本地集成

使用 PPTist 的开源编辑器和放映组件，本地默认固定上游提交 `f3b57809f553d80782357639e292a475fe71a9ca`；流水线可通过 `--commit=<40位SHA>` 显式指定经监测的新官方版本，仍须通过全部精确补丁与验证。PPTist 及本目录的对应适配按 AGPL-3.0 提供；部署产物的 `/presentation/source.tar.gz` 包含对应源码、本适配和原始依赖锁，`/presentation/LICENSE.txt` 提供许可证。它不依赖 Univer 商业 Slides SDK。

工作台负责账号、GitLab、空间、文件权限、版本比较和持久化。iframe 只负责演示编辑、放映及 PPTX 转换，使用同源消息与每个 iframe 独立 token；只读模式只挂载放映组件，不挂载编辑器。PPTX 导出由 PPTist 的 `pptxgenjs` 路径生成可编辑的文字、形状、表格等对象，未采用整页截图替代。

上游克隆应保持干净；构建目录必须在发布仓库及上游目录之外：

```sh
node integrations/pptist/build.mjs \
  --source=/path/to/pinned-pptist \
  --workdir=/tmp/pptist-community-build \
  --output=/path/to/app/dist/client/presentation
node --test integrations/pptist/protocol.test.mjs
```

构建先验证提交，再精确应用补丁与 owned overrides，随后 `npm ci --ignore-scripts`、生产依赖许可证与禁用 SDK 审计、Vite 构建。上游补丁不匹配、许可证缺失或无法识别时均停止。`component.json` 记录依赖审计状态、包数量、锁文件及对应源码包 SHA-256。完整源码、依赖目录与构建产物不提交到本发布仓库。

构建产物及对应源码不分发上游字体二进制和未使用的示例/模板资源，仅使用浏览器所在系统已安装的字体。下载的源码包中，`pptist/` 已应用适配，可进入该目录执行 `npm ci --ignore-scripts`、`npm run build-only -- --base /presentation/` 重建；`integration/` 保留补丁生成脚本与测试。

导入由工作台先验证 OOXML，再交给浏览器转换；文件上限 25 MiB，暂不接受音视频、宏、OLE、外部资源等。保留原生图片、图表和表格入口，取消云图库、AI、远程字体、示例数据与在线模板。复杂母版、动画及特殊对象不能保证与 PowerPoint 无损往返；不能转换的内容应明确报错，不用换后缀冒充导出。
