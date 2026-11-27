# XLSX 开源转换器原型

此目录独立实现 `NormalizedDoc ↔ XLSX`，不依赖 Univer Pro，不读取或修改其代码、许可证和运行时。普通工作表由 ExcelJS 4.4.0 的公开 document API 处理；ZIP/XML 层使用 fflate 和 fast-xml-parser。

## 图片格式

- `kind: "cell"` 写入 Microsoft `_localImage` rich value，建立 `cell.vm → valueMetadata → futureMetadata/rvb → rvData → richValueRel → media` 引用链。Office 的 `vm` 从 **1** 开始，内部 rich value 和图片索引从 **0** 开始。这是真正的 Excel “置于单元格”，不会为这些图片生成 DrawingML 浮层锚点。
- `kind: "floating"` 使用普通 DrawingML，保留 oneCell / twoCell / absolute 的逻辑锚定方式、位置、尺寸及替代文字。它不会被转换成单元格图片。
- 文档内的单元格图片由 `cells[rowId:colId].imageId` 选中；并发编辑残留的、未被选中的图片记录不会导出。读写资产只使用调用方授权后的本文件 `assetId` 回调，不访问图片 URL 或外链。
- 支持 PNG/JPEG/GIF，每张最多 10 MiB、4096×4096 像素。原始图片字节保留。原生单元格图的显示尺寸由 Excel 单元格决定；不把浮层宽高伪装为原生单元格图片属性。

## 支持范围和明确限制

支持最多 20 个工作表，每表最多 1000 行×100 列；整个文档合计最多 50000 个已存储单元格、100 张图，服务端另有 16 MiB Yjs 状态限制。支持文本、有限数值、布尔值、普通 A1 公式及其缓存结果、常用字体/颜色/实心底色/边框/对齐/数字格式、合并单元格、行列尺寸、冻结、隐藏行列及工作表。工作表标签名与目录文件名独立；自有 XLSX 扩展保留工作表稳定 ID 和顺序。

导入读取公式原文和已有缓存，但 ExcelJS **不计算公式**。导出不把文档中的旧 `data.v` 当作已重新计算的结果写入公式缓存，并设置 `fullCalcOnLoad` 由 Excel 打开时重算。不执行公式计算的预览器可能显示空白的公式结果；网页中的结果由 Community 公式引擎计算。

XLSX 还映射原生数据验证、常见条件格式、筛选范围和数值/条件筛选、传统批注、表格、超链接及富文本。共享公式通过 ExcelJS 公开 `cell.formula` 展开为普通公式；普通错误值及公式错误缓存保留。

应用中的讨论及回复导出为可阅读的传统 Excel 批注，同时在自有 `customXml/office-community.xml` 保存完整的公开插件状态；这不等同于原生 Excel threaded comments。数据验证的多选、复选框及其他 SDK 特有选项同样使用原生可表达的视图加完整扩展保存。自有扩展对所有 `xl/` part 做 fingerprint 校验：外部修改或另存后若原生内容变化，明确拒绝套用旧扩展，避免覆盖修改；可移除该扩展后按原生 Excel 内容重新导入。

以下输入或形态仍会明确报错：分组行列、整行列样式、数组/数据表公式、用户定义命名范围、图表、透视表、宏、原生 Excel threaded comments、外链数据或图像、保护、未映射的工作表扩展、1904 日期系统、非本地图像 rich values、图像裁剪/旋转/特效，以及没有精确映射的筛选条件、混合自定义图标集等。导出也拒绝无法表示的样式和合并范围内部存在独立内容的情况。它不是完整 Excel 格式兼容或任意文件无损往返保证。

日期保留 Excel 1900 系统的数值序号和数字格式，避免 JavaScript Date 时区转换。列宽以 Calibri 11 最大数字宽约 7px 换算，保留到像素；不同字体的 Excel 显示可能略有差异。打印页面设置等编辑器模型未表达的显示/打印属性不作为保真承诺。

输入限制为压缩 25 MiB、解压总计 128 MiB、单 part 32 MiB、4000 个 part。ZIP 在解压前验证目录、大小、路径、本地头和重叠情况，解压后验证 CRC；拒绝 ZIP64、加密、DTD 和实体声明。插件资源只接受已接入的六个公开资源名，所有超链接检查协议、凭据和控制字符；不访问外链。写入新资产前完成所有工作表、插件资源和数据模型校验；导入最终提交的版本冲突和权限由服务端处理。

## 接口

```ts
importXlsx(bytes, {
  writeAsset: async (bytes, { mimeType, filename }) => ({ assetId, url }),
  createId: () => crypto.randomUUID(), // optional; injectable for tests
});
exportXlsx(model, { readAsset: async (assetId) => bytes });
```

所有相对 TypeScript import 使用 `.js`，可由 NodeNext 编译。`XlsxConversionError.code` 分为 `INVALID_XLSX`、`UNSUPPORTED_XLSX`、`XLSX_LIMIT`、`INVALID_DOCUMENT`、`ASSET_UNAVAILABLE`，HTTP 状态由路由映射。

## 独立验收

`test/fixtures/generate.py` 使用独立的开源 **XlsxWriter 3.2.9** 生成 `xlsxwriter-native-images.xlsx`，包含 B2/D4 两张原生单元格图片、F7 一张普通浮动图片、文本/数值/布尔值/公式/样式/合并/自定义行列尺寸。另有独立的多工作表样本。生产服务不需要 Python 或 XlsxWriter。

`test/converter.test.ts` 和 `test/converter-features.test.ts` 验证第三方输入、往返数据、多工作表与全局图片索引、公开插件资源、线程扩展、独立 XML 引用链、共享公式展开、富文本、工作表重排、fingerprint 和 URL 拒绝等。最终执行数量及结果以本次验证记录为准。验收没有调用商用转换器。

**2026-11-27 已在本机安装的 Desktop Excel 打开导出副本并检查画面**：没有出现文件修复提示，B2 红色原生单元格图、D4 蓝色原生单元格图、F7 普通浮动图均显示；B2 右键为单元格菜单并可查看图片替代文字。数值、布尔值、公式结果和合并样式也可见。只查看副本，没有保存或覆盖样本。此记录针对此前的单工作表图片样本，不能代替 v0.3 多表及插件特性的逐项 Excel 验收。此次未取得 Excel 的精确版本，不能据此保证所有 Excel 版本兼容；老版本仍可能将原生单元格图显示为 `#VALUE!`。图形和 XML 结构测试互相补充，不代表完整 Excel 格式兼容验收。

## 公开格式依据

- [Microsoft MS-XLSX Local Image Type](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/aac1e2a6-7072-4e66-b1de-f20b8bf63318)：`_localImage`、`_rvRel:LocalImageIdentifier`、CalcOrigin 和替代文字。
- [Microsoft Office 对单元格元数据索引的实现说明](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325)：Office 使用一基 `vm`。
- [Microsoft richValueRel 关系](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/e8999a72-164a-40c7-becb-3f8cbf2c9090)。
- [ExcelJS 官方 README](https://github.com/exceljs/exceljs/blob/v4.4.0/README.md)：公开工作表、样式、公式和图片 API。
- [XlsxWriter embed_image 文档](https://xlsxwriter.readthedocs.io/worksheet.html#worksheet-embed-image)：独立 Place in Cell 样本，区别于 insert_image 浮层图片。

本地实现采用公开 OOXML 结构，没有复制商用 SDK 内部转换实现。
