# 完整编译报告 / Build report

生成时间（UTC）：`2026-12-15T11:35:46.606972+00:00`。

编译器：`This is LuaHBTeX, Version 1.24.0 (MiKTeX 25.12)`。

| 项目 | 数量 |
| --- | ---: |
| 检查模板 | 565 |
| 通过 | 565 |
| 失败 | 0 |
| 有缺字警告 | 0 |
| 有排版警告 | 0 |

逐项页数、画布尺寸、PDF SHA-256 和完整警告见 [build-results.json](build-results.json)。

## 检查范围

- 每个源文件实际调用 LuaLaTeX 编译，未使用 shell escape。
- 逐项检查 PDF 可打开、恰好一页、画布尺寸与源码 geometry 一致。
- 检查编译日志中的缺字警告，并为每个模板生成 PNG 预览。
- 逐项对照独立导出的 PowerPoint PDF，并人工检查重点页面；见[逐页对照](../docs/COMPARE.md)。

## 修复与字体

全部 565 个模板统一使用 Times New Roman 正体 / 粗体，中文由宋体 SimSun 补足，公式通过 unicode-math 使用本机 Cambria Math。保留原有粗体层级。全部模板依据 PowerPoint 解析后的几何重新转换，补正字体度量；另对 16 个重点页面定点修正路径、虚线与独立图片对象。转换器同步定位及字体规范。详见 [Typography](../docs/TYPOGRAPHY.md)、[layout-fixes.json](layout-fixes.json) 与 [fonts/](../fonts/README.md)。

## 严格排版检查

完整构建使用 --strict-layout，任何 Overfull hbox/vbox 均验证失败。未通过隐藏警告、增大容差或替换为图片规避检查。文字采用原稿解析后的绝对定位行，使用源 PDF 的字号和基线补正；保留原有文案与图形。图形内部的栅格图片不参与字体替换，科研内容未作重新校验。下表列出最终日志警告；预览见[图库](../docs/GALLERY.md)。

| 源码 | 警告 |
| --- | --- |
| 无 | 无排版警告 |
