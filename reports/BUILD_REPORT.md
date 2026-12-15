# 完整编译报告 / Build report

生成时间（UTC）：`2026-12-15T10:33:16.921357+00:00`。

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
- 对各集合代表模板及图标修复样例检查渲染效果。

## 修复与字体

全部 565 个模板统一使用 Times New Roman 正体 / 粗体，中文由宋体 SimSun 补足，公式通过 unicode-math 使用本机 Cambria Math。保留原有粗体层级。针对长列表、分组标签和图标节点修复溢出；原先 11 个模板均重新检查。转换器同步字体规范。详见 [Typography](../docs/TYPOGRAPHY.md)、[layout-fixes.json](layout-fixes.json) 与 [fonts/](../fonts/README.md)。

## 严格排版检查

完整构建使用 --strict-layout，任何 Overfull hbox/vbox 均验证失败。未通过隐藏警告、增大容差或替换为图片规避检查。单独调整真实换行和图标文本框，保留原有文案与图形。图形内部的栅格图片不参与字体替换，科研内容未作重新校验。下表列出最终日志警告；预览见[图库](../docs/GALLERY.md)。

| 源码 | 警告 |
| --- | --- |
| 无 | 无排版警告 |
