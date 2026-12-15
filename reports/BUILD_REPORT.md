# 完整编译报告 / Build report

生成时间（UTC）：`2026-12-15T10:16:04.224010+00:00`。

编译器：`This is LuaHBTeX, Version 1.24.0 (MiKTeX 25.12)`。

| 项目 | 数量 |
| --- | ---: |
| 检查模板 | 565 |
| 通过 | 565 |
| 失败 | 0 |
| 有缺字警告 | 0 |
| 有排版警告 | 11 |

逐项页数、画布尺寸、PDF SHA-256 和完整警告见 [build-results.json](build-results.json)。

## 检查范围

- 每个源文件实际调用 LuaLaTeX 编译，未使用 shell escape。
- 逐项检查 PDF 可打开、恰好一页、画布尺寸与源码 geometry 一致。
- 检查编译日志中的缺字警告，并为每个模板生成 PNG 预览。
- 对各集合代表模板及图标修复样例检查渲染效果。

## 修复与字体

373 个中文模板增加 Noto SC / Noto CJK SC 字体名兼容；7 个模板为三角形、Font Awesome 图标和带圈数字指定了补充字体。转换器同步这些修复。补充字体文件、来源校验值及独立许可证见 [fonts/](../fonts/README.md)。

## 原始版式限制

源码保留原有坐标、文案、画布和图片。部分模板存在文本框溢出、画布边缘裁切或素材本身的对比度/重叠问题；编译成功并不表示已逐项重绘或验证科研内容。下表列出编译器报告的排版警告，实际预览可在[图库](../docs/GALLERY.md)查看。

| 源码 | 警告 |
| --- | --- |
| [templates/01_math_modeling_flowcharts/flowchart_2/slide_002.tex](../templates/01_math_modeling_flowcharts/flowchart_2/slide_002.tex) | Overfull \hbox (19.72528pt too wide) in paragraph at lines 98--98 |
| [templates/01_math_modeling_flowcharts/flowchart_2/slide_005.tex](../templates/01_math_modeling_flowcharts/flowchart_2/slide_005.tex) | Overfull \hbox (14.19003pt too wide) in paragraph at lines 56--56<br>Overfull \hbox (47.21411pt too wide) in paragraph at lines 58--58 |
| [templates/01_math_modeling_flowcharts/flowchart_2/slide_006.tex](../templates/01_math_modeling_flowcharts/flowchart_2/slide_006.tex) | Overfull \hbox (1.18373pt too wide) in paragraph at lines 64--64<br>Overfull \hbox (1.18373pt too wide) in paragraph at lines 91--91 |
| [templates/01_math_modeling_flowcharts/flowchart_4/slide_007.tex](../templates/01_math_modeling_flowcharts/flowchart_4/slide_007.tex) | Overfull \hbox (5.71779pt too wide) in paragraph at lines 58--58<br>Overfull \hbox (9.30064pt too wide) in paragraph at lines 57--57 |
| [templates/01_math_modeling_flowcharts/flowchart_4/slide_027.tex](../templates/01_math_modeling_flowcharts/flowchart_4/slide_027.tex) | Overfull \hbox (1.30304pt too wide) in paragraph at lines 45--45 |
| [templates/01_math_modeling_flowcharts/flowchart_4/slide_031.tex](../templates/01_math_modeling_flowcharts/flowchart_4/slide_031.tex) | Overfull \hbox (0.54997pt too wide) in paragraph at lines 49--49 |
| [templates/01_math_modeling_flowcharts/flowchart_4/slide_035.tex](../templates/01_math_modeling_flowcharts/flowchart_4/slide_035.tex) | Overfull \hbox (0.75099pt too wide) in paragraph at lines 44--44 |
| [templates/01_math_modeling_flowcharts/flowchart_4/slide_036.tex](../templates/01_math_modeling_flowcharts/flowchart_4/slide_036.tex) | Overfull \hbox (0.72922pt too wide) in paragraph at lines 52--52<br>Overfull \hbox (0.72922pt too wide) in paragraph at lines 61--61 |
| [templates/01_math_modeling_flowcharts/flowchart_4/slide_040.tex](../templates/01_math_modeling_flowcharts/flowchart_4/slide_040.tex) | Overfull \hbox (4.86644pt too wide) in paragraph at lines 36--36 |
| [templates/02_research_roadmaps/template_20251016/template.tex](../templates/02_research_roadmaps/template_20251016/template.tex) | Overfull \hbox (85.77573pt too wide) in paragraph at lines 39--39 |
| [templates/03_scientific_assets_452/ppt_materials_410/slide_015.tex](../templates/03_scientific_assets_452/ppt_materials_410/slide_015.tex) | Overfull \hbox (0.56837pt too wide) in paragraph at lines 48--48 |
