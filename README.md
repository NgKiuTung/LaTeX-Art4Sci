# LaTeX Art4Sci

科研绘图 LaTeX/TikZ 模板库，包含 **26 套、565 个独立模板**。每个模板提供可编辑源码、编译后的单页 PDF 和 PNG 预览，覆盖数学建模流程图、科研框架图、技术路线图和科研绘图素材。

Scientific diagrams, flowcharts, and research roadmaps in editable LaTeX/TikZ, with compiled PDFs and PNG previews. Templates with images retain their accompanying raster assets.

- [浏览全部模板 / Gallery](docs/GALLERY.md)
- [原稿与 LaTeX 逐页对照 / Compare](docs/COMPARE.md)
- [定位修正与转换方法 / Conversion](docs/CONVERSION.md)
- [模板目录 / Catalog](docs/CATALOG.md)
- [编译结果与已知限制 / Build report](reports/BUILD_REPORT.md)
- [本地编译说明 / Building](docs/BUILDING.md)
- [实际字体审计 / Font audit](reports/font-audit.json)
- [本次定位修正报告 / Conversion report](reports/CONVERSION_REPORT.md)

| 分类 | 套数 | 独立模板数 |
| --- | ---: | ---: |
| 数学建模流程图 `01_math_modeling_flowcharts` | 7 | 76 |
| 科研框架与技术路线图 `02_research_roadmaps` | 16 | 37 |
| 科研绘图素材 `03_scientific_assets_452` | 3 | 452 |
| **合计** | **26** | **565** |

## 文件结构

```text
LaTeX-Art4Sci/
├── templates/               # 565 个 .tex，原有 assets/ 和 catalog.json
├── pdf/                     # 与 templates/ 相同的层级，独立 PDF
├── fonts/                   # 图标/特殊符号字体与各自许可证
├── previews/                # 与 templates/ 相同的层级，PNG 预览
├── reference_previews/      # 独立 PowerPoint PDF 的参考预览
├── docs/                    # 目录、图库和使用说明
├── reports/                 # 逐项编译与检查结果
├── scripts/                 # 转换、定点修正、批量编译与图库工具
├── requirements-build.txt   # 可选 PDF 检查/预览依赖
├── requirements-converter.txt
├── Makefile
└── LICENSE
```

## 使用模板

在图库中选择模板，下载对应 `.tex` 及其同目录 `assets/`（如有）。使用 **LuaLaTeX** 编译；在 Overleaf 中也需选择 LuaLaTeX。

```sh
cd templates/01_math_modeling_flowcharts/flowchart_1
lualatex -interaction=nonstopmode -halt-on-error -no-shell-escape template.tex
```

包含图标或特殊符号的模板还需保留 [fonts/](fonts/README.md)；在 Overleaf 中把 `fonts/` 与选定 `.tex` 放在项目根目录。

也可以直接下载 `pdf/` 中对应文件，用 `\includegraphics` 插入论文。PDF 保留模板设置的画布尺寸。文字使用统一字体规范，严格构建检查不允许文本框溢出。565 页均已按原 PPT 重新解析定位并完成参考对照；普通二维轮廓和文字保留为 TikZ，复杂渐变、阴影及 3D 效果保留为独立对象图片资源。

```latex
\begin{figure}[htbp]
  \centering
  \includegraphics[width=\linewidth]{template.pdf}
  \caption{Overall framework.}
\end{figure}
```

## 批量编译

安装 MiKTeX 或 TeX Live、Python 3.10+，并准备本机字体：**Times New Roman**（常规 / 粗体）、**宋体 SimSun**（中文补字）和 **Cambria Math**（公式）。非公式文字统一使用正体，保留原有粗体层级；宋体粗体由 fontspec 合成。图标继续使用专用图标字体。

```sh
python -m pip install -r requirements-build.txt
python scripts/build_all.py --jobs 4 --verify --previews --strict-layout
python scripts/update_gallery.py
```

单独编译某个目录或文件：

```sh
python scripts/build_all.py templates/01_math_modeling_flowcharts/flowchart_1 --verify --previews
```

PDF 输出到 `pdf/`，PNG 输出到 `previews/`；编译辅助文件及完整日志留在被 Git 忽略的 `.build/`。每次运行会更新 `reports/build-results.json`；单文件运行的报告只涵盖本次目标。

字体设置及中文补字说明见 [Typography](docs/TYPOGRAPHY.md)。Times New Roman、SimSun 和 Cambria Math 按本机字体名加载，仓库不分发这些系统字体文件。

`scripts/pptx_to_tikz.py` 可用于转换新 PPTX 文件；转换阶段需要 Windows 和 Microsoft PowerPoint，编译已有模板不需要 PowerPoint。依赖及两份 ZIP 的重建步骤见 [Conversion](docs/CONVERSION.md)。

## License

保留压缩包原有的 [MIT License](LICENSE)。补充字体分别遵循其 [第三方许可证](fonts/README.md)。
