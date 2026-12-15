# 编译与目录约定

## 环境

- Python 3.10+。
- MiKTeX 或 TeX Live，使用 `lualatex`。
- 宏包：`geometry`、`fontspec`、`babel`（含中文 locale）、`xcolor`、`tikz` / PGF、`graphicx` 和 `unicode-math`。
- 字体：Times New Roman（常规 / 粗体）、SimSun（宋体中文补字）和 Cambria Math（公式）。宋体粗体由 fontspec 合成；系统字体不随仓库再分发。
- 生成预览和检查 PDF 时安装 `requirements-build.txt`。

模板的字体选择写在各自导言区，复制单个模板到 Overleaf 时无需额外的公共 `.sty` 文件。请连同对应的 `assets/` 上传。使用图标/特殊符号的模板还需上传仓库的 `fonts/`，与所选 `.tex` 一起放在 Overleaf 项目根目录；字体文件按路径加载，无需系统安装。

## 命令

```sh
python -m pip install -r requirements-build.txt
python scripts/build_all.py --jobs 4 --verify --previews --strict-layout
python scripts/update_gallery.py
```

`--jobs` 控制同时编译的文件数；`--timeout` 是每个模板的编译时间上限（秒）。源文件在各自目录下编译，以保留相对图片路径。脚本禁用 shell escape；任一编译错误、缺字、页数或尺寸检查失败都会令脚本返回非零状态。

```sh
# 仅编译一套模板
python scripts/build_all.py templates/02_research_roadmaps/day82 --verify --previews

# 仅编译一个文件
python scripts/build_all.py templates/01_math_modeling_flowcharts/flowchart_1/template.tex --verify --previews
```

首次运行 LuaLaTeX 可能需要生成字体缓存，这通常比后续编译慢。若 MiKTeX 报告缺包，请先在 MiKTeX Console 安装对应宏包，再运行构建。

## 输出与检查

- `templates/<category>/<collection>/<file>.tex`：可编辑源码。
- `pdf/<category>/<collection>/<file>.pdf`：单页 PDF。
- `previews/<category>/<collection>/<file>.png`：1200 像素宽的预览。
- `.build/<category>/<collection>/<file>/`：日志、辅助文件和编译器原始输出。
- `reports/build-results.json`：逐项状态、PDF 校验值、页数、尺寸、缺字和排版警告。

发布前对每个 PDF 检查可打开、单页、尺寸匹配、无缺字警告，并检查图片预览。`--strict-layout` 使任何 Overfull hbox/vbox 文本溢出都令验证失败；不会使用增大警告容差或隐藏日志的方式通过检查。文字换行和图标节点已针对统一字体调整，详见构建报告。

仓库中的图库和中文构建报告对应最近一次完整验证；自行运行单个目标后，机器可读报告只反映该次运行。

`--resume` 复用时间戳晚于源码、图片与字体的已有 PDF，并重新执行检查；字体或编译环境变化后建议完整重建。

从原始 PPTX/ZIP 转换、定点修改与平台要求见 [转换说明](CONVERSION.md)。原稿与编译结果见 [逐页对照](COMPARE.md)。
