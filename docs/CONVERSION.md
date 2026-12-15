# PPT 转 LaTeX：定位修正与复现

两份原始 ZIP 中的 26 个 PPTX，共 565 页，按原有集合和页码逐项重新转换。原 ZIP 和原 PPTX 均未覆盖。所有模板通过 LuaLaTeX 严格构建，并与独立导出的原稿 PDF 进行逐页渲染对比，见 [565 页对照图库](COMPARE.md)。

## 修正内容

原转换器仅近似解析部分 OOXML 预设形状、文本框和组变换，导致复杂形状退化、文字偏移、图片裁切或旋转不正确。本次让 PowerPoint 解析原生几何，再将解析后的 SVG 路径、文字及对象变换写入 TikZ。

- 保留组坐标、缩放、旋转、翻转、路径控制点和裁切，消除预设形状被简化成矩形的问题。
- 去除 ShapeRange 导出包围盒产生的额外平移，以原幻灯片画布为坐标原点。
- 明确转换 SVG 的 96 dpi、PDF 的 bp 和 TeX pt；文字大小及水平基线进一步参考原生 PDF 度量。
- 规范字体后，在原文字占用的行数/高度内调整字号，保留原有形状的位置、尺寸和粗体层级。
- 对自动对照重点标记的 16 页进一步调整 LaTeX：使用原生 PDF 精确路径修正框线、线宽、虚线起点、端点和颜色；独立图片使用原生 PDF 对象及其透明遮罩、仿射矩阵定位。逐处记录见 [manual-adjustments.json](../reports/manual-adjustments.json)。

导出使用 Microsoft 的 [Shape.Export 接口](https://learn.microsoft.com/en-us/office/vba/api/powerpoint.shape.export)。转换脚本只读打开原稿，在内存中调整字体，生成中间参考文件；不会保存覆盖原 PPTX。

## 可编辑范围

普通二维路径、填色、边线和原生文字由 TikZ 绘制，可直接修改 `.tex`。渐变、过滤器、阴影、复杂 3D 和原有位图按独立对象保留为 `assets/` 中的图片，并保留叠放和裁切关系。部分原稿本身就是整幅图片，这些原有图片仍作为图片保留。没有把可编辑整页替换成新截图以绕过定位问题。

系统字体规范为 Times New Roman 常规/粗体、中文 SimSun、公式 Cambria Math；已有位图内部的文字无法按此方式替换。图标及特殊字符保留相应专用字体。转换阶段输出的文字是绝对定位的行，后续改成长文案时需要同步调整行数或坐标。

## 从原始 ZIP 重建

转换环境：Windows、Microsoft PowerPoint、Python 3.10+，安装系统字体及转换依赖。编译现成模板只需要 LaTeX 和相应字体，无需 Office。

```powershell
python -m pip install -r requirements-converter.txt -r requirements-build.txt
python scripts/rebuild_from_archives.py 'E:\latex_art\flowchart' --dry-run
python scripts/rebuild_from_archives.py 'E:\latex_art\flowchart' --jobs 4
python scripts/apply_manual_adjustments.py --reference-root .build/office-rebuild --targets reports/manual-targets.json --rebuild-targets
python scripts/build_all.py --jobs 4 --verify --previews --strict-layout
python scripts/update_gallery.py
```

`--dry-run` 仅核对两份 ZIP 与目录的对应关系。完整重建缓存原生 SVG、规范字体的 `normalized.pdf` 和原字体的 `original.pdf` 到 `.build/office-rebuild/<category>/<collection>/`。定点修正工具先重新生成目标页再应用修正，避免重复叠加。

转换新 PPTX：

```powershell
python scripts/pptx_to_tikz.py input.pptx output_directory
python scripts/pptx_to_tikz.py input.pptx output_directory --slides 1,3,5
```

已有原生 SVG 也可单独使用 `scripts/svg_to_tikz.py`，需显式提供原稿宽高（pt）；同目录的 `normalized.pdf` 用于补充文字度量。

## 检查证据与限制

- [build-results.json](../reports/build-results.json)：565 页源码/PDF SHA-256、页数、画布、缺字及溢出检查。
- [conversion-results.json](../reports/conversion-results.json)：原稿标识、解析元素、资源及校验值。
- [conversion-audit.json](../reports/conversion-audit.json)：565 页与独立 PowerPoint PDF 的修正前后 SSIM 对比。
- [font-audit.json](../reports/font-audit.json)：最终 PDF 中实际出现的字体。

参考 PDF 在添加用于 SVG 导出的临时画布之前生成，避免用同一张 SVG 渲染结果自我验证。参考与结果都渲染到 1200 像素宽，比较时缩到 650 像素宽。SSIM 用于筛选需复核页面；它不是“定位准确率”。低于 0.90、比旧版下降超过 0.01，或屏蔽文字后的几何相似度低于 0.94 的页面会进入重点复核。

字体栅格化、抗锯齿和复杂对象分辨率仍可造成细微差异，未承诺逐像素一致。编译无 Overfull 警告也不单独证明图内没有相交，因此额外使用原稿对照并人工复核重点页面。模板保留原稿的文案和科研内容，未重新校验其科学结论。
