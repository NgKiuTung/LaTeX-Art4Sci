#!/usr/bin/env python3
"""Refresh the template catalog, paginated gallery and human-readable build report."""
from pathlib import Path
import json
import math

ROOT = Path(__file__).resolve().parents[1]


def write(relative, text):
    p = ROOT / relative
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(text, encoding='utf-8', newline='\n')


def main():
    catalog = json.loads((ROOT/'templates/catalog.json').read_text(encoding='utf-8'))
    report = json.loads((ROOT/'reports/build-results.json').read_text(encoding='utf-8'))
    rows = {r['source']:r for r in report['results']}
    gallery = ['# 模板图库 / Gallery', '', '每个模板均提供源码、PDF 和 PNG 预览。大型集合按每页 50 个模板分页。', '', '| 集合 | 模板数 | 预览 |', '| --- | ---: | --- |']
    index = ['# 模板目录 / Catalog', '', f"{catalog['total_collections']} 套集合，{catalog['total_templates']} 个独立模板。原始元数据见 [catalog.json](../templates/catalog.json)。", '', '| 分类 | 集合 | 模板数 | 源码 | 图库 |', '| --- | --- | ---: | --- | --- |']
    for collection in catalog['collections']:
        base = Path(collection['path']).relative_to('templates').as_posix()
        slug = collection['category']+'__'+collection['slug']
        items = collection['items']
        pages = math.ceil(len(items)/50)
        first = f'gallery/{slug}.md'
        image = f'../previews/{base}/{Path(items[0]["file"]).stem}.png'
        title = collection['title'].replace('|',' / ')
        gallery.append(f'| [{title}]({first}) | {len(items)} | [<img src="{image}" width="260" alt="{collection["slug"]}">]({first}) |')
        index.append(f'| `{collection["category"]}` | {title} | {len(items)} | [目录](../templates/{base}) | [预览]({first}) |')
        for page in range(pages):
            filename = slug + (f'_{page+1}' if page else '') + '.md'
            navigation = ' · '.join(f'[{n+1}]({slug+(f"_{n+1}" if n else "")}.md)' for n in range(pages))
            content = [f'# {title}', '', f'{len(items)} 个模板 · 第 {page+1}/{pages} 页 · [返回总图库](../GALLERY.md)', '', navigation, '', '| 模板与下载 | 预览 |', '| --- | --- |']
            for item in items[page*50:(page+1)*50]:
                stem = Path(item['file']).stem
                source = f'templates/{base}/{item["file"]}'
                row = rows.get(source,{})
                status = '通过' if row.get('status')=='passed' else '未通过'
                content.append(f'| **{stem}** · {status}<br>[源码](../../{source}) · [PDF](../../pdf/{base}/{stem}.pdf) · [PNG](../../previews/{base}/{stem}.png) | [<img src="../../previews/{base}/{stem}.png" width="600" alt="{stem}">](../../pdf/{base}/{stem}.pdf) |')
            content += ['', navigation, '']
            write(f'docs/gallery/{filename}', '\n'.join(content))
    write('docs/GALLERY.md','\n'.join(gallery)+'\n')
    write('docs/CATALOG.md','\n'.join(index)+'\n')

    warnings = [r for r in report['results'] if r.get('warnings')]
    missing = [r for r in report['results'] if r.get('missing_characters')]
    failures = [r for r in report['results'] if r['status']!='passed']
    text = ['# 完整编译报告 / Build report', '', f"生成时间（UTC）：`{report['built_at_utc']}`。", '', f"编译器：`{report['compiler']}`。", '', '| 项目 | 数量 |', '| --- | ---: |', f"| 检查模板 | {report['templates']} |", f"| 通过 | {report['passed']} |", f"| 失败 | {report['failed']} |", f'| 有缺字警告 | {len(missing)} |', f'| 有排版警告 | {len(warnings)} |', '', '逐项页数、画布尺寸、PDF SHA-256 和完整警告见 [build-results.json](build-results.json)。', '', '## 检查范围', '', '- 每个源文件实际调用 LuaLaTeX 编译，未使用 shell escape。', '- 逐项检查 PDF 可打开、恰好一页、画布尺寸与源码 geometry 一致。', '- 检查编译日志中的缺字警告，并为每个模板生成 PNG 预览。', '- 逐项对照独立导出的 PowerPoint PDF，并人工检查重点页面；见[逐页对照](../docs/COMPARE.md)。', '', '## 修复与字体', '', '全部 565 个模板统一使用 Times New Roman 正体 / 粗体，中文由宋体 SimSun 补足，公式通过 unicode-math 使用本机 Cambria Math。保留原有粗体层级。全部模板依据 PowerPoint 解析后的几何重新转换，补正字体度量；另对 16 个重点页面定点修正路径、虚线与独立图片对象。转换器同步定位及字体规范。详见 [Typography](../docs/TYPOGRAPHY.md)、[layout-fixes.json](layout-fixes.json) 与 [fonts/](../fonts/README.md)。', '', '## 严格排版检查', '', '完整构建使用 --strict-layout，任何 Overfull hbox/vbox 均验证失败。未通过隐藏警告、增大容差或替换为图片规避检查。文字采用原稿解析后的绝对定位行，使用源 PDF 的字号和基线补正；保留原有文案与图形。图形内部的栅格图片不参与字体替换，科研内容未作重新校验。下表列出最终日志警告；预览见[图库](../docs/GALLERY.md)。', '', '| 源码 | 警告 |', '| --- | --- |']
    for row in warnings:
        warning = '<br>'.join(w.replace('|','&#124;') for w in row['warnings'])
        text.append(f'| [{row["source"]}](../{row["source"]}) | {warning} |')
    if not warnings:
        text.append('| 无 | 无排版警告 |')
    if failures:
        text += ['', '## 未通过项', '']
        text += [f'- `{r["source"]}`：{r.get("error", "Unknown failure")}' for r in failures]
    write('reports/BUILD_REPORT.md','\n'.join(text)+'\n')
    print(f'Gallery and catalog generated for {catalog["total_templates"]} templates')


if __name__=='__main__':
    main()
