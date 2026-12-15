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
    text = ['# 完整编译报告 / Build report', '', f"生成时间（UTC）：`{report['built_at_utc']}`。", '', f"编译器：`{report['compiler']}`。", '', '| 项目 | 数量 |', '| --- | ---: |', f"| 检查模板 | {report['templates']} |", f"| 通过 | {report['passed']} |", f"| 失败 | {report['failed']} |", f'| 有缺字警告 | {len(missing)} |', f'| 有排版警告 | {len(warnings)} |', '', '逐项页数、画布尺寸、PDF SHA-256 和完整警告见 [build-results.json](build-results.json)。', '', '## 检查范围', '', '- 每个源文件实际调用 LuaLaTeX 编译，未使用 shell escape。', '- 逐项检查 PDF 可打开、恰好一页、画布尺寸与源码 geometry 一致。', '- 检查编译日志中的缺字警告，并为每个模板生成 PNG 预览。', '- 对各集合代表模板及图标修复样例检查渲染效果。', '', '## 修复与字体', '', '373 个中文模板增加 Noto SC / Noto CJK SC 字体名兼容；7 个模板为三角形、Font Awesome 图标和带圈数字指定了补充字体。转换器同步这些修复。补充字体文件、来源校验值及独立许可证见 [fonts/](../fonts/README.md)。', '', '## 原始版式限制', '', '源码保留原有坐标、文案、画布和图片。部分模板存在文本框溢出、画布边缘裁切或素材本身的对比度/重叠问题；编译成功并不表示已逐项重绘或验证科研内容。下表列出编译器报告的排版警告，实际预览可在[图库](../docs/GALLERY.md)查看。', '', '| 源码 | 警告 |', '| --- | --- |']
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
