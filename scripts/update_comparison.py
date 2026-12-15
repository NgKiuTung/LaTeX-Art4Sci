#!/usr/bin/env python3
"""Generate paginated source/reference comparisons for every catalogued slide."""
from pathlib import Path
import json,math
ROOT=Path(__file__).resolve().parents[1]
def main():
    catalog=json.loads((ROOT/'templates/catalog.json').read_text(encoding='utf-8'))
    audit=json.loads((ROOT/'reports/conversion-audit.json').read_text(encoding='utf-8'))
    rows={r['source']:r for r in audit['results']}
    index=['# 原稿与 LaTeX 逐页对照','', '共 565 页。左侧是按字体规范调整后，由 PowerPoint 独立导出 PDF 的参考图；右侧为 LuaLaTeX 实际编译结果。每页提供可编辑源码和 PDF。','',f"全库平均 SSIM：修正前 {audit['mean_ssim_before']:.4f}，修正后 {audit['mean_ssim_after']:.4f}。SSIM 是渲染图相似度，不代表定位准确率。字体栅格化、抗锯齿和复杂对象分辨率仍会造成细微差异。",'','[转换与修正说明](CONVERSION.md) · [逐页检查数据](../reports/conversion-audit.json) · [模板图库](GALLERY.md)','','| 集合 | 页数 | 对照 |','| --- | ---: | --- |']
    count=0
    for c in catalog['collections']:
        slug=c['category']+'__'+c['slug'];title=c['title'].replace('|',' / ');pages=math.ceil(len(c['items'])/25)
        index.append(f'| {title} | {len(c["items"])} | [逐页查看](compare/{slug}.md) |')
        for n in range(pages):
            filename=slug+(f'_{n+1}' if n else '')+'.md'
            nav=' · '.join(f'[{k+1}]({slug+(f"_{k+1}" if k else "")}.md)' for k in range(pages))
            lines=[f'# {title}：原稿与 LaTeX','',f'第 {n+1}/{pages} 页 · [返回对照目录](../COMPARE.md)','',nav,'','| 原稿参考（统一字体） | LaTeX 编译结果 |','| --- | --- |']
            for item in c['items'][n*25:(n+1)*25]:
                source=c['path']+'/'+item['file'];row=rows[source];rel=Path(source).relative_to('templates').with_suffix('.png').as_posix();pdf=Path(source).relative_to('templates').with_suffix('.pdf').as_posix()
                label=Path(item['file']).stem
                lines.append(f'| **{label}** · 原 PPT 第 {item["slide"]} 页<br><img src="../../{row["reference_preview"]}" width="560" alt="{label} source"> | [源码](../../{source}) · [PDF](../../pdf/{pdf}) · SSIM {row["ssim_after"]:.4f}<br><img src="../../previews/{rel}" width="560" alt="{label} LaTeX"> |')
                count+=1
            out=ROOT/'docs/compare'/filename;out.parent.mkdir(parents=True,exist_ok=True);out.write_text('\n'.join(lines+['',nav,'']),encoding='utf-8',newline='\n')
    (ROOT/'docs/COMPARE.md').write_text('\n'.join(index)+'\n',encoding='utf-8',newline='\n')
    assert count==catalog['total_templates']
    print('Generated comparisons for',count,'slides')
if __name__=='__main__':main()
