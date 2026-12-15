#!/usr/bin/env python3
"""Rebuild catalogued templates from the user's two original ZIP archives."""
from pathlib import Path,PurePosixPath
from concurrent.futures import ThreadPoolExecutor,as_completed
import argparse,hashlib,json,shutil,subprocess,zipfile

def archive_name(info):
    name=info.filename
    if not info.flag_bits & 0x800:
        try:name=name.encode('cp437').decode('gbk')
        except UnicodeError:pass
    return PurePosixPath(name).name

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('archives',type=Path)
    parser.add_argument('--root',type=Path,default=Path(__file__).resolve().parents[1])
    parser.add_argument('--dry-run',action='store_true')
    parser.add_argument('--jobs',type=int,default=4)
    args=parser.parse_args();root=args.root.resolve()
    catalog=json.loads((root/'templates/catalog.json').read_text(encoding='utf-8'))
    found={}
    for archive in args.archives.glob('*.zip'):
        with zipfile.ZipFile(archive) as z:
            for info in z.infolist():
                if info.filename.lower().endswith('.pptx'):
                    name=archive_name(info)
                    if name in found:raise ValueError('Ambiguous source PPTX: '+name)
                    found[name]=(archive,info.filename)
    missing=[c['source_pptx'] for c in catalog['collections'] if c['source_pptx'] not in found]
    if missing:parser.error('Missing source presentations: '+str(missing))
    print(f'Matched {len(catalog["collections"])} source presentations / {catalog["total_templates"]} templates')
    if args.dry_run:return
    from svg_to_tikz import Converter
    cache=root/'.build/office-rebuild';cache.mkdir(parents=True,exist_ok=True)
    jobs=[]
    for c in catalog['collections']:
        archive,name=found[c['source_pptx']]
        with zipfile.ZipFile(archive) as z:data=z.read(name)
        digest=hashlib.sha256(data).hexdigest();source=cache/(digest+'.pptx');source.write_bytes(data)
        jobs.append(dict(c,source_file=str(source),source_sha256=digest,output=str(cache/c['category']/c['slug'])))
    jobfile=cache/'jobs.json';jobfile.write_text(json.dumps(jobs,ensure_ascii=False),encoding='utf-8')
    shell=shutil.which('pwsh') or shutil.which('powershell')
    if not shell:parser.error('Windows PowerShell and Microsoft PowerPoint are required')
    subprocess.run([shell,'-NoProfile','-ExecutionPolicy','Bypass','-File',str(root/'scripts/export_powerpoint.ps1'),'-JobsFile',str(jobfile),'-FontsRoot',str(root/'fonts')],check=True)
    def convert(job,item):
        folder=Path(job['output']);meta=json.loads((folder/'metadata.json').read_text(encoding='utf-8-sig'))
        converter=Converter(folder/f'slide_{item["slide"]:03d}.svg',root/job['path']/item['file'],meta['width_pt'],meta['height_pt'],root/'fonts')
        row=converter.convert();row.update(source=job['path']+'/'+item['file'],source_pptx=job['source_pptx'],source_pptx_sha256=job['source_sha256'],slide=item['slide'],has_cjk=converter.has_cjk,status='converted')
        return row
    rows=[]
    with ThreadPoolExecutor(max_workers=args.jobs) as pool:
        futures=[pool.submit(convert,job,item) for job in jobs for item in job['items']]
        for future in as_completed(futures):
            row=future.result();rows.append(row);print(f'[{len(rows)}/{catalog["total_templates"]}] {row["source"]}')
    by_source={r['source']:r for r in rows}
    for c in catalog['collections']:
        for item in c['items']:
            row=by_source[c['path']+'/'+item['file']]
            item.update(assets=sorted({r['file'] for r in row['resources']}),has_cjk=row['has_cjk'],width_cm=round(row['width_cm'],6),height_cm=round(row['height_cm'],6),resolved_geometry=row['counts'])
    (root/'templates/catalog.json').write_text(json.dumps(catalog,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    (root/'reports/conversion-results.json').write_text(json.dumps({'backend':'PowerPoint resolved SVG -> TikZ','converted':len(rows),'failed':0,'results':sorted(rows,key=lambda r:r['source'])},ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print('Reconversion complete. Run build_all.py --verify --previews --strict-layout next.')

if __name__=='__main__':main()
