#!/usr/bin/env python3
"""Resolve PPTX geometry with PowerPoint, then emit editable TikZ paths/text."""
from pathlib import Path
import argparse,hashlib,json,shutil,subprocess,tempfile

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('pptx',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--slides',help='Comma-separated 1-based slide numbers')
    parser.add_argument('--fonts-root',type=Path,default=Path(__file__).resolve().parents[1]/'fonts')
    parser.add_argument('--system-fonts',type=Path,default=Path('C:/Windows/Fonts'))
    args=parser.parse_args()
    from pptx import Presentation
    from svg_to_tikz import Converter
    source=args.pptx.resolve()
    if not source.is_file():parser.error('Input PPTX does not exist')
    slides=len(Presentation(source).slides)
    selected=sorted(set(int(v) for v in args.slides.split(','))) if args.slides else list(range(1,slides+1))
    if not selected or any(i<1 or i>slides for i in selected):parser.error('Slide selection is out of range')
    shell=shutil.which('pwsh') or shutil.which('powershell')
    if not shell:parser.error('PowerPoint conversion requires Windows PowerShell and Microsoft PowerPoint; use svg_to_tikz.py for previously exported SVGs')
    args.output.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(prefix='art4sci-office-') as temporary:
        temp=Path(temporary)
        jobs=[{'slug':source.stem,'category':'custom','slides':slides,'source_file':str(source),'source_sha256':hashlib.sha256(source.read_bytes()).hexdigest(),'output':str(temp/'reference')}]
        jobfile=temp/'jobs.json';jobfile.write_text(json.dumps(jobs,ensure_ascii=False),encoding='utf-8')
        subprocess.run([shell,'-NoProfile','-ExecutionPolicy','Bypass','-File',str(Path(__file__).with_name('export_powerpoint.ps1')),'-JobsFile',str(jobfile),'-FontsRoot',str(args.fonts_root.resolve())],check=True)
        reference=temp/'reference';meta=json.loads((reference/'metadata.json').read_text(encoding='utf-8-sig'))
        results=[]
        for i in selected:
            name=f'slide_{i:03d}.tex' if slides>1 else 'template.tex'
            result=Converter(reference/f'slide_{i:03d}.svg',args.output/name,meta['width_pt'],meta['height_pt'],args.fonts_root,args.system_fonts).convert()
            result.update(slide=i,file=name)
            results.append(result)
        (args.output/'conversion-metadata.json').write_text(json.dumps({'source_sha256':jobs[0]['source_sha256'],'backend':'PowerPoint resolved SVG -> TikZ','slides':results},ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(f'Converted {len(results)} slide(s) to {args.output}')

if __name__=='__main__':main()
