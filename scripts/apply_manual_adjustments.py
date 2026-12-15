"""Curated LaTeX adjustments for pages flagged by the source comparison."""
from pathlib import Path
import re,json,hashlib,math,sys
import fitz

BP_CM=2.54/72

def iou(a,b):
    intersection=a & b
    if intersection.is_empty:return 0.
    union=a.get_area()+b.get_area()-intersection.get_area()
    return intersection.get_area()/union if union else 0.

def pdf_path(drawing,height_cm):
    out=[];last=None
    def p(point):return f'({point.x*BP_CM:.6f},{height_cm-point.y*BP_CM:.6f})'
    for item in drawing['items']:
        kind=item[0]
        if kind=='re':
            r=item[1]
            points=[fitz.Point(r.x0,r.y1),fitz.Point(r.x1,r.y1),fitz.Point(r.x1,r.y0),fitz.Point(r.x0,r.y0)]
            if item[2]<0:points.reverse()
            out.append(' -- '.join(p(v) for v in points)+' -- cycle');last=None
        elif kind=='l':
            a,b=item[1:]
            if last is None or abs(a-last)>.001:out.append(p(a))
            out.append('-- '+p(b));last=b
        elif kind=='c':
            a,b,c,d=item[1:]
            if last is None or abs(a-last)>.001:out.append(p(a))
            out.append('.. controls '+p(b)+' and '+p(c)+' .. '+p(d));last=d
        else:return None
    if drawing.get('closePath') and last is not None:out.append('-- cycle')
    return ' '.join(out)

def adjust(source,pdf,index,resources):
    text=source.read_text(encoding='utf-8');height=float(re.search(r'paperheight=([\d.]+)cm',text).group(1))
    colors={name:tuple(float(v)/255 for v in values.split(',')) for name,values in re.findall(r'\\definecolor\{([^}]+)\}\{RGB\}\{([^}]+)\}',text)}
    inserted=[];changes=[]
    with fitz.open(pdf) as doc:
        page=doc[index];drawings=page.get_drawings();used=set()
        def native_color(rgb):
            name=f'manualC{len(inserted)+1:04d}'
            inserted.append('\\definecolor{'+name+'}{rgb}{'+','.join(f'{v:.7f}' for v in rgb)+'}')
            return name
        def replace_path(match):
            opts,geometry=match.groups()
            coordinates=[tuple(map(float,p)) for p in re.findall(r'\(([-\d.]+),([-\d.]+)\)',geometry)]
            if not coordinates:return match.group(0)
            xs=[p[0]/BP_CM for p in coordinates];ys=[(height-p[1])/BP_CM for p in coordinates]
            bbox=fitz.Rect(min(xs),min(ys),max(xs),max(ys))
            if bbox.width<.01 or bbox.height<.01:return match.group(0)
            stroke_match=re.search(r'\bdraw=([^,\]]+)',opts)
            fill_match=re.search(r'\bfill=([^,\]]+)',opts)
            stroke=colors.get(stroke_match.group(1)) if stroke_match else None
            fill=colors.get(fill_match.group(1)) if fill_match else None
            choices=[]
            for n,d in enumerate(drawings):
                if n in used or (stroke is None)!=(d.get('color') is None) or (fill is None)!=(d.get('fill') is None):continue
                overlap=iou(bbox,d['rect'])
                if overlap<.94:continue
                distance=0.
                for current,ref in [(stroke,d.get('color')),(fill,d.get('fill'))]:
                    if current is not None:distance+=sum(abs(a-b) for a,b in zip(current,ref))
                if distance>.075:continue
                if pdf_path(d,height):choices.append((overlap-distance*.2,n,d))
            if not choices:return match.group(0)
            score,n,d=max(choices,key=lambda x:x[0]);used.add(n)
            new=[]
            if d.get('color') is not None:
                new.extend(['draw='+native_color(d['color']),f'line width={d["width"]:.6f}bp'])
                caps={0:'butt',1:'round',2:'rect'};joins={0:'miter',1:'round',2:'bevel'}
                new.append('line cap='+caps.get(d.get('lineCap',(0,0,0))[0],'butt'))
                new.append('line join='+joins.get(int(d.get('lineJoin',0)),'miter'))
                dash=d.get('dashes','[] 0');values=re.search(r'\[([^]]*)\]\s*([-\d.]+)',dash)
                if values and values.group(1).strip():
                    pattern=[float(v) for v in values.group(1).split()]
                    if len(pattern)%2:pattern*=2
                    new.append('dash pattern='+' '.join(('on ' if k%2==0 else 'off ')+f'{v:.6f}bp' for k,v in enumerate(pattern)))
                    new.append(f'dash phase={float(values.group(2)):.6f}bp')
                new.append(f'draw opacity={d.get("stroke_opacity",1):.7f}')
            if d.get('fill') is not None:
                new.extend(['fill='+native_color(d['fill']),f'fill opacity={d.get("fill_opacity",1):.7f}'])
            if d.get('even_odd'):new.append('even odd rule')
            changes.append({'kind':'native_vector_path','bounds_bp':list(d['rect']),'reason':'Exact source coordinates, rectangle winding/dash origin, caps and colors'})
            return '  \\path['+', '.join(new)+'] '+pdf_path(d,height)+';'
        text=re.sub(r'^  \\path\[([^\n]+)\] ([^\n]+);$',replace_path,text,flags=re.M)

        # Replace only source-matched individual bitmap objects with their
        # higher-resolution native PDF images, never a full-slide screenshot.
        image_info=page.get_image_info(xrefs=True)
        masks={item[0]:item[1] for item in page.get_images(full=True)}
        kinds={r['file']:r['kind'] for r in resources}
        image_pattern=re.compile(r'\\begin\{scope\}\[cm=\{([-\d.]+),([-\d.]+),([-\d.]+),([-\d.]+),\(([-\d.]+),([-\d.]+)\)\}\]\n  \\node\[anchor=north west,inner sep=0pt,outer sep=0pt,transform shape\] at \(([-\d.]+),([-\d.]+)\) \{\\includegraphics\[width=([-\d.]+)cm,height=([-\d.]+)cm\]\{assets/([^}]+)\}\};\n\\end\{scope\}')
        def replace_image(match):
            a,b,c,d,e,f,x,y,w,h=map(float,match.groups()[:10]);name=match.group(11)
            if kinds.get(name)!='embedded_image':return match.group(0)
            points=[(a*X+c*Y+e,b*X+d*Y+f) for X,Y in [(x,y),(x+w,y),(x,y-h),(x+w,y-h)]]
            bbox=fitz.Rect(min(v[0] for v in points)/BP_CM,(height-max(v[1] for v in points))/BP_CM,max(v[0] for v in points)/BP_CM,(height-min(v[1] for v in points))/BP_CM)
            choices=[(iou(bbox,fitz.Rect(info['bbox'])),info) for info in image_info if info['xref']>0]
            if not choices:return match.group(0)
            overlap,info=max(choices,key=lambda pair:pair[0])
            if overlap<.94:return match.group(0)
            raw=doc.extract_image(info['xref'])
            pix=fitz.Pixmap(raw['image']);smask=masks.get(info['xref'],0)
            if smask:
                if pix.alpha:pix=fitz.Pixmap(pix,0)
                pix=fitz.Pixmap(pix,fitz.Pixmap(doc,smask))
            if pix.colorspace and pix.colorspace.n>3:pix=fitz.Pixmap(fitz.csRGB,pix)
            data=pix.tobytes('png');digest=hashlib.sha256(data).hexdigest();newname=f'manual_native_{digest[:20]}.png'
            (source.parent/'assets'/newname).write_bytes(data)
            resources.append({'file':newname,'kind':'manual_native_pdf_image','sha256':digest})
            A,B,C,D,E,F=info['transform']
            changes.append({'kind':'native_image_placement','old_resource':name,'new_resource':newname,'bounds_bp':list(info['bbox']),'pixels':[info['width'],info['height']],'reason':'Individual object resolution and exact affine placement from source PDF'})
            return (f'\\begin{{scope}}[cm={{{A*BP_CM:.9f},{-B*BP_CM:.9f},{-C*BP_CM:.9f},{D*BP_CM:.9f},({E*BP_CM:.6f},{height-F*BP_CM:.6f})}}]\n'
                    +r'  \node[anchor=north west,inner sep=0pt,outer sep=0pt,transform shape] at (0,0) {\includegraphics[width=1cm,height=1cm]{assets/'+newname+'}};\n\\end{scope}')
        text=image_pattern.sub(replace_image,text)
    if inserted:text=text.replace('\\begin{document}','\n'.join(inserted)+'\n\\begin{document}',1)
    if changes:source.write_text(text,encoding='utf-8',newline='\n')
    return changes

def main():
    import argparse
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root',type=Path,default=Path(__file__).resolve().parents[1])
    parser.add_argument('--reference-root',type=Path,required=True)
    parser.add_argument('--targets',type=Path,required=True)
    parser.add_argument('--rebuild-targets',action='store_true')
    args=parser.parse_args();root=args.root
    sys.path.insert(0,str(root/'scripts'))
    targets=json.loads(args.targets.read_text(encoding='utf-8'))
    if not args.rebuild_targets and any('manualC' in (root/t).read_text(encoding='utf-8') for t in targets):
        parser.error('Targets already contain manual corrections; use --rebuild-targets to regenerate cleanly from SVG first')
    conversion=json.loads((root/'reports/conversion-results.json').read_text(encoding='utf-8'))
    rows={r['source']:r for r in conversion['results']};result=[]
    for target in targets:
        row=rows[target];relative=Path(target).relative_to('templates')
        pdf=args.reference_root/relative.parent/'normalized.pdf'
        if args.rebuild_targets:
            from svg_to_tikz import Converter
            folder=pdf.parent;metadata=json.loads((folder/'metadata.json').read_text(encoding='utf-8-sig'))
            converter=Converter(folder/f'slide_{row["slide"]:03d}.svg',root/target,metadata['width_pt'],metadata['height_pt'],root/'fonts')
            row.update(converter.convert(),has_cjk=converter.has_cjk)
        changes=adjust(root/target,pdf,row['slide']-1,row['resources'])
        result.append({'source':target,'adjustments':changes});print(target,len(changes),flush=True)
    (root/'reports/manual-adjustments.json').write_text(json.dumps({'selection':'Pages flagged by full source comparison and visually reviewed','pages':result},ensure_ascii=False,indent=2)+'\n',encoding='utf-8',newline='\n')
    (root/'reports/conversion-results.json').write_text(json.dumps(conversion,ensure_ascii=False,indent=2)+'\n',encoding='utf-8',newline='\n')

if __name__=='__main__':main()
