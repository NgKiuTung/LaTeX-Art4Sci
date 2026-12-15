#!/usr/bin/env python3
"""Convert PowerPoint's resolved SVG geometry to editable, positioned TikZ.

Flat paths and text stay native. SVG filters and gradient paints are retained as
transparent per-object paint resources; no whole-slide raster substitution.
"""
from __future__ import annotations
import argparse,base64,collections,copy,hashlib,io,json,math,re,sys,threading
from pathlib import Path
from functools import lru_cache
from lxml import etree
from PIL import Image
from svgelements import Path as SVGPath,Matrix,Rect,Ellipse,Polygon,Polyline,Move,Line,CubicBezier,QuadraticBezier,Arc,Close
import resvg_py

SVG='http://www.w3.org/2000/svg'
XLINK='http://www.w3.org/1999/xlink'
PX_CM=2.54/96
PX_PT=72.27/96
IDENTITY=(1.,0.,0.,1.,0.,0.)
ASSET_WRITE_LOCK=threading.Lock()

def tag(el):return etree.QName(el).localname
def number(value,default=0.):
    if value is None:return default
    match=re.match(r'[-+\d.eE]+',str(value))
    return float(match.group()) if match else default
def matrix(text):
    m=Matrix(text) if text else Matrix()
    return (m.a,m.b,m.c,m.d,m.e,m.f)
def multiply(a,b):
    A,B,C,D,E,F=a;a,b,c,d,e,f=b
    return (A*a+C*b,B*a+D*b,A*c+C*d,B*c+D*d,A*e+C*f+E,B*e+D*f+F)
def point(m,x,y):return (m[0]*x+m[2]*y+m[4],m[1]*x+m[3]*y+m[5])

def escape_text(text):
    replacements={'\\':r'\textbackslash{}','{':r'\{','}':r'\}','&':r'\&','%':r'\%','$':r'\$','#':r'\#','_':r'\_','~':r'\textasciitilde{}','^':r'\textasciicircum{}',' ':r'\ ','\u00a0':'~'}
    return ''.join(replacements.get(c,c) for c in text if c not in '\r\n\x00')

@lru_cache(maxsize=None)
def font_cmap(path,index=0):
    from fontTools.ttLib import TTFont
    with TTFont(path,fontNumber=index) as font:
        cmap=font.getBestCmap()
        if not cmap:
            cmap=next((table.cmap for table in font['cmap'].tables if table.cmap),{})
        return frozenset(cmap)

class Converter:
    def __init__(self,svg_path,output,width_pt,height_pt,fonts_root,system_fonts_dir=None):
        self.source=Path(svg_path);self.output=Path(output);self.fonts_root=Path(fonts_root)
        self.root=etree.parse(str(self.source)).getroot()
        self.width=width_pt*4/3;self.height=height_pt*4/3
        self.wcm=width_pt*2.54/72;self.hcm=height_pt*2.54/72
        self.text_reference=None
        reference_pdf=self.source.parent/'normalized.pdf'
        match=re.search(r'slide_(\d+)',self.source.stem)
        if reference_pdf.exists() and match:
            from font_reference import TextReference
            self.text_reference=TextReference(reference_pdf,int(match.group(1))-1)
        # ShapeRange.Export crops to its selection bounds. Child coordinates are
        # already in slide space; the outer translation only encodes that crop.
        groups=[el for el in self.root if tag(el)=='g']
        if len(groups)==1 and groups[0].get('transform'):
            crop=matrix(groups[0].get('transform'))
            if all(abs(crop[i]-IDENTITY[i])<1e-8 for i in range(4)):
                del groups[0].attrib['transform']
            else:raise ValueError('Unexpected non-translation selection transform')
        self.root.set('width',str(self.width));self.root.set('height',str(self.height))
        self.root.set('viewBox',f'0 0 {self.width} {self.height}')
        for el in self.root.iter():
            if tag(el)=='text':
                family=el.get('font-family','')
                if not re.search(r'symbol|wingdings|webdings|awesome|dingbat|cambria math',family,re.I):
                    el.set('font-family','Times New Roman,SimSun')
                    el.attrib.pop('font-style',None)
        self.ids={el.get('id'):el for el in self.root.iter() if el.get('id')}
        self.defs=[el for el in self.root if tag(el)=='defs']
        self.assets=self.output.parent/'assets';self.assets.mkdir(parents=True,exist_ok=True)
        self.colors={};self.commands=[];self.counts=collections.Counter();self.unsupported=[]
        self.resource_index=0;self.resources=[];self.has_cjk=False;self.font_faces=set()
        self.image_cache={}
        self.system=Path(system_fonts_dir or 'C:/Windows/Fonts')
        self.face_files={
          'ArtSVGIcons':self.fonts_root/'fontawesome/FontAwesome.ttf',
          'ArtSVGSymbols':self.fonts_root/'notosanssymbols2/NotoSansSymbols2-Regular.ttf',
          'ArtSVGEnclosed':self.fonts_root/'notosanssymbols/NotoSansSymbols.ttf',
        }
        self.cmaps={
          'Times':font_cmap(str(self.system/'times.ttf')),
          'Math':font_cmap(str(self.system/'cambria.ttc'),1),
          'Chinese':font_cmap(str(self.system/'simsun.ttc'),0),
        }
        for face,path in self.face_files.items():self.cmaps[face]=font_cmap(str(path))

    def color(self,value):
        value=(value or '#000000').strip()
        if value=='none':return None
        if value not in self.colors:
            from PIL import ImageColor
            rgb=ImageColor.getrgb(value)
            name=f'svgC{len(self.colors)+1:04d}'
            self.colors[value]=(name,tuple(rgb[:3]))
        return self.colors[value][0]

    def coordinate(self,m,p):
        x,y=point(m,p.x,p.y)
        return f'({x*PX_CM:.6f},{(self.height-y)*PX_CM:.6f})'

    def element_path(self,el):
        t=tag(el);a=el.attrib
        if t=='path':return SVGPath(a.get('d',''))
        if t=='rect':return SVGPath(Rect(x=number(a.get('x')),y=number(a.get('y')),width=number(a.get('width')),height=number(a.get('height')),rx=number(a.get('rx')),ry=number(a.get('ry'),number(a.get('rx')))))
        if t=='circle':return SVGPath(Ellipse(cx=number(a.get('cx')),cy=number(a.get('cy')),rx=number(a.get('r')),ry=number(a.get('r'))))
        if t=='ellipse':return SVGPath(Ellipse(cx=number(a.get('cx')),cy=number(a.get('cy')),rx=number(a.get('rx')),ry=number(a.get('ry'))))
        if t in ('polygon','polyline'):return SVGPath((Polygon if t=='polygon' else Polyline)(points=a.get('points','')))
        if t=='line':return SVGPath(f'M{number(a.get("x1"))} {number(a.get("y1"))} L{number(a.get("x2"))} {number(a.get("y2"))}')
        raise ValueError(t)

    def path_string(self,path,m):
        pieces=[]
        for seg in path:
            if isinstance(seg,Move):pieces.append(self.coordinate(m,seg.end))
            elif isinstance(seg,Close):pieces.append('-- cycle')
            elif isinstance(seg,Line):pieces.append('-- '+self.coordinate(m,seg.end))
            elif isinstance(seg,CubicBezier):pieces.append('.. controls '+self.coordinate(m,seg.control1)+' and '+self.coordinate(m,seg.control2)+' .. '+self.coordinate(m,seg.end))
            elif isinstance(seg,QuadraticBezier):
                c1=seg.start+(seg.control-seg.start)*2/3;c2=seg.end+(seg.control-seg.end)*2/3
                pieces.append('.. controls '+self.coordinate(m,c1)+' and '+self.coordinate(m,c2)+' .. '+self.coordinate(m,seg.end))
            elif isinstance(seg,Arc):
                for curve in seg.as_cubic_curves():
                    pieces.append('.. controls '+self.coordinate(m,curve.control1)+' and '+self.coordinate(m,curve.control2)+' .. '+self.coordinate(m,curve.end))
            else:raise ValueError(f'Unsupported path segment {type(seg).__name__}')
        return ' '.join(pieces)

    def style(self,el,inherited):
        style=dict(inherited)
        style.update({key:value for key,value in el.attrib.items() if key not in ['transform','id','clip-path','filter']})
        for declaration in el.get('style','').split(';'):
            if ':' in declaration:
                key,value=declaration.split(':',1);style[key.strip()]=value.strip()
        return style

    def add_image(self,data,ext,m,x,y,w,h,kind):
        digest=hashlib.sha256(data).hexdigest()
        name=f'office_{digest[:20]}.{ext}'
        if digest not in self.image_cache:
            with ASSET_WRITE_LOCK:
                target=self.assets/name
                if not target.exists() or target.stat().st_size!=len(data):
                    target.write_bytes(data)
            self.resources.append({'file':name,'kind':kind,'sha256':digest})
            self.image_cache[digest]=name
            self.counts['image_resources']+=1
        a,b,c,d,e,f=m
        self.commands.append(f'\\begin{{scope}}[cm={{{a:.9f},{-b:.9f},{-c:.9f},{d:.9f},({e*PX_CM:.6f},{(self.height-f)*PX_CM:.6f})}}]')
        self.commands.append(f'  \\node[anchor=north west,inner sep=0pt,outer sep=0pt,transform shape] at ({x*PX_CM:.6f},{-y*PX_CM:.6f}) {{\\includegraphics[width={w*PX_CM:.6f}cm,height={h*PX_CM:.6f}cm]{{assets/{name}}}}};')
        self.commands.append('\\end{scope}')
        self.counts['image_instances']+=1

    def paint_resource(self,el,parent_m,inherited,reason):
        # Isolate only this SVG paint/effect subtree. Keep all other source
        # paths and normal text native and editable in the TikZ document.
        document=etree.Element('{'+SVG+'}svg',nsmap={None:SVG,'xlink':XLINK})
        for key in ['width','height','viewBox']:document.set(key,self.root.get(key))
        for defs in self.defs:document.append(copy.deepcopy(defs))
        group=etree.SubElement(document,'{'+SVG+'}g')
        group.set('transform','matrix('+','.join(f'{v:.10f}' for v in parent_m)+')')
        for key in ['fill','stroke','stroke-width','font-family','font-size','font-weight']:
            if key in inherited:group.set(key,inherited[key])
        group.append(copy.deepcopy(el))
        fonts=[self.system/name for name in ['times.ttf','timesbd.ttf','simsun.ttc','cambria.ttc','wingding.ttf','wingdng2.ttf','wingdng3.ttf','webdings.ttf']]
        fonts += list(self.face_files.values())
        has_text=any(tag(child)=='text' for child in el.iter())
        scale=max(1.,1200/self.width)
        rendered=resvg_py.svg_to_bytes(svg_string=etree.tostring(document,encoding='unicode'),zoom=scale,
            skip_system_fonts=True,font_files=[str(p) for p in fonts if p.exists()] if has_text else [],
            font_family='Times New Roman',serif_family='Times New Roman',sans_serif_family='Times New Roman')
        image=Image.open(io.BytesIO(rendered)).convert('RGBA')
        bbox=image.getchannel('A').getbbox()
        if bbox:
            l,t,r,b=bbox;l=max(0,l-1);t=max(0,t-1);r=min(image.width,r+1);b=min(image.height,b+1)
            cropped=image.crop((l,t,r,b));stream=io.BytesIO();cropped.save(stream,format='PNG')
            self.add_image(stream.getvalue(),'png',IDENTITY,l/scale,t/scale,(r-l)/scale,(b-t)/scale,reason)
        self.counts[reason]+=1

    def text_content(self,text,family):
        out=[]
        symbol=bool(re.search('wingdings|webdings|symbol',family,re.I))
        symbol_face=None;symbol_map=None
        if symbol:
            name=family.split(',')[0]
            self.font_faces.add(name);symbol_face='ArtSVG'+re.sub('[^A-Za-z]','',name)
            # Symbol fonts expose their legacy byte encoding in the PUA.
            candidate={'Wingdings':'wingding.ttf','Wingdings 2':'wingdng2.ttf','Wingdings 3':'wingdng3.ttf','Webdings':'webdings.ttf','Symbol':'symbol.ttf'}.get(name)
            if candidate and (self.system/candidate).exists():symbol_map=font_cmap(str(self.system/candidate))
        for char in text:
            cp=ord(char)
            if symbol_face:
                if symbol_map and cp not in symbol_map and cp+0xF000 in symbol_map:char=chr(cp+0xF000)
                out.append('{\\'+symbol_face+' '+escape_text(char)+'}');continue
            if 0xE000<=cp<=0xF8FF and cp in self.cmaps['ArtSVGIcons']:
                self.font_faces.add('ArtSVGIcons');out.append('{\\ArtSVGIcons '+escape_text(char)+'}');continue
            if cp==0x221A or 'Cambria Math' in family:
                self.font_faces.add('ArtSVGMath');out.append('{\\ArtSVGMath '+escape_text(char)+'}');continue
            if cp in self.cmaps['Times'] or cp<128:
                out.append(escape_text(char));continue
            if cp in self.cmaps['Chinese'] and (0x2E80<=cp<=0xA4CF or 0xF900<=cp<=0xFFEF or 0x20000<=cp<=0x3134F):
                self.has_cjk=True;out.append(escape_text(char));continue
            found=False
            for face in ['ArtSVGSymbols','ArtSVGEnclosed']:
                if cp in self.cmaps[face]:
                    self.font_faces.add(face);out.append('{\\'+face+' '+escape_text(char)+'}');found=True;break
            if not found and cp in self.cmaps['Math']:
                self.font_faces.add('ArtSVGMath');out.append('{\\ArtSVGMath '+escape_text(char)+'}');found=True
            if not found:out.append(escape_text(char))
        return ''.join(out)

    def walk(self,el,parent_m=IDENTITY,inherited=None):
        inherited=inherited or {};t=tag(el)
        if t in ['defs','title','desc','metadata']:return
        if el.get('display')=='none' or el.get('visibility')=='hidden':return
        m=multiply(parent_m,matrix(el.get('transform')))
        style=self.style(el,inherited)
        if el.get('filter') and el.get('filter')!='none':
            self.paint_resource(el,parent_m,inherited,'filter_paints');return
        if any(str(style.get(key,'')).startswith('url(') for key in ['fill','stroke']):
            self.paint_resource(el,parent_m,inherited,'gradient_paints');return
        clip=el.get('clip-path');opened=False
        if clip and clip.startswith('url('):
            key=clip[clip.index('#')+1:clip.index(')')]
            definition=self.ids.get(key)
            if definition is None:raise ValueError('Unknown clipping path '+key)
            self.commands.append('\\begin{scope}')
            clip_m=multiply(m,matrix(definition.get('transform')))
            data=[]
            for child in definition:
                data.append(self.path_string(self.element_path(child),multiply(clip_m,matrix(child.get('transform')))))
            self.commands.append('\\clip '+' '.join(data)+';');opened=True;self.counts['clip_paths']+=1
        if t in ['svg','g','a']:
            for child in el:self.walk(child,m,style)
        elif t in ['path','rect','ellipse','circle','polygon','polyline','line']:
            geometry=self.element_path(el)
            if len(geometry):
                options=[];fill=style.get('fill','#000000');stroke=style.get('stroke','none')
                if fill!='none':options.append('fill='+self.color(fill))
                if stroke!='none':
                    options.append('draw='+self.color(stroke))
                    sw=number(style.get('stroke-width'),1)*math.sqrt(abs(m[0]*m[3]-m[1]*m[2]))*.75
                    options.append(f'line width={sw:.6f}bp')
                    if style.get('stroke-dasharray') not in (None,'none'):
                        dash=[float(x) for x in re.findall(r'[-+\d.eE]+',style['stroke-dasharray'])]
                        if len(dash)%2:dash*=2
                        options.append('dash pattern='+' '.join(('on ' if i%2==0 else 'off ')+f'{v*.75:.6f}bp' for i,v in enumerate(dash)))
                    for key,pgf in [('stroke-linecap','line cap'),('stroke-linejoin','line join')]:
                        if style.get(key):options.append(pgf+'='+style[key])
                for key,pgf in [('fill-opacity','fill opacity'),('stroke-opacity','draw opacity'),('opacity','opacity')]:
                    if key in style:options.append(pgf+'='+style[key])
                if style.get('fill-rule')=='evenodd':options.append('even odd rule')
                if options:self.commands.append('  \\path['+', '.join(options)+'] '+self.path_string(geometry,m)+';')
                self.counts['native_paths']+=1
        elif t=='text':
            if len(el):raise ValueError('Nested SVG text spans require explicit positioning support')
            value=el.text or ''
            if value:
                family=style.get('font-family','Times New Roman');content=self.text_content(value,family)
                size_px=number(style.get('font-size'),16)
                a,b,c,d,e,f=m
                if self.text_reference and abs(b)<1e-5 and abs(c)<1e-5 and abs(math.hypot(a,b)-math.hypot(c,d))<.01:
                    bx,by=point(m,number(el.get('x')),number(el.get('y')))
                    size_px,new_y=self.text_reference.refine(bx,by,size_px,math.hypot(a,b))
                    m=(a,b,c,d,e,f+new_y-by)
                size=size_px*PX_PT
                bold=number(style.get('font-weight'),400)>=600
                font=f'\\fontsize{{{size:.6f}pt}}{{{size*1.2:.6f}pt}}\\selectfont'+('\\bfseries' if bold else '\\mdseries')
                a,b,c,d,e,f=m
                self.commands.append(f'\\begin{{scope}}[cm={{{a:.9f},{-b:.9f},{-c:.9f},{d:.9f},({e*PX_CM:.6f},{(self.height-f)*PX_CM:.6f})}}]')
                options=['anchor=base west','inner sep=0pt','outer sep=0pt','transform shape','font={'+font+'}','text='+self.color(style.get('fill','#000000'))]
                self.commands.append('  \\node['+', '.join(options)+f'] at ({number(el.get("x"))*PX_CM:.6f},{-number(el.get("y"))*PX_CM:.6f}) '+'{'+content+'};')
                self.commands.append('\\end{scope}');self.counts['native_text_lines']+=1
        elif t in ['use','image']:
            target=el
            if t=='use':
                href=el.get('{'+XLINK+'}href',el.get('href',''))
                if not href.startswith('#'):raise ValueError('Unsupported external SVG use')
                target=self.ids[href[1:]]
                if tag(target)!='image':
                    self.walk(target,m,style)
                    if opened:self.commands.append('\\end{scope}')
                    return
            href=target.get('{'+XLINK+'}href',target.get('href',''))
            if not href.startswith('data:image/'):raise ValueError('Unsupported external image reference')
            mediatype,payload=href.split(',',1);data=base64.b64decode(payload)
            image=Image.open(io.BytesIO(data));ext='jpg' if image.format=='JPEG' else 'png'
            if image.format not in ['JPEG','PNG']:
                out=io.BytesIO();image.convert('RGBA').save(out,format='PNG');data=out.getvalue()
            width=number(target.get('width'));height=number(target.get('height'))
            self.add_image(data,ext,m,number(el.get('x'),number(target.get('x'))),number(el.get('y'),number(target.get('y'))),width,height,'embedded_image')
        else:
            self.unsupported.append(t);raise ValueError('Unsupported SVG element '+t)
        if opened:self.commands.append('\\end{scope}')

    def convert(self):
        self.walk(self.root)
        from typography import font_setup
        extras=[]
        for face in sorted(self.font_faces):
            if face in self.face_files:
                path=self.face_files[face];relative=path.relative_to(self.fonts_root).as_posix();folder=str(Path(relative).parent).replace('\\','/')
                extras.append('\\IfFileExists{../../../fonts/'+relative+'}{\\newfontface\\'+face+'[Path=../../../fonts/'+folder+'/]{'+path.name+'}}{\\newfontface\\'+face+'[Path=fonts/'+folder+'/]{'+path.name+'}}')
            elif face=='ArtSVGMath':extras.append('\\newfontface\\ArtSVGMath{Cambria Math}')
            else:
                command='ArtSVG'+re.sub('[^A-Za-z]','',face)
                extras.append('\\newfontface\\'+command+'{'+face+'}')
        colors=['\\definecolor{'+name+'}{RGB}{'+','.join(str(v) for v in rgb)+'}' for name,rgb in self.colors.values()]
        preamble=(f'% !TEX program = lualatex\n% Resolved native PowerPoint geometry; editable TikZ paths and text.\n\\documentclass{{article}}\n\\usepackage[paperwidth={self.wcm:.6f}cm,paperheight={self.hcm:.6f}cm,margin=0pt]{{geometry}}\n'
                  +font_setup(self.has_cjk)+'\\usepackage{graphicx,xcolor,tikz}\n\\pagestyle{empty}\n\\setlength{\\parindent}{0pt}\n\\setlength{\\parskip}{0pt}\n\\setlength{\\topskip}{0pt}\n'
                  +'\n'.join(extras+colors)+'\n')
        document=(preamble+'\\begin{document}\n\\noindent\\begin{tikzpicture}[x=1cm,y=1cm]\n'
                  +f'\\path[use as bounding box] (0,0) rectangle ({self.wcm:.6f},{self.hcm:.6f});\n\\begin{{pgfinterruptboundingbox}}\n\\clip (0,0) rectangle ({self.wcm:.6f},{self.hcm:.6f});\n'
                  +'\n'.join(self.commands)+'\n\\end{pgfinterruptboundingbox}\n\\end{tikzpicture}\n\\end{document}\n')
        self.output.parent.mkdir(parents=True,exist_ok=True);self.output.write_text(document,encoding='utf-8',newline='\n')
        return {'source_svg_sha256':hashlib.sha256(self.source.read_bytes()).hexdigest(),'counts':dict(self.counts),'resources':self.resources,'unsupported_elements':self.unsupported,'whole_slide_raster_substitution':False,'precise_text_metrics_from_office_pdf':self.text_reference is not None,'width_cm':self.wcm,'height_cm':self.hcm}

def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('svg');parser.add_argument('output');parser.add_argument('--width-pt',type=float,required=True);parser.add_argument('--height-pt',type=float,required=True);parser.add_argument('--fonts-root',type=Path,default=Path(__file__).resolve().parents[1]/'fonts');parser.add_argument('--system-fonts',type=Path,default=Path('C:/Windows/Fonts'))
    args=parser.parse_args();converter=Converter(args.svg,args.output,args.width_pt,args.height_pt,args.fonts_root,args.system_fonts)
    print(json.dumps(converter.convert(),indent=2))

if __name__=='__main__':main()
