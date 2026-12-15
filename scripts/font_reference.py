"""Recover unsnapped font sizes/baselines from PowerPoint's PDF export."""
from pathlib import Path
import re,math
import fitz

class TextReference:
    def __init__(self,pdf,page):
        self.spans=[]
        with fitz.open(pdf) as doc:
            for block in doc[page].get_text('dict')['blocks']:
                for line in block.get('lines',[]):
                    if abs(line.get('dir',(1,0))[0])<.999:continue
                    self.spans.extend(line['spans'])

    def refine(self,x_px,y_px,size_px,scale=1.):
        x=x_px*.75;y=y_px*.75;current=size_px*.75*scale
        candidates=[]
        for span in self.spans:
            bx,by=span['origin'];left,top,right,bottom=span['bbox']
            if abs(by-y)>2.1 or x<left-2 or x>right+2:continue
            if not .78<=(span['size']/max(.1,current))<=1.22:continue
            score=abs(by-y)*8+abs(span['size']-current)*.2+min(abs(bx-x),10)*.02
            candidates.append((score,span))
        if not candidates:return size_px,y_px
        span=min(candidates,key=lambda pair:pair[0])[1]
        return span['size']/.75/scale,span['origin'][1]/.75
