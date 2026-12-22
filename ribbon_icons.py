"""Small original Ribbon glyphs, rendered at build time only."""
from PIL import Image, ImageDraw
from io import BytesIO
from math import atan2,cos,sin,pi
S=6
INK='#566575'
ACC='#107F89'
SOFT='#CBD9E1'
RED='#C35134'
def glyph(key):
    k=key[2:]
    im=Image.new('RGBA',(16*S,16*S))
    d=ImageDraw.Draw(im)
    def pts(a):return [round(x*S) for x in a]
    def line(*a,c=INK,w=1.45):
        d.line(pts(a),fill=c,width=round(w*S),joint='curve')
    def rect(x,y,r,b,c=INK,f=None):
        d.rounded_rectangle(pts((x,y,r,b)),radius=S,fill=f,outline=c,width=8)
    def dot(x,y,r,c):
        d.ellipse(pts((x-r,y-r,x+r,y+r)),fill=c)
    def arrow(x,y,u,v,c=ACC,h=3):
        a=atan2(v-y,u-x)
        line(x,y,u,v,c=c)
        line(u-h*cos(a-.8),v-h*sin(a-.8),u,v,u-h*cos(a+.8),v-h*sin(a+.8),c=c)
    def tee(x=8,y=4,r=4,c=INK):
        line(x-r,y,x+r,y,c=c,w=1.8)
        line(x,y,x,y+r*2,c=c,w=1.8)
    def turn(a,b):
        d.arc(pts((2,2,14,14)),a,b,INK,9)
    if k in ('L','CX','R','T','CY','B'):
        mode={'L':0,'CX':1,'R':2,'T':0,'CY':1,'B':2}[k]
        x=[1.5,8,14.5][mode]
        line(x,1,x,15,c=ACC)
        for y,w in [(3,10),(9,6)]:
            l=[3.5,8-w/2,12.5-w][mode]
            rect(l,y,l+w,y+4,INK,INK)
        if k in ('T','CY','B'):im=im.transpose(Image.Transpose.TRANSPOSE)
    elif k in ('Width','Height','Size'):
        rect(1,2,15,14)
        if k=='Size':
            arrow(8,8,12,5);arrow(8,8,4,11)
        else:
            arrow(8,8,3,8);arrow(8,8,13,8)
            if k=='Height':im=im.transpose(Image.Transpose.TRANSPOSE)
    elif k in ('DX','DY'):
        for x,h in [(2,5),(8,3),(14,5)]:line(x,8-h,x,8+h,w=2.5)
        line(4,8,6,8,c=ACC);line(10,8,12,8,c=ACC)
        if k=='DY':im=im.transpose(Image.Transpose.TRANSPOSE)
    elif k=='Swap':
        arrow(2,5,14,5,h=4);arrow(14,11,2,11,INK,4)
    elif k in ('Ref','Auto'):
        dot(8,8,6,INK);dot(8,8,4.6,'#FFFFFF');dot(8,8,2.5,ACC)
        if k=='Ref':
            for x,y in [(1,0),(0,1),(-1,0),(0,-1)]:line(8+4*x,8+4*y,8+7.5*x,8+7.5*y)
        else:line(1,5,2,1,5,4,c=ACC,w=2)
    elif k in ('Copy','Paste','CloneCopy','ClonePaste'):
        if 'Paste' in k:
            rect(2,2,13,15);rect(5,1,10,4,INK,SOFT)
        else:
            rect(1,1,10,11);rect(5,5,15,15,INK,'#FFFFFF')
        if k.startswith('Clone'):
            rect(7,7,11,12,ACC,ACC)
        else:
            line(6,10,13,10,c=ACC);line(9.5,6.5,9.5,13.5,c=ACC)
    elif k in ('Undo','CloneUndo'):
        line(2,6,10,6,13,7,14,10,13,12,10,13,6,13,c=INK,w=1.8)
        arrow(8,6,2,6,RED if k=='CloneUndo' else ACC,5)
        if k=='CloneUndo':rect(9,1,14,5,INK,SOFT)
    elif k.startswith(('Snap','First','Extend','Menu')):
        side='R' if k.startswith('Menu') else k[-1]
        if 'Extend' in k:
            rect(1,3,6,13,INK,SOFT);arrow(6,8,12,8);line(14,1,14,15,c=ACC)
        else:
            first='First' in k
            rect(1,3,7,13,ACC if first else INK,ACC if first else SOFT)
            rect(8,5,15,11,INK if first else ACC,SOFT if first else ACC)
            if k.startswith('Menu'):arrow(11 if first else 5,2,5 if first else 11,2,INK,2)
        if side=='L':im=im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
        if side=='B':im=im.transpose(Image.Transpose.TRANSPOSE)
        if side=='T':im=im.transpose(Image.Transpose.ROTATE_90)
    elif k in ('QuickGroup','QuickUngroup'):
        rect(3,3,9,9,INK,SOFT);rect(7,7,13,13,ACC,ACC)
        if k=='QuickGroup':
            rect(1,1,15,15)
        else:
            arrow(10,6,14,2,RED);arrow(6,10,2,14,RED)
    elif k=='Pane':
        rect(1,2,15,14);line(6,2,6,14)
        for y in (5,8,11):line(8,y,13,y,c=ACC)
    elif k in ('Forward','Backward','Front','Back'):
        for y in (5,8,11):line(1,y,5,y-2,9,y,5,y+2,1,y)
        arrow(12.5,13,12.5,4)
        if k in ('Front','Back'):line(9,1.5,16,1.5,c=ACC)
        if k in ('Back','Backward'):im=im.transpose(Image.Transpose.FLIP_TOP_BOTTOM)
    elif k in ('Left90','Right90','ResetAngle'):
        turn(15,340);line(10,6,14,6,14,2,c=ACC,w=2)
        if k=='Left90':im=im.transpose(Image.Transpose.FLIP_LEFT_RIGHT)
        if k=='ResetAngle':line(4,9,12,9,c=ACC,w=2)
        else:rect(5,6,9,11,ACC,SOFT)
    elif k in ('FlipH','FlipV'):
        for y in (1,5,9,13):line(8,y,8,y+2,c=INK,w=1.2)
        d.polygon(pts([1,13,6,2,6,13]),fill=INK)
        d.polygon(pts([10,2,10,13,15,13]),fill=ACC)
        if k=='FlipV':im=im.transpose(Image.Transpose.TRANSPOSE)
    elif k=='Angle':
        line(13,2,2,13,15,13,w=1.8);d.arc(pts((-5,6,9,20)),315,360,ACC,10)
    elif k=='AllFonts':
        line(1,14,6,2,11,14,w=1.8);line(3,10,9,10);line(10,5,15,5,15,10,c=ACC);line(15,5,10,10,c=ACC)
    elif k in ('OnlyText','FitMenu','Fixed','Grow','FitBoth','Shrink'):
        if k=='OnlyText':
            tee(6,3,5);line(8,11,10,14,15,8,c=ACC,w=2)
        else:
            rect(1,2,12,14);tee(6.5,5,3,ACC)
            if k=='Grow':arrow(14,2,14,14,h=2)
            elif k=='Fixed':rect(10,10,15,15,INK,INK)
            elif k=='Shrink':arrow(15,1,10,6,RED)
            elif k=='FitBoth':arrow(10,6,15,1);arrow(6,10,1,15)
            else:arrow(14,4,14,12,h=2)
    elif k in ('WrapOn','WrapOff'):
        line(1,3,14,3);line(1,12,6,12)
        if k=='WrapOn':
            line(1,7,12,7,14,9,14,10,12,12,c=ACC);arrow(12,12,8,12,h=3)
        else:arrow(1,7,15,7)
    elif k in ('MarginMenu','Zero','Default','Margins'):
        rect(1,1,15,15)
        if k=='Zero':line(4,12,12,4,c=RED,w=2)
        elif k=='Margins':
            for y,x in [(5,6),(10,10)]:line(3,y,13,y);dot(x,y,1.8,ACC)
        else:
            rect(4,4,12,12,ACC,SOFT if k=='Default' else None)
            if k=='MarginMenu':line(6,8,10,8,c=ACC)
    elif k in ('Split','Merge'):
        rect(1,1,9,6);rect(1,10,9,15)
        if k=='Split':arrow(12,8,12,1,h=3);arrow(12,8,12,15,h=3)
        else:arrow(12,1,12,7,h=3);arrow(12,15,12,9,h=3)
    else:raise ValueError(k)
    result=BytesIO()
    im.resize((16,16),Image.Resampling.LANCZOS).save(result,format='PNG')
    return result.getvalue()
