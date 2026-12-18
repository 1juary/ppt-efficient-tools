import collections.abc
from pptx import Presentation
from pptx.util import Mm
from PIL import Image, ImageDraw
from io import BytesIO
from build import OUT, ROOT, package, ZipFile, ET, RIBBON, UI
import tempfile
from pathlib import Path

def sample():
    deck = Presentation()
    deck.slide_width, deck.slide_height = Mm(320), Mm(180)
    for case in ('Equal width + restore', 'Overflow: reject all', 'Crop: preserve visible content'):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.shapes.add_textbox(Mm(18),Mm(12),Mm(280),Mm(18)).text = case
        for k,(x,w,h,color) in enumerate([(20,40,20,'#224863'),(110,20,30,'#167568'),(210,30,15,'#B04A26')]):
            img = Image.new('RGB',(w*10,h*10),color)
            draw = ImageDraw.Draw(img)
            draw.ellipse((20,20,110,110),outline='white',width=4)
            stream = BytesIO()
            img.save(stream,'PNG')
            if case.startswith('Overflow') and k==2:
                x = 285
            pic = slide.shapes.add_picture(stream,Mm(x),Mm(50),Mm(w),Mm(h))
            pic.name = 'ABC'[k]
            if case.startswith('Crop') and k==2:
                pic.crop_left = 0.1
            slide.shapes.add_textbox(Mm(x),Mm(120),Mm(55),Mm(15)).text = f'{pic.name}  {w} x {h} mm'
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.dml.color import RGBColor
    def rect(slide, name, x, y, w, h):
        obj = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Mm(x),Mm(y),Mm(w),Mm(h))
        obj.name = name
        obj.text = name
        obj.text_frame.auto_size = MSO_AUTO_SIZE.NONE
        obj.fill.solid()
        obj.fill.fore_color.rgb = RGBColor(28,95,112)
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(Mm(10),Mm(10),Mm(280),Mm(15)).text = 'Horizontal gap 30 mm   /   Vertical gap 20 mm'
    for args in [('A',10,50,30,20),('B',51,50,40,20),('C',140,50,20,20),
                 ('D',235,35,30,20),('E',235,63,30,30),('F',235,125,30,20)]:
        rect(slide,*args)
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(Mm(10),Mm(10),Mm(290),Mm(15)).text = 'Alignment   /   Swap   /   Paste position from slide 4'
    rect(slide,'G',50,50,50,25)
    rect(slide,'H',130,105,30,30)
    label = slide.shapes.add_textbox(Mm(210),Mm(70),Mm(40),Mm(20))
    label.name = 'I'
    label.text = 'I  Text'
    label.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(Mm(10),Mm(10),Mm(290),Mm(15)).text = 'Snap: A, B, C   /   Extend A to C'
    for args in [('A',60,50,20,15),('B',105,50,30,15),('C',160,50,40,15)]:
        rect(slide,*args)
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(Mm(15),Mm(10),Mm(285),Mm(16)).text = '07   Layers    /    Select A + C, bring to front, then restore'
    for i,color in enumerate([(37,75,115),(18,131,121),(205,100,49),(107,82,145)]):
        rect(slide,chr(65+i),35+52*i,40+14*i,92,68)
        slide.shapes[-1].fill.fore_color.rgb = RGBColor(*color)
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(Mm(15),Mm(10),Mm(290),Mm(16)).text = '08   Rotation    /    A + B: 30 degrees     C: overflow at 90'
    rect(slide,'A',45,76,72,26)
    rect(slide,'B',160,60,32,58)
    rect(slide,'C',265,155,50,18)
    slide.shapes[-1].fill.fore_color.rgb = RGBColor(195,83,36)
    OUT.mkdir(exist_ok=True)
    file = OUT/'M12-test.pptx'
    deck.save(file)
    slides = Presentation(file).slides
    assert len(slides)==8
    pics = [p for p in slides[0].shapes if p.name in ('A','B','C')]
    assert [40*p.height/p.width for p in pics]==[20,60,20]
    assert slides[1].shapes[5].left + Mm(40)>deck.slide_width
    assert slides[2].shapes[5].crop_left==0.1
    for objs,axis,size,expected in [(list(slides[3].shapes)[1:4],'left','width',30),
                                    (list(slides[3].shapes)[4:7],'top','height',20)]:
        space = getattr(objs[-1],axis)+getattr(objs[-1],size)-getattr(objs[0],axis)
        assert space-sum(getattr(o,size) for o in objs)==2*Mm(expected)
    a,b,c = list(slides[5].shapes)[1:]
    assert c.left-b.width-a.width == Mm(110)
    assert a.left+a.width+b.width == Mm(110)
    assert c.left+c.width-a.left == Mm(140)
    assert [o.name for o in slides[6].shapes][1:]==list('ABCD')
    c=slides[7].shapes[-1]
    assert c.top+(c.height+c.width)/2>deck.slide_height
    root = ET.parse(ROOT/'ribbon.xml')
    code = (ROOT/'JTCore.bas').read_text(encoding='utf8')
    commands = [e.get('id') for e in root.iter() if e.get('onAction')=='JTCommand']
    extra = [e.get('id') for e in root.iter() if e.get('onAction')=='JTArrange']
    assert len(set(extra))==9 and all('"'+k+'"' in code for k in extra)
    assert len(set(commands))==26
    assert all('"'+key+'"' in code for key in commands)

def test_package():
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp)/'fixture.pptm'
        with ZipFile(src,'w') as z:
            z.writestr('ppt/vbaProject.bin', b'test-only')
            z.writestr('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
            z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"/></Types>')
        for ext in ('.pptm','.ppam'):
            dst = src.with_name('output'+ext)
            package(src,dst)
            with ZipFile(dst) as z:
                assert ET.fromstring(z.read('_rels/.rels'))[0].get('Type')==UI
                assert (b'addin.' in z.read('[Content_Types].xml')) == (ext=='.ppam')
                code = (ROOT/'JTCore.bas').read_text(encoding='utf8')
                for el in ET.fromstring(z.read(RIBBON)).iter():
                    for key in ('onLoad','onAction','getLabel'):
                        if key in el.attrib:
                            assert 'Public Sub '+el.get(key)+'(' in code
if __name__=='__main__':
    sample()
    test_package()
    print('PASS: sample, package, callback names')

