import collections.abc
from zipfile import ZIP_DEFLATED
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
    from pptx.util import Pt
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    def box(slide,name,x,y,w,h,content):
        b=slide.shapes.add_textbox(Mm(x),Mm(y),Mm(w),Mm(h))
        b.name=name
        b.text=content
        tf=b.text_frame
        tf.word_wrap=True
        tf.auto_size=MSO_AUTO_SIZE.NONE
        tf.margin_left=tf.margin_right=Mm(5)
        tf.margin_top=tf.margin_bottom=Mm(3)
        for para in tf.paragraphs:
            para.font.size=Pt(17)
            para.font.color.rgb=RGBColor(23,57,84)
        b.fill.solid()
        b.fill.fore_color.rgb=RGBColor(221,242,241)
        return b
    def fixture(slide):
        stream.seek(0)
        slide.shapes.add_picture(stream,Mm(180),Mm(32),Mm(72),Mm(36)).name='Picture'
        table=slide.shapes.add_table(2,2,Mm(180),Mm(78),Mm(118),Mm(30))
        table.name='Table'
        for i,value in enumerate(['Item','Qty','Sample','12']):
            table.table.cell(i//2,i%2).text=value
        rect(slide,'Rectangle',180,120,118,23)
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    fixture(slide)
    box(slide,'Title',18,32,140,24,'09   Ctrl+A   /   Text boxes only')
    box(slide,'Detail',18,69,140,30,'Before: 5 mm horizontal padding')
    box(slide,'Note',18,113,140,30,'Only these three boxes should change.')
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    fixture(slide)
    box(slide,'Steps',18,32,140,54,'01   Inspect the board\n02   Verify the image\n03   Record the result')
    box(slide,'Summary',18,110,140,34,'04   Send the report')
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    fixture(slide)
    rect(slide,'11   No independent text boxes',18,48,140,48)
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    rect(slide,'12   AutoFit    /    Ctrl+A',18,10,284,20)
    box(slide,'A',18,44,68,40,'AX650A  |  1952 × 1944  |  30 FPS')
    box(slide,'B',18,102,164,42,'EVT1.1\nCamera module')
    rect(slide,'Keep unchanged',219,103,83,28)
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    rect(slide,'13    Copy A + B',20,9,280,20)
    rect(slide,'A',56,61,46,25)
    box(slide,'B',56,99,90,26,'Camera  |  EVT 1.4')
    for num in (14,15):
        slide=deck.slides.add_slide(deck.slide_layouts[6])
        rect(slide,f'{num}    Paste target    /    Keep this header',20,9,280,20)
        rect(slide,'Original',221,72,66,34)
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.oxml.ns import qn
    slide=deck.slides.add_slide(deck.slide_layouts[6])
    rect(slide,'16    字体检查   /   Font check',18,10,284,20)
    mixed=box(slide,'Mixed',18,40,284,32,'')
    para=mixed.text_frame.paragraphs[0]
    for value,size,bold,italic,color in [('相机 Camera  ',24,True,False,'185678'),('同步 Sync  ',18,False,True,'A23D19'),('30 FPS · 第 3 版',14,False,False,'216D64')]:
        run=para.add_run()
        run.text=value
        run.font.name='Times New Roman'
        run.font.size=Pt(size)
        run.font.bold=bold
        run.font.italic=italic
        run.font.color.rgb=RGBColor.from_string(color)
        ea=OxmlElement('a:ea')
        ea.set('typeface','宋体')
        run._r.get_or_add_rPr().append(ea)
    t=slide.shapes.add_table(2,2,Mm(18),Mm(88),Mm(135),Mm(42)).table
    for i,txt in enumerate(['参数 Item','规格 Spec','帧率 FPS','30 帧 / s']):
        t.cell(i//2,i%2).text=txt
    first=box(slide,'Group text',172,88,130,22,'组合内文字 Group 01')
    rect(slide,'传感器 Sensor',172,114,130,22)
    slide.shapes.add_group_shape([first,slide.shapes[-1]])
    box(slide,'Expected',18,146,284,20,'24 pt 粗体   /   18 pt 斜体   /   14 pt 常规')
    slide=deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text='17   快速组合   /   Ctrl+A'
    fixture(slide)
    box(slide,'Caption',22,64,128,26,'Camera 01  /  测试样品')
    slide=deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text='18   快速取消组合   /   每次一层'
    def group_pair(x,tag):
        rect(slide,tag,x,54,72,24)
        a=slide.shapes[-1]
        b=box(slide,tag+' text',x,84,72,24,tag+' 说明')
        return slide.shapes.add_group_shape([a,b])
    inner=group_pair(18,'A')
    note=box(slide,'Outer note',18,115,72,24,'外层标注')
    slide.shapes.add_group_shape([inner,note])
    group_pair(116,'B')
    stream.seek(0)
    slide.shapes.add_picture(stream,Mm(218),Mm(60),Mm(80),Mm(40)).name='Independent picture'
    slide=deck.slides.add_slide(deck.slide_layouts[5])
    slide.shapes.title.text='19   镜像测试    /    Flip'
    stream.seek(0)
    slide.shapes.add_picture(stream,Mm(22),Mm(55),Mm(82),Mm(41)).name='Top left circle'
    slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,Mm(121),Mm(55),Mm(60),Mm(32))
    left=slide.shapes.add_shape(MSO_SHAPE.OVAL,Mm(216),Mm(52),Mm(19),Mm(19))
    right=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Mm(248),Mm(78),Mm(35),Mm(17))
    slide.shapes.add_group_shape([left,right])
    tab=slide.shapes.add_table(1,2,Mm(22),Mm(122),Mm(261),Mm(22)).table
    tab.cell(0,0).text='左右镜像 → 白圈到右上'
    tab.cell(0,1).text='上下镜像 → 白圈到左下'
    # M1.7 fixtures. Only synthetic data, no external images or macros.
    def new_page(title):
        pg=deck.slides.add_slide(deck.slide_layouts[6])
        b=box(pg,'Instructions',12,9,296,18,title)
        b.text_frame.paragraphs[0].font.size=Pt(18)
        return pg
    slide=new_page('20    智能选择   /   只选图片 → 水平间距 5 mm → 恢复 → 矩阵 3 列')
    from pptx.enum.shapes import MSO_CONNECTOR
    for i,(x,y,w,h) in enumerate([(18,42,40,25),(78,42,48,26),(152,42,50,25),(218,42,56,32),(20,92,60,32)]):
        stream.seek(0)
        slide.shapes.add_picture(stream,Mm(x),Mm(y),Mm(w),Mm(h)).name='Grid '+str(i+1)
    slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,Mm(15),Mm(145),Mm(140),Mm(145))
    for name,x in [('Sample A',175),('Sample B',235)]:
        rect(slide,name,x,108,40,20)
        slide.shapes[-1].fill.fore_color.rgb = RGBColor(22,117,104)
    slide=new_page('21    跨页刷   /   选中左图取样，到下一页套用位置和尺寸')
    stream.seek(0)
    slide.shapes.add_picture(stream,Mm(26),Mm(48),Mm(112),Mm(56)).name='Brush source'
    rect(slide,'Style source',185,48,74,42)
    slide.shapes[-1].fill.fore_color.rgb=RGBColor(13,113,104)
    slide=new_page('22    跨页刷   /   右图等比放入或裁满样本框，试用原位换图')
    img=Image.new('RGB',(420,640),'#9B472B')
    pen=ImageDraw.Draw(img)
    pen.ellipse((120,230,300,410),outline='white',width=6)
    portrait=BytesIO()
    img.save(portrait,'PNG')
    portrait.seek(0)
    slide.shapes.add_picture(portrait,Mm(200),Mm(37),Mm(84),Mm(128)).name='Portrait target'
    rect(slide,'Style target',23,123,58,35)
    slide=new_page('23    工程标注   /   多选三件编号，单选一件标宽度、圈选、添加标签')
    for i,x in enumerate([34,128,222]):
        rect(slide,'Part '+str(i+1),x,62,62,43)
        slide.shapes[-1].fill.fore_color.rgb=RGBColor(38,82+28*i,108)
    slide=new_page('24    文稿检查   /   本页隐藏，含备注、越界、小字号、溢出和低清图片')
    slide._element.set('show','0')
    slide.notes_slide.notes_text_frame.text='检查备注定位。测试资料，可公开。'
    tiny=box(slide,'Small type',15,40,135,18,'8 pt nonstandard font')
    tiny.text_frame.paragraphs[0].font.size=Pt(8)
    tiny.text_frame.paragraphs[0].font.name='Times New Roman'
    box(slide,'Overflow',15,71,72,14,'这段文字故意溢出文本框，用于验证检查结果与问题定位。')
    rect(slide,'Outside',298,125,35,20)
    rect(slide,'Hidden shape',105,140,30,20)
    slide.shapes[-1]._element.nvSpPr.cNvPr.set('hidden','1')
    tiny_png=BytesIO()
    Image.new('RGB',(48,24),'#264d66').save(tiny_png,'PNG')
    tiny_png.seek(0)
    slide.shapes.add_picture(tiny_png,Mm(165),Mm(42),Mm(120),Mm(60)).name='10 ppi'
    OUT.mkdir(exist_ok=True)
    file = OUT/'M17-test.pptx'
    deck.save(file)
    slides = Presentation(file).slides
    assert len(slides)==24
    assert sum(o.shape_type==MSO_SHAPE_TYPE.PICTURE for o in slides[19].shapes)==5
    assert slides[20].shapes[1].width==Mm(112)
    assert slides[21].shapes[1].image.size==(420,640)
    assert slides[23]._element.get('show')=='0' and slides[23].has_notes_slide
    assert slides[23].shapes[-1].image.size==(48,24)
    assert slides[23].shapes[-2]._element.nvSpPr.cNvPr.get('hidden')=='1'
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
    for page,expected in [(8,3),(9,2),(10,0)]:
        objs=list(slides[page].shapes)
        assert sum(o.shape_type==MSO_SHAPE_TYPE.TEXT_BOX for o in objs)==expected
        assert any(o.has_table for o in objs) and any(o.shape_type==MSO_SHAPE_TYPE.PICTURE for o in objs)
        assert any(o.has_text_frame and o.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE for o in objs)
    assert len(slides[9].shapes[3].text_frame.paragraphs)==3
    sample_boxes=[o for o in slides[11].shapes if o.shape_type==MSO_SHAPE_TYPE.TEXT_BOX]
    assert len(sample_boxes)==2 and all(o.text_frame.word_wrap for o in sample_boxes)
    assert len(sample_boxes[1].text_frame.paragraphs)==2
    assert [o.name for o in slides[12].shapes][1:]==['A','B']
    for i in [13,14]:
        assert len(slides[i].shapes)==2 and slides[i].shapes[-1].name=='Original'
    runs=slides[15].shapes[1].text_frame.paragraphs[0].runs
    assert [r.font.size.pt for r in runs]==[24,18,14] and runs[0].font.bold and runs[1].font.italic
    assert all(r._r.rPr.find(qn('a:ea')).get('typeface')=='宋体' for r in runs)
    assert slides[15].shapes[2].has_table and len(slides[15].shapes[3].shapes)==2
    kinds=[o.shape_type for o in slides[16].shapes]
    assert set(kinds)=={MSO_SHAPE_TYPE.PLACEHOLDER,MSO_SHAPE_TYPE.PICTURE,MSO_SHAPE_TYPE.TABLE,MSO_SHAPE_TYPE.AUTO_SHAPE,MSO_SHAPE_TYPE.TEXT_BOX}
    groups=[o for o in slides[17].shapes if o.shape_type==MSO_SHAPE_TYPE.GROUP]
    assert len(groups)==2 and groups[0].shapes[0].shape_type==MSO_SHAPE_TYPE.GROUP
    assert slides[17].shapes[-1].shape_type==MSO_SHAPE_TYPE.PICTURE
    assert [o.shape_type for o in slides[18].shapes]==[MSO_SHAPE_TYPE.PLACEHOLDER,MSO_SHAPE_TYPE.PICTURE,MSO_SHAPE_TYPE.AUTO_SHAPE,MSO_SHAPE_TYPE.GROUP,MSO_SHAPE_TYPE.TABLE]
    root = ET.parse(ROOT/'ribbon.xml')
    code = (ROOT/'JTCore.bas').read_text(encoding='utf8')
    assert 'JTGuide' not in code and not any('Guide' in e.get('id','') for e in root.iter())
    for callback,n in [('JTClipboard',3),('JTMirror',2),('JTFilter',8),('JTLayout',5),('JTBrush',6),('JTReplace',3),('JTMark',9),('JTAudit',4),('JTExport',5)]:
        keys=[b.get('id') for b in root.iter() if b.get('onAction')==callback]
        assert len(set(keys))==n and all('"'+key+'"' in code for key in keys)
    assert sum(e.get('onAction')=='JTAllFonts' for e in root.iter())==1
    fontcode=code.split('Private Function IsIconFace')[1].split('Private Function CanQuickGroup')[0]
    assert '.NameAscii = "Arial"' in fontcode and '.NameFarEast = "微软雅黑"' in fontcode
    assert all(k not in fontcode for k in ['.Size =','.Bold =','.Italic =','.Color =','.Text =','.AutoSize =','.WordWrap ='])
    assert [e.get('id') for e in root.iter() if e.get('onAction')=='JTQuickGroup']==['jtQuickGroup','jtQuickUngroup']
    assert 'eligible = (obj.Type = msoGroup' in code and 'Set parts = targets.Ungroup' in code
    rotate=next(el for el in root.iter() if el.get('id')=='jtRotate')
    assert [b.get('id') for b in rotate][-2:]==['jtFlipH','jtFlipV']
    assert 'If newFrames(1).isMirror Then' in code and 'f.isMirror = True' in code
    assert 'Case "jtFlipH": axis = msoFlipHorizontal' in code
    assert 'Case "jtFlipV": axis = msoFlipVertical' in code
    fitmenu=next(e for e in root.iter() if e.get('id')=='jtFitMenu')
    assert [b.get('id') for b in fitmenu]==['jtFixed','jtGrow','jtFitBoth','jtShrink','jtWrapOn','jtWrapOff']
    assert 'f.wrapState = .WordWrap' in code and 's.TextFrame2.WordWrap = f.wrapState' in code
    commands = [e.get('id') for e in root.iter() if e.get('onAction')=='JTCommand']
    extra = [e.get('id') for e in root.iter() if e.get('onAction')=='JTArrange']
    textkeys=[e.get('id') for e in root.iter() if e.get('onAction')=='JTText']
    assert len(set(textkeys))==12 and all('"'+k+'"' in code for k in textkeys)
    assert 'SelectedObjects(' not in code.split('Public Sub JTText(')[1].split('End Sub')[0]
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
                links=ET.fromstring(z.read('customUI/_rels/customUI.xml.rels'))
                image_map={r.get('Id'):r.get('Target') for r in links}
                controls=[e for e in ET.fromstring(z.read(RIBBON)).iter() if e.tag.endswith(('}button','}menu','}toggleButton'))]
                assert len(controls)==len(image_map)==112
                for control in controls:
                    icon=Image.open(BytesIO(z.read('customUI/'+image_map[control.get('image')])))
                    assert icon.size==(16,16) and icon.mode=='RGBA' and icon.getbbox()
                code = (ROOT/'JTCore.bas').read_text(encoding='utf8')
                for el in ET.fromstring(z.read(RIBBON)).iter():
                    for key in ('onLoad','onAction','getLabel','getPressed','getSupertip'):
                        if key in el.attrib:
                            assert 'Public Sub '+el.get(key)+'(' in code
if __name__=='__main__':
    sample()
    test_package()
    print('PASS: sample, package, callback names')
