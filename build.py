from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET
import sys

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'build'
REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
UI = 'http://schemas.microsoft.com/office/2006/relationships/ui/extensibility'
RIBBON = 'customUI/customUI.xml'

def package(src, dst):
    ribbon = (ROOT / 'ribbon.xml').read_bytes()
    from ribbon_icons import glyph
    root = ET.fromstring(ribbon)
    images = {e.get('image'):glyph(e.get('id')) for e in root.iter() if e.get('image')}
    image_rels = ET.Element('Relationships',xmlns=REL)
    for rid in images:
        ET.SubElement(image_rels,'Relationship',Id=rid,Target='icons/'+rid+'.png',
                      Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
    with ZipFile(src) as z:
        if 'ppt/vbaProject.bin' not in z.namelist():
            raise ValueError('Missing VBA project')
        rel = ET.fromstring(z.read('_rels/.rels'))
        if RIBBON in z.namelist() or any('ui/extensibility' in r.get('Type','') for r in rel):
            raise ValueError('Use a clean macro presentation without a Ribbon')
        ET.SubElement(rel, '{%s}Relationship' % REL, Id='rIdLayoutTools', Type=UI, Target=RIBBON)
        types = ET.fromstring(z.read('[Content_Types].xml'))
        main = next(e for e in types if e.get('PartName') == '/ppt/presentation.xml')
        if main.get('ContentType') != 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml':
            raise ValueError('Expected PPTM')
        if dst.suffix == '.ppam':
            main.set('ContentType','application/vnd.ms-powerpoint.addin.macroEnabled.main+xml')
        ET.SubElement(types, '{%s}Override' % types.tag[1:].split('}')[0],
                      PartName='/'+RIBBON, ContentType='application/xml')
        if not any(e.get('Extension','').lower()=='png' for e in types):
            types.insert(0, ET.Element('{%s}Default'%types.tag[1:].split('}')[0],Extension='png',ContentType='image/png'))
        changes = {'_rels/.rels':rel,'[Content_Types].xml':types}
        if 'docProps/core.xml' in z.namelist():
            core=ET.Element('cp:coreProperties',{'xmlns:cp':'http://schemas.openxmlformats.org/package/2006/metadata/core-properties','xmlns:dc':'http://purl.org/dc/elements/1.1/'})
            ET.SubElement(core,'dc:title').text='排版工具'
            ET.SubElement(core,'dc:creator').text='PPT Efficient Tools'
            changes['docProps/core.xml']=core
        with ZipFile(dst,'w',ZIP_DEFLATED) as out:
            for name in z.namelist():
                out.writestr(name, ET.tostring(changes[name], encoding='utf-8', xml_declaration=True)
                             if name in changes else z.read(name))
            out.writestr(RIBBON, ribbon)
            out.writestr('customUI/_rels/customUI.xml.rels',ET.tostring(image_rels,encoding='utf-8',xml_declaration=True))
            for rid,data in images.items():
                out.writestr('customUI/icons/'+rid+'.png',data)
        with ZipFile(dst) as check:
            assert check.testzip() is None
            assert check.read('ppt/vbaProject.bin') == z.read('ppt/vbaProject.bin')

if __name__ == '__main__':
    OUT.mkdir(exist_ok=True)
    for name in ('JTCore.bas','JTEvents.cls'):
        source = (ROOT/name).read_text(encoding='utf-8-sig')
        (OUT/name).write_text(source, encoding='gbk')
    src = Path(sys.argv[1]) if len(sys.argv)>1 else OUT/'source-M17.pptm'
    if sys.argv[1:] == ['--prepare']:
        sys.exit(0)
    if src.name.lower() in ('source.pptm','source-m01.pptm','source-m1.pptm','source-m11.pptm','source-m12.pptm','source-m13.pptm','source-m131.pptm','source-m14.pptm','source-m141.pptm','source-m142.pptm','source-m143.pptm','source-m144.pptm','source-m145.pptm','source-m146.pptm'):
        sys.exit('Old M0 source. Import updated modules into source-M17.pptm.')
    if len(sys.argv) == 1:
        from win32com.client import Dispatch
        if src.exists(): raise FileExistsError("Move build/source-M17.pptm before rebuilding, or specify it explicitly")
        app = Dispatch('PowerPoint.Application')
        deck = app.Presentations.Add(False)
        try:
            for name in ('JTCore.bas','JTEvents.cls'):
                deck.VBProject.VBComponents.Import(str(OUT/name))
            deck.SaveAs(str(src.resolve()),25)
        finally:
            deck.Saved = True
            deck.Close()
    for ext in ('.pptm','.ppam'):
        package(src, OUT/('ppt-efficient-tools-M17'+ext))
    print('Built in', OUT)

