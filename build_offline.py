import io,zipfile,olefile,struct,re,pythoncom,tempfile
from pathlib import Path
import sys

from build import OUT,package
def decode(d):
 assert d[0]==1
 p=1; out=bytearray()
 while p<len(d):
  h=int.from_bytes(d[p:p+2],'little');end=p+3+(h&4095);p+=2;start=len(out)
  if not h&32768:
   out.extend(d[p:end]);p=end;continue
  while p<end:
   flags=d[p];p+=1
   for k in range(8):
    if p>=end:break
    if flags>>k&1:
     t=int.from_bytes(d[p:p+2],'little');p+=2
     n=16-max(4,(len(out)-start-1).bit_length())
     for _ in range((t&((1<<n)-1))+3):out.append(out[-1-(t>>n)])
    else:out.append(d[p]);p+=1
 return bytes(out)
def encode(data):
 out=bytearray([1])
 for base in range(0,len(data),4096):
  d=data[base:base+4096]
  b=bytearray()
  i=0
  while i<len(d):
   flag=len(b)
   b.append(0)
   for k in range(8):
    if i>=len(d): break
    bits=max(4,(i-1).bit_length())
    limit=min(len(d)-i,(1<<(16-bits))+2)
    best=2
    pos=-1
    if limit>=3:
     j=d.rfind(d[i:i+3],0,i)
     while j>=0:
      size=3
      while size<limit and d[j+size]==d[i+size]:size+=1
      if size>best:best,pos=size,j
      if size==limit:break
      j=d.rfind(d[i:i+3],0,j+2)
    if pos>=0:
     b[flag]|=1<<k
     b.extend(struct.pack('<H',((i-pos-1)<<(16-bits))|(best-3)))
     i+=best
    else:
     b.append(d[i])
     i+=1
  assert 0<len(b)<=4096
  out.extend(struct.pack('<H',0xb000|(len(b)-1)))
  out.extend(b)
 return bytes(out)
src=OUT/'source-M1.pptm'
with zipfile.ZipFile(src) as z: raw=z.read('ppt/vbaProject.bin')
o=olefile.OleFileIO(io.BytesIO(raw))
directory=decode(o.openstream('VBA/dir').read())
offsets=list(re.finditer(b'\x31\0\x04\0\0\0',directory))
assert len(offsets)==2
for m,name in zip(offsets,['JTCore','JTEvents']):
 off=int.from_bytes(directory[m.end():m.end()+4],'little')
 old=decode(o.openstream('VBA/'+name).read()[off:])
 assert decode(encode(old))==old
core=(OUT/'JTCore.bas').read_bytes()
assert old[old.index(b'Option Explicit'):].replace(b'Attribute Host.VB_VarHelpID = -1\r\n',b'').strip()==(OUT/'JTEvents.cls').read_bytes().split(b'Option Explicit')[1].strip().join([b'Option Explicit\r\n',b''])
directory=bytearray(directory)
for m in offsets:directory[m.end():m.end()+4]=bytes(4)
streams={'JTCore':encode(core),'JTEvents':encode(old),'dir':encode(bytes(directory)),'_VBA_PROJECT':bytes.fromhex('cc61ffff000000')}
def put(st,name,data):
 x=st.CreateStream(name,18,0,0)
 x.Write(data)
 x.Commit(0)
def create(binpath):
 root=pythoncom.StgCreateDocfile(str(binpath),4114,0)
 for n in ['PROJECT','PROJECTwm']:put(root,n,o.openstream(n).read())
 v=root.CreateStorage('VBA',18,0,0)
 for n,d in streams.items():put(v,n,d)
 v.Commit(0);root.Commit(0)
with tempfile.TemporaryDirectory(dir=OUT) as tmp:
 path=Path(tmp)/'project.bin'
 create(path)
 previous=OUT/'ppt-efficient-tools-M143.ppam'
 if previous.exists():
  with zipfile.ZipFile(previous) as prior:
   prior_data=prior.read('ppt/vbaProject.bin')
  earlier=olefile.OleFileIO(io.BytesIO(prior_data))
  current=olefile.OleFileIO(io.BytesIO(path.read_bytes()))
  if earlier.listdir()==current.listdir() and all(earlier.openstream(n).read()==current.openstream(n).read() for n in current.listdir()):
   path.write_bytes(prior_data)
 seed=Path(tmp)/'seed.pptm'
 with zipfile.ZipFile(src) as z,zipfile.ZipFile(seed,'w',zipfile.ZIP_DEFLATED) as w:
  for n in z.namelist():w.writestr(n,path.read_bytes() if n=='ppt/vbaProject.bin' else z.read(n))
 for ext in ['.ppam','.pptm']:
  dst=OUT/('ppt-efficient-tools-M144'+ext)
  package(seed,dst)
  with zipfile.ZipFile(dst) as z:
   project=olefile.OleFileIO(io.BytesIO(z.read('ppt/vbaProject.bin')))
   for name,expected in [('JTCore',core),('JTEvents',old),('dir',directory)]:
    assert decode(project.openstream('VBA/'+name).read())==expected
   assert z.read('customUI/customUI.xml')==Path('ribbon.xml').read_bytes()
   print(dst,dst.stat().st_size)
