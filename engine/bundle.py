"""Package the customer's frozen document modules. The SDK and templates stay local."""
from pathlib import Path
import struct,zlib,marshal,sys,zipfile
from PyInstaller.archive.readers import CArchiveReader
assert sys.version_info[:2]==(3,12)
sdk,templates=map(Path,sys.argv[1:3]);root=Path(__file__).resolve().parent
reader=CArchiveReader(str(sdk))
raw=sdk.read_bytes()
sig=struct.Struct("!8sIIII64s")
magic,size,offset,length,ver,dll=sig.unpack(raw[-88:])
assert ver==312 and magic.startswith(b'MEI')
pos=len(raw)-size+offset
toc=bytearray(raw[pos:pos+length])
src='COMPARE_SOURCE='+repr((root/'compare.py').read_text('utf8'))+'\n'+(root/'surface.py').read_text('utf-8-sig')
compile(src,'surface.py','exec')
wrapper="""import tkinter as tk,sys,marshal,traceback,os
from pathlib import Path
channel=Path(os.environ['FLOW_CHANNEL'])
mainloop=tk.Tk.mainloop
def start(root,*args):
 tk.Tk.mainloop=mainloop
 root.withdraw()
 env=dict(window=root,ctx=sys._getframe(1).f_locals,channel=channel)
 exec(%r,env)
 mainloop(root)
tk.Tk.mainloop=start
try:exec(marshal.loads(%r),globals())
except BaseException:
 (channel/'error').write_text(traceback.format_exc(),encoding='utf8')
 raise
"""%(src,reader.extract('shell'))
code=marshal.dumps(compile(wrapper,'host.py','exec'));blob=zlib.compress(code,9)
i=0
while i<len(toc):
 n=struct.unpack_from('!I',toc,i)[0]
 if toc[i+18:i+n].split(b'\0')[0]==b'shell':
  struct.pack_into('!III',toc,i+4,offset,len(blob),len(code));break
 i+=n
else:raise ValueError('unsupported SDK')
with zipfile.ZipFile(root/'worker.zip','w',zipfile.ZIP_DEFLATED,compresslevel=1) as z:
 z.writestr('Documents.exe',raw[:pos]+blob+toc+sig.pack(magic,size+len(blob),offset+len(blob),length,ver,dll))
if '--worker-only' in sys.argv:sys.exit(0)
with zipfile.ZipFile(root/'bundle.zip','w',zipfile.ZIP_DEFLATED,compresslevel=2) as z:
 for folder in ['_internal_ina_packing','06下单发票资料']:
  for f in (templates/folder).rglob('*'):
   if f.is_file() and not f.name.startswith('~$'):z.write(f,f.relative_to(templates))
 for f in templates.glob('*.xlsx'):
  if not f.name.startswith('~$') and ('模板' in f.name or '模版' in f.name):z.write(f,f.name)
 z.write(root/'flow.ico','flow.ico')
 z.writestr('rn-start.txt',str(int(sys.argv[3])))
