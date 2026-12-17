from pathlib import Path
import os,sys,json,subprocess,math
from collections import defaultdict
from datetime import datetime
import openpyxl as xl
from openpyxl.styles import PatternFill,Font
from openpyxl.utils import get_column_letter
import tkinter as tk
from tkinter import ttk,filedialog as fd,messagebox as mb,simpledialog as sd
home=Path(os.environ['FLOW_HOME'])
db=home/'center.sqlite'
vendors=['泰克','暖嘉','伊家乐','窗之盛']
ways='空运 卡航 铁路 海运'.split()
po='供应商 采购单 SKU 采购数量 启用前已发 周期截止'.split()
cols='供应商 采购单 SKU 站点 运输方式 箱数 每箱件数 长 宽 高 每箱毛重 货件号 排除原因'.split()
def sheet(w,n,h,rows=()):
 s=w.create_sheet(n);s.append(h)
 for r in rows:s.append(r)
 for c in s[1]:
  c.fill=PatternFill('solid',fgColor='125B61');c.font=Font(color='FFFFFF',bold=True)
  s.column_dimensions[c.column_letter].width=22
 s.freeze_panes='D2';s.auto_filter.ref=s.dimensions
 return s
def book():
 w=xl.Workbook();w.remove(w.active);return w
def template():
 f=fd.asksaveasfilename(defaultextension='.xlsx',initialfile='每周计划.xlsx')
 if not f:return
 w=book();sheet(w,'采购底账',po);sheet(w,'本周明细',cols)
 sheet(w,'填写说明',['字段','填写方式'],[
 ['采购底账','每周带入全部未结采购行，供应商+采购单+SKU 唯一。启用前已发固定填写，之后由程序累计。'],
 ['本周明细','一行一种箱规，长宽高 cm，毛重 kg。仅支持整箱。货件号全空自动分票，或全部填写实际票号。'],
 ['供应商','泰克（旭海）、暖嘉、伊家乐、窗之盛。站点 EU UK CA。空运、卡航、铁路、海运。'],
 ['排除原因','后台报错无法处理时填写，重新生成。排除行不扣库存。请粘贴值，编号用文本。'],
 ['提交','确认实际发出后才登记。同一批次重新生成会替换输出视图，历史文件仍保留。']])
 w['填写说明'].column_dimensions['B'].width=110;w.save(f);os.startfile(f)
def read(s,h):
 it=s.values;head=list(next(it,()))
 if not set(h)<=set(head):raise ValueError(s.title+' 缺列 '+str(set(h)-set(head)))
 for i,r in enumerate(it,2):
  if any(x is not None for x in r):yield i,[str(r[head.index(k)] if r[head.index(k)]!=None else '').strip() for k in h]
def key(r):
 if r[0] in ('旭海','泰克（旭海）','泰克(旭海)'):r[0]='泰克'
 if r[0] not in vendors or not all(r[:3]):raise ValueError('检查供应商、采购单、SKU '+str(r[:3]))
 return tuple(r[:3])
def num(x,integer=True):
 a=float(x)
 if not math.isfinite(a) or a<=0 or integer and not a.is_integer():raise ValueError('数量或尺寸错误 '+x)
 return int(a) if integer else a
def run(f,state,b):
 w=xl.load_workbook(f,data_only=True);left={};total={};used=defaultdict(int);groups=defaultdict(list);skip=[];errors=[];manual=set()
 for name,rec in state.items():
  if name!=b and (rec['sent'] or rec.get('reserved')):
   for r in rec['qty']:used[tuple(r[:3])]+=r[3]
 for i,r in read(w['采购底账'],po):
  k=key(r)
  if k in left:raise ValueError('重复采购行 '+str(k))
  total[k]=num(r[3]);left[k]=total[k]-(num(r[4]) if r[4] and r[4]!='0' else 0)-used[k],r[5]
 qty=defaultdict(int)
 for i,r in read(w['本周明细'],cols):
  if r[-1]:skip.append(r);continue
  k=key(r);site,way=r[3:5]
  if site not in ['EU','UK','CA'] or way not in ways:raise ValueError('站点或运输方式错误 行 '+str(i))
  n,p=map(num,r[5:7]);l,d,h,g=[num(x,False) for x in r[7:11]]
  v=round(l*d*h/1e6,12)
  if not 0<v<=20:raise ValueError('单箱体积异常 行 '+str(i))
  qty[k]+=n*p;manual.add(bool(r[11]))
  groups[r[0],site,way,r[11]].append((r[:5]+[p,l,d,h,g],n,v))
 for k,q in qty.items():
  if k not in left:errors.append(str(k)+' 未匹配采购单')
  elif q>left[k][0]:errors.append(f'{k} 本批{q} 超采购总量{total[k]}' if q>total[k] else f'{k} 本批{q} 超剩余{left[k][0]}')
 if errors:raise ValueError('\n'.join(errors[:18]))
 if len(manual)>1:raise ValueError('货件号请全部填写或全部留空')
 tickets={};notes=[]
 for (a,s,m,t),rows in sorted(groups.items(),key=lambda x:ways.index(x[0][2])):
  count=1 if t else max(1,math.ceil(sum(n*v for _,n,v in rows)/20-1e-12))
  bins=[[] for _ in range(count)];vol=[0.]*count;seen=defaultdict(lambda:defaultdict(int))
  for r,n,v in sorted(rows,key=lambda x:-x[2]):
   for _ in range(n):
    j=min((i for i,x in enumerate(vol) if x+v<=20+1e-10),key=lambda i:(seen[r[2]][i],vol[i]),default=None)
    if j is None:
     if t:raise ValueError(t+' 超过20立方')
     j=len(vol);bins.append([]);vol.append(0.)
    bins[j].append(tuple(r));vol[j]+=v;seen[r[2]][j]+=1
  for boxes in bins:
   if not boxes:continue
   name=t or f'{s}-{m}-{len(tickets)+1:02}'
   if name in tickets or len(name)>31 or any(c in name for c in ':/\\?*[]'):raise ValueError('票号重复或不能作为表名 '+name)
   from collections import Counter
   tickets[name]=[list(r)+[n,n*r[5],round(n*math.prod(r[6:9])/1e6,10),round(n*r[9],4)] for r,n in Counter(boxes).items()]
   for sku in seen:
    if not any(r[2]==sku for r in boxes):notes.append([name,sku,'未覆盖，请复核箱数及容量'])
 out=home/'批次'/b/datetime.now().strftime('%Y%m%d-%H%M%S-%f');out.mkdir(parents=True)
 hd=cols[:5]+cols[6:11]+['箱数','总发货数','体积/cbm','总毛重']
 summary=book();fact={};sites={};tasks={};overview=[]
 for j,(name,rs) in enumerate(tickets.items(),1):
  a,_,_,s,m=rs[0][:5];fact.setdefault(a,book());sheet(fact[a],name,hd,rs)
  sites.setdefault(s,[]).extend([[name]+r for r in rs])
  z=book();sheet(z,'发货数据',hd,rs);z.save(out/f'{j:02}-{s}-{m}-发货数据.xlsx')
  overview.append([j,name,a,s,m]+[round(sum(r[i] for r in rs),10) for i in range(10,14)])
  tasks[name]=a
 for a,z in fact.items():z.save(out/(a+'-工厂汇总.xlsx'))
 for s,rs in sites.items():sheet(summary,s,['货件号']+hd,rs)
 sheet(summary,'货件目录',['文件序号','货件号','工厂','站点','运输']+hd[-4:],overview)
 sheet(summary,'余额',po[:4]+['本批前剩余','本批','预计剩余','截止'],[list(k)+[total[k],v,qty[k],v-qty[k],end] for k,(v,end) in left.items()])
 sheet(summary,'排除',cols,skip);sheet(summary,'分散提醒',['票号','SKU','原因'],notes);summary.save(out/'本周核对.xlsx')
 return dict(path=str(out),qty=[list(k)+[q] for k,q in qty.items() if q],tasks=tasks,sent=False,progress={})
def merge():
 files=fd.askopenfilenames(title='每票一份运营发货数据，按供应商汇总',filetypes=[('Excel','*.xlsx')])
 if not files:return
 state=current();group={};seen=set()
 for f in files:
  z=xl.load_workbook(f,read_only=True,data_only=True)
  if '发货数据' not in z.sheetnames:raise ValueError(Path(f).name+' 缺少发货数据页')
  s=z['发货数据'];head=list(next(s.values))
  keep=[x for x in ('SKU','总发货数','箱规','每箱件数','箱数','长','宽','高','每箱毛重','总毛重','每箱净重','总净重','体积/cbm') if x in head]
  if not set(['SKU','总发货数','箱数'])<=set(keep):raise ValueError('缺少 SKU、箱数或总发货数')
  ids=[tid for tid,r in state.items() if r.get('source')==str(f)] or re.findall('FBA[A-Z0-9]{7,}',Path(f).stem.upper())
  tid=ids[0] if len(ids)==1 else sd.askstring('确认票号',Path(f).name+' 对应的 FBA 货件号')
  if not tid:return
  tid=tid.strip().upper()
  if tid in seen or not re.fullmatch('FBA[A-Z0-9]{7,25}',tid):raise ValueError(tid+' 重复或格式无效')
  seen.add(tid);rec=state.get(tid,{})
  if rec.get('cancelled'):raise ValueError(tid+' 已取消')
  names={rec.get('tasks',{}).get(tid)}-{None};rows=[];actual=defaultdict(int)
  for r in s.iter_rows(min_row=2,values_only=True):
   sku=str(r[head.index('SKU')] or '').strip()
   if sku in ('合计','总计','汇总'):continue
   if not sku:
    if r[head.index('总发货数')]:raise ValueError(tid+' 有数量但缺少 SKU')
    continue
   if '供应商' in head:names.add(key([str(r[head.index('供应商')]).strip(),'_',sku])[0])
   actual[sku]+=num(r[head.index('总发货数')]);num(r[head.index('箱数')])
   rows.append([r[head.index(h)] for h in keep])
  if not rows or len(names)>1:raise ValueError(tid+' 无明细或供应商冲突')
  if rec:
   expected=defaultdict(int)
   for item in rec['qty']:expected[item[2]]+=item[3]
   if expected!=actual:raise ValueError(tid+' SKU 数量与登记不一致')
  a=next(iter(names)) if names else sd.askstring('确认工厂',Path(f).name+'\n'+' / '.join(vendors))
  if a not in vendors:raise ValueError('未指定有效供应商')
  if a not in group:group[a]=book()
  sheet(group[a],tid,keep,rows)
 out=home/'整周汇总'/datetime.now().strftime('%Y%m%d-%H%M%S-%f');out.mkdir(parents=True)
 for a,z in group.items():z.save(out/(a+'.xlsx'))
 os.startfile(out)

ledger=home/'采购与周报.xlsx'
hist=po[:3]+['货件号','实发数量']
report=po[:4]+['期初已发','历史货件','系统实发','剩余可发','本周报货','发后剩余','核对结果','已建未发']
def initialize():
 if ledger.exists():return
 w=book();sheet(w,'采购底账',po);sheet(w,'历史实发',hist);sheet(w,'本周明细',cols)
 sheet(w,'操作说明',['工作表','怎么填'],[
 ['采购底账','每个订单每个SKU一行。启用前已发填未录入历史明细的数量，没有填0。以后只追加新订单。'],
 ['历史实发','仅填启用前已发出的旧票，同一票同一订单同一SKU合并一行。与期初数量及系统实发不能重复。'],
 ['本周明细','每周清空上周数据，保留表头。只查数量填供应商、采购单、SKU、箱数、每箱件数即可。'],
 ['继续拆票','补齐站点 EU UK CA，运输方式 空运 卡航 铁路 海运，长宽高 cm，每箱毛重 kg。货件号留空自动拆票。'],
 ['填写要求','泰克（旭海）、暖嘉、伊家乐、窗之盛。编号用文本，数据粘贴为值。排除原因非空的行不计。']])
 w['操作说明'].column_dimensions['B'].width=118;w.save(ledger)
def calculate(w,state):
 base={};past=defaultdict(int);now=defaultdict(int);held=defaultdict(int);sent=defaultdict(int);seen=set();trace=[]
 for i,r in read(w['采购底账'],po):
  k=key(r)
  if k in base:raise ValueError('底账重复 '+str(k))
  base[k]=(num(r[3]),num(r[4]) if r[4] and r[4]!='0' else 0)
 for i,r in read(w['历史实发'],hist):
  k=key(r);ident=(k,r[3].upper())
  if k not in base or not r[3] or ident in seen:raise ValueError('历史实发第%d行 采购未匹配、缺票号或记录重复 '%i+str(ident))
  seen.add(ident);past[k]+=num(r[4]);trace.append(r)
 for b,v in state.items():
  if (v.get('reserved') or v['sent']) and any(t==b.upper() for _,t in seen):raise ValueError('历史表和系统重复登记 '+b)
  if v.get('reserved') and not v['sent']:
   if any(tuple(r[:3]) not in base for r in v['qty']):raise ValueError('预占货件缺少采购底账 '+b)
   for r in v['qty']:held[tuple(r[:3])]+=r[3];trace.append(list(r[:3])+['已建未发 '+b,r[3]])
  if v['sent']:
   for r in v['qty']:
    k=tuple(r[:3]);sent[k]+=r[3];trace.append(list(k)+['系统批次 '+b,r[3]])
 for i,r in read(w['本周明细'],cols):
  if r[-1]:continue
  k=key(r)
  if k not in base:raise ValueError('本周第%d行未匹配采购单 '%i+str(k))
  now[k]+=num(r[5])*num(r[6])
 out=[]
 for k,(q,o) in base.items():
  l=q-o-past[k]-sent[k]-held[k];n=now[k]
  msg='历史超发' if l<0 else '超采购总量' if n>q else '超剩余 '+str(n-l)+' 件' if n>l else '通过' if n else '未报货'
  out.append(list(k)+[q,o,past[k],sent[k],l,n,l-n,msg,held[k]])
 return sorted(out,key=lambda r:(r[9]>=0,not r[8])),trace
def scan(folder,w):
 import re
 known={(key(r),r[3].upper()):num(r[4]) for i,r in read(w['历史实发'],hist)}
 pending={};log=[]
 for f in Path(folder).rglob('*.xlsx'):
  if f.name.startswith('~$') or f.resolve()==ledger.resolve():continue
  try:
   z=xl.load_workbook(f,data_only=True,read_only=True)
   for s in z:
    rr=s.values;head=None
    for j,row in enumerate(rr):
     if j>25:break
     h=[str(x).strip() for x in row]
     for idx,opts in enumerate([['供应商','工厂'],['采购单','采购单号','采购订单号'],['SKU','MSKU','卖家SKU'],['货件号','FBA编号','货件编号','货件ID'],['实发数量','总发货数','发货数量','发货数']]):
      for x in opts:
       if x in h:h[h.index(x)]=hist[idx];break
     if set(hist[:3]+hist[4:])<=set(h):head=h;break
    if not head:log.append([str(f),s.title,'未找到所需列']);continue
    local=defaultdict(int);ids=re.findall('FBA[A-Z0-9]{7,}',f.stem.upper())
    try:
     for row in rr:
      r=[str(row[head.index(x)] or '').strip() if x in head else '' for x in hist]
      if not any(r):continue
      ticket=r[3].upper() or (ids[0] if len(ids)==1 else '')
      if not ticket:raise ValueError('缺货件号')
      local[key(r),ticket]+=num(r[4])
    except Exception as e:log.append([str(f),s.title,'整页跳过 '+str(e)]);continue
    for ident,q in local.items():
     if ident in known or ident in pending:
      if known.get(ident,pending.get(ident))!=q:raise RuntimeError('同票数量冲突，停止导入 '+str(ident))
      log.append([str(f),s.title,'重复跳过 '+str(ident)])
     else:pending[ident]=q;log.append([str(f),s.title,'候选 '+str(ident)+' '+str(q)])
   z.close()
  except RuntimeError:raise
  except Exception as e:log.append([str(f),'读取异常',str(e)])
 return [list(k)+[t,q] for (k,t),q in pending.items()],log
import re,shutil,copy
from datetime import date,timedelta
ink='#202C46';muted='#64728A';paper='#F5F7FB';blue='#3657C8';line='#E2E7F1';white='#FFFFFF'
window.title('FlowShip · 文档工作区');window.withdraw()
window.option_add('*Font',('Microsoft YaHei UI',10))
window.iconbitmap(str(Path(sys.executable).parent/'flow.ico'))
window.report_callback_exception=lambda t,v,tb:mb.showerror('暂未完成',str(v))
shell=ctx['shell'];shell.pack_forget();ctx['side'].pack_forget();ctx['footer'].pack_forget()
window.configure(bg=paper)
rail=tk.Frame(window,bg=white,width=194);rail.pack_propagate(False)

def skin():
 st=ttk.Style()
 st.configure('Desk.Treeview',background=white,fieldbackground=white,foreground=ink,rowheight=36,font=('Microsoft YaHei UI',10),borderwidth=0)
 st.configure('Desk.Treeview.Heading',background='#EDF1F8',foreground=muted,font=('Microsoft YaHei UI',9,'bold'),padding=(4,9),relief='flat')
 st.map('Desk.Treeview',background=[('selected','#DFE8FF')],foreground=[('selected',ink)])
 st.configure('TButton',padding=(6,4),font=('Microsoft YaHei UI',10))
skin()
def bar(p,bg=None,x=0,y=0):
 b=tk.Frame(p,bg=bg or p['bg']);b.pack(fill='x',padx=x,pady=y);return b
def txt(p,t,size=10,color=ink,bold=False,side='left',pad=0):
 l=tk.Label(p,text=t,bg=p['bg'],fg=color,font=('Microsoft YaHei UI',size,'bold' if bold else 'normal'),anchor='w',justify='left')
 l.pack(side=side,padx=pad);return l
def action(p,t,cmd,primary=False):
 b=tk.Button(p,text=t,bg=blue if primary else white,fg=white if primary else ink,activebackground='#E3EAFF',activeforeground=ink,command=cmd,font=('Microsoft YaHei UI',10,'bold' if primary else 'normal'),relief='flat',bd=0,padx=12,pady=7,cursor='hand2')
 b.pack(side='left',padx=(0,7));return b
def table(p,heads,widths):
 area=tk.Frame(p,bg=white,highlightbackground=line,highlightthickness=1);area.pack(fill='both',expand=True,pady=(10,0))
 g=ttk.Treeview(area,columns=heads,show='headings',style='Desk.Treeview',height=5,selectmode='browse')
 for j,(k,w) in enumerate(zip(heads,widths)):
  g.heading(k,text=k);g.column(k,width=w,minwidth=60,anchor='w' if j<3 else 'center')
 for orient,side,fill in [('vertical','right','y'),('horizontal','bottom','x')]:
  s=ttk.Scrollbar(area,orient=orient,command=g.yview if fill=='y' else g.xview);s.pack(side=side,fill=fill);g.configure(**{fill+'scrollcommand':s.set})
 g.pack(fill='both',expand=True);g.tag_configure('bad',foreground='#A23827',background='#FFF0E9');g.tag_configure('alt',background='#F8FAFE');g.tag_configure('due',foreground='#915814',background='#FFF8DC')
 return g
import sqlite3
def readrecords(con):
 result={k:json.loads(j) for k,j in con.execute('select id,body from records')}
 for key1,v,p,s,q in con.execute('select id,v,p,s,q from holds'):
  if key1 not in result:
   result[key1]=dict(sent=False,reserved=True,week=datetime.now().strftime('%G-W%V'),tasks={key1:v},qty=[],path=str(home),progress={key1:[1,'','','待定']})
  if 'manual' not in result[key1]:result[key1]['qty'].append([v,p,s,q])
 return result
def dataread():
 with sqlite3.connect(db) as con:return readrecords(con)
def storedata(data):
 with sqlite3.connect(db) as con:
  con.execute('begin immediate')
  if readrecords(con)!=snapshot[0]:raise ValueError('记录已改变，重新选择货件。')
  for tid,r in data.items():
   if r==snapshot[0].get(tid):continue
   if con.execute('select 1 from past where id=?',(tid,)).fetchone():raise ValueError('历史实发中已存在 '+tid)
   con.execute('delete from holds where id=?',(tid,))
   r['manual']=True
   if not r.get('cancelled'):
    for v,p,s,q in r['qty']:
     a=con.execute('select total-sent-coalesce((select sum(q) from holds where v=? and p=? and s=?),0) from orders where v=? and p=? and s=?',(v,p,s)*2).fetchone()
     if not a or q<=0 or a[0]<q:raise ValueError('余额不足或采购单未同步 '+s)
     con.execute('insert into holds values(?,?,?,?,?)',(tid,v,p,s,q))
   con.execute('insert or replace into records values(?,?)',(tid,json.dumps(r,ensure_ascii=False)))
 snapshot[0]=copy.deepcopy(data)
def current():
 snapshot[0]=dataread();return copy.deepcopy(snapshot[0])
snapshot=[dataread()]
def cleanbook():
 w=book();sheet(w,'本周明细',cols);sheet(w,'历史实发',hist)
 with sqlite3.connect(db) as con:
  sheet(w,'采购底账',po,con.execute('select v,p,s,total,sent,d from orders').fetchall())
 return w
def loadbook():
 initialize();w=xl.load_workbook(ledger)
 if '历史实发' not in w.sheetnames:sheet(w,'历史实发',hist)
 if w['采购底账'].max_row==1:
  with sqlite3.connect(db) as con:
   for row in con.execute('select v,p,s,total,sent,d from orders'):w['采购底账'].append(row)
 for s in ('采购底账','本周明细','历史实发'):
  for row in w[s].rows:
   for c in row:
    if c.data_type=='f':raise ValueError(f'{s} {c.coordinate} 为公式，请粘贴为值，避免漏算。')
 return w

def validate(w,data):
 rows,_=calculate(w,data)
 if any(r[7]<0 for r in rows):raise ValueError('底账数量小于已发加预占，请核对后再登记。')
 return rows
def history():
 folder=fd.askdirectory(title='仅选择已实发历史文件夹')
 if not folder:return
 w=loadbook();rows,log=scan(folder,w)
 z=book();sheet(z,'待核对',hist,rows);sheet(z,'扫描日志',['文件','工作表','结果'],log)
 target=home/('旧票扫描'+datetime.now().strftime('%Y%m%d%H%M%S')+'.xlsx');z.save(target);os.startfile(target)
 mb.showinfo('核对后入账',f'找到 {len(rows)} 行。请检查日志和期初数，把不重复的候选行粘贴到「历史实发」。')
def buildpage(title,desc):
 p=tk.Frame(window,bg=paper,padx=24,pady=18)
 h=bar(p);txt(h,title,18,ink,True);txt(h,date.today().strftime('%Y / %m / %d   ·   第 %V 周'),10,muted,side='right')
 txt(bar(p,y=(3,14)),desc,10,muted)
 return p
def metrics(p,names):
 r=bar(p);items=[]
 for i,name in enumerate(names):
  r.columnconfigure(i,weight=1,uniform='stat')
  c=tk.Frame(r,bg=white,highlightbackground=line,highlightthickness=1,padx=14,pady=9);c.grid(row=0,column=i,sticky='nsew',padx=(0,10 if i<3 else 0))
  txt(bar(c),name,9,muted);items.append(txt(bar(c),'—',18,[ink,blue,'#167864','#AC511D'][i],True))
 return items
def values(items,nums):
 for l,n in zip(items,nums):l.config(text=f'{n:,}')
def query(p,fn):
 txt(p,'搜索 ',9,muted);v=tk.StringVar();e=ttk.Entry(p,textvariable=v,width=18);e.pack(side='left',ipady=4);v.trace_add('write',lambda *args:fn());return v
def sample():
 w=book();k=['泰克','示例-01','白色140'];sheet(w,'采购底账',po,[k+[1000,0,'']]);sheet(w,'历史实发',hist,[k+['票%02d'%i,20] for i in range(30)]);sheet(w,'本周明细',cols,[k+['EU','海运',9,50]])
 display(w,{},True)
def display(w,data,demo=False):
 rows,tr=calculate(w,data);due={}
 for i,r in read(w['采购底账'],po):
  if r[5]:
   try:due[key(r)]=date.fromisoformat(r[5][:10].replace('/','-'))
   except ValueError:raise ValueError('周期截止请用 YYYY-MM-DD 格式，第 '+str(i)+' 行')
 cache[:]=[rows,tr,due,demo]
 empty.place_forget()
 if not rows:empty.place(relx=.5,rely=.52,anchor='center')
 values(cards,[len(set(tuple(r[:2]) for r in rows)),sum(r[11] for r in rows),sum(r[7] for r in rows),sum(r[9]<0 for r in rows)])
 overdue=sum(1 for r in rows if r[7]+r[11]>0 and due.get(tuple(r[:3]),date.max)<date.today())
 msg='示例预览    30 票已发 600 件，剩余 400 件。本周超出 50 件。点「重新核对」返回。' if demo else ('尚未录入采购订单' if not rows else f'本周报货 {sum(r[8] for r in rows):,} 件     /     逾期未发完 {overdue} 行     /     可安排 = 采购 − 已发 − 已建未发')
 note.config(text=msg,fg=blue if demo else ink);filterrows()
def filterrows():
 grid.delete(*grid.get_children())
 if not cache:return
 rows,tr,due,demo=cache
 for j,r in enumerate(rows):
  d=due.get(tuple(r[:3]));late=d and d<date.today() and r[7]+r[11]>0
  if term.get().lower() not in ' '.join(r[:3]).lower() or only.get() and not(late or r[9]<0):continue
  grid.insert('','end',values=r[:4]+[sum(r[4:7]),r[11],r[7],r[8],r[10],d or '—'],tags=('bad' if r[9]<0 else 'due' if late else 'alt' if j%2 else '',))
def reloadpo():
 cache.clear();filterrows();note.config(text='请检查账本后重新核对')
 for c in cards:c.configure(text='—')
 display(loadbook(),current())
def export():
 reloadpo();rows,tr,due,demo=cache
 z=book();sheet(z,'余额',report+['周期截止'],[r+[due.get(tuple(r[:3]))] for r in rows]);sheet(z,'追溯',hist[:3]+['来源','数量'],tr)
 f=home/'余额核对.xlsx';z.save(f);os.startfile(f)
def split():
 reloadpo();rows=cache[0]
 if not any(r[8] for r in rows) or any(r[9]<0 for r in rows):raise ValueError('请先录入本周数据并处理超量')
 w=loadbook()
 for i,r in read(w['采购底账'],po):
  a=next(x for x in rows if tuple(x[:3])==key(r));w['采购底账'].cell(i,5).value=a[4]+a[5]
 f=home/'本次分票输入.xlsx';w.save(f);out=run(f,current(),'内部试算-'+datetime.now().strftime('%Y%m%d%H%M%S'));os.startfile(out['path'])
cache=[]
orders=buildpage('账本工具与试拆','这里编辑 Excel 工作副本，保存后须回到“采购校验”重新导入。')
cards=metrics(orders,['采购订单','已建未发 · 件','可再安排 · 件','超量明细 · 行'])
r=bar(orders,y=(16,10));action(r,'打开账本',lambda:os.startfile(ledger));action(r,'重新核对',reloadpo,True);action(r,'导出明细',export);action(r,'试拆分',split);action(r,'进入建货  →',lambda:go(1))
r=bar(orders,y=(4,3));term=query(r,filterrows);only=tk.BooleanVar();tk.Checkbutton(r,text='仅超量或逾期',variable=only,command=filterrows,bg=paper,fg=ink).pack(side='left',padx=10)
action(r,'扫描旧票',history);action(r,'查看示例',sample)
note=txt(bar(orders,y=(7,0)),'',10,ink)
grid=table(orders,['供应商','采购单','SKU','采购','已发','预占','可安排','待安排','核对结果','截止日期'],[78,105,142,65,65,65,75,75,111,106])
empty=tk.Frame(grid,bg=white)
txt(bar(empty,y=(6,12)),'从第一张采购单开始',15,ink,True)
for numstep,title,detail in [('01','录入订单','在采购底账填写供应商、采购单、SKU 和采购数量。'),('02','录入本周待安排数量','填箱数和每箱件数，保存账本后重新核对。'),('03','建货后登记','在货件总览中登记 FBA 货件号，锁定已安排数量。')]:
 r=bar(empty,y=7);txt(r,numstep,10,blue,True);txt(r,title,10,ink,True,pad=12);txt(r,detail,10,muted)
r=bar(empty,y=14);action(r,'填写第一张采购单',lambda:os.startfile(ledger),True);action(r,'用示例体验',sample)

def steps(a,x):
 return ['后台建件','CSV 体积核对','裁剪箱贴','询价比价','下单与预填','交付工厂资料']+(['提前报关并登记 RN','确认付款'] if a=='伊家乐' else [])+['提货实测确认']+([] if a=='伊家乐' else ['正式报关并登记 RN'])+(['按正式报关清关'] if x=='正式报关' else ['确认发货版清关已交付' if x=='发货数据' else '确定清关依据'])
def lookup():
 ids=jobs.selection()
 if not ids:raise ValueError('请先在列表选中一票')
 b,n=matches[ids[0]];data=current()
 if b not in data:refresh();raise ValueError('记录已改变，请重新选择')
 return data,b,n,data[b]
def refresh():
 data=current();jobs.delete(*jobs.get_children());matches.clear();nums=[0]*4
 for b,v in reversed(list(data.items())):
  if v.get('cancelled') or not(v.get('reserved') or v['sent']):continue
  for n,a in v['tasks'].items():
   i,c,rn,x=v['progress'].get(n,[1,'','','待定']);ls=steps(a,x)
   when=v.get('week','未分周')
   if period.get()!='全部周次' and period.get()!=when:continue
   nums[0]+=1;nums[1]+=int(not v['sent']);nums[2]+=int(v['sent']);nums[3]+=int(a=='伊家乐' and not rn)
   if search.get().lower() not in ' '.join([b,n,a,c,rn]).lower():continue
   if pendingonly.get() and i>=len(ls) and v['sent']:continue
   uid=jobs.insert('','end',values=[n,a,ls[i] if i<len(ls) else '完成','实发' if v['sent'] else '已建未发',c or '—',rn or '—',x,when],tags=('due' if a=='伊家乐' and not rn else 'alt' if len(matches)%2 else '',))
   matches[uid]=(b,n)
 period['values']=['全部周次']+sorted(set(v.get('week','未分周') for v in data.values()),reverse=True)
 values(jobcards,nums);hint.configure(text='选中货件后可确认实发或更新进度。双击查看分配的采购单。' if matches else '暂无匹配货件。建件后点「登记已建未发」，选择运营发货数据。')
def commit():
 data,b,n,v=lookup()
 if not v.get('reserved'):raise ValueError('本票已登记实发')
 i,c,rn,x=v['progress'].get(n,[1,'','','待定'])
 if v['tasks'][n]=='伊家乐' and (not rn or i<8):raise ValueError('伊家乐请先确认提前报关、RN 和付款，在跟进中完成付款步骤。')
 validate(cleanbook(),data)
 if mb.askyesno('确认实发',f'{b} 已发出 {sum(r[3] for r in v["qty"])} 件？预占将转为实发。'):
  v.update(sent=True,reserved=False,shipped=datetime.now().isoformat());storedata(data);refresh()
def release():
 data,b,n,v=lookup()
 if not v.get('reserved'):raise ValueError('仅可取消未实发的预占')
 if mb.askyesno('取消货件',b+' 确认已取消？保留历史记录，已开 RN 不会撤销。'):
  v.update(cancelled=True,reserved=False);storedata(data);refresh()
def edit(e=None):
 data,b,n,v=lookup();a=v['tasks'][n];i,c,rn,x=v['progress'].get(n,[1,'','','待定'])
 win=tk.Toplevel(window);win.title('货件跟进');win.configure(bg=paper,padx=20,pady=16);win.grab_set()
 txt(bar(win),a+'   /   '+n,14,ink,True)
 txt(bar(win,y=10),'当前步骤    '+(steps(a,x)[i] if i<len(steps(a,x)) else '已完成'),11,blue)
 inputs=[]
 for title,val,opts in [('货代',c,[]),('RN',rn,[]),('清关依据',x,['待定','发货数据','正式报关']),('归属周',v.get('week',week),[])]:
  row=bar(win,y=4);txt(row,title).configure(width=12)
  u=ttk.Combobox(row,values=opts,state='readonly' if opts else 'normal',width=28);u.set(val);u.pack(side='left');inputs.append(u)
 t=tk.Text(win,width=52,height=6,relief='flat',padx=8,pady=6);t.pack(pady=10)
 for r in v['qty']:t.insert('end',f'{r[1]}   {r[2]}    {r[3]} 件\n')
 t.config(state='disabled')
 def change(d):
  c,num,x,w=[u.get().strip() for u in inputs];num=num.upper();ls=steps(a,x);j=max(0,min(len(ls),i+d))
  if not re.fullmatch(r'\d{4}-W\d{2}',w):raise ValueError('周次请填 '+week+' 这样的格式')
  date.fromisocalendar(int(w[:4]),int(w[-2:]),1)
  if num and (not re.fullmatch('RN[0-9]+',num) or any(p[2]==num for k,z in data.items() if k!=b for p in z['progress'].values())):raise ValueError('RN 格式错误或已关联其他货件')
  if v.get('issued') and num!=v['issued']:raise ValueError('不得更改已开具的 RN')
  if j>4 and not c or j>(6 if a=='伊家乐' else 7) and not num or j==len(ls) and x=='待定':raise ValueError('请补齐货代、RN 或清关依据')
  if a=='伊家乐' and i==7 and d==1 and not mb.askyesno('付款确认','已核对伊家乐本票付款完成？',parent=win):return
  v['progress'][n]=[j,c,num,x];v['week']=w;storedata(data);win.destroy();refresh()
 p=bar(win);action(p,'退一步',lambda:change(-1));action(p,'保存',lambda:change(0));action(p,'完成当前步骤',lambda:change(1),True)
def jump():
 data,b,n,v=lookup();a=v['tasks'][n];i=v['progress'].get(n,[1])[0]
 dest=([1,3,4,5,7,2]+([-3,None,9,9] if a=='伊家乐' else [9,9,9]))
 if i>=len(dest) or dest[i] is None:edit();return
 go(dest[i])
 if dest[i]==-3:rod.fill(n,v)
week=datetime.now().strftime('%G-W%V');matches={}
board=buildpage('货件总览','按周查看各厂货件，跟进报关、付款和实发。浅黄色标记待补 RN 的伊家乐货件。')
jobcards=metrics(board,['货件总数','已建未发','已实发','伊家乐待补 RN'])
r=bar(board,y=(15,10));action(r,'登记已建未发',lambda:register(True),True);action(r,'补录已实发',lambda:register(False));action(r,'按厂汇总',merge)
period=ttk.Combobox(r,state='readonly',width=12);period.set('全部周次');period.pack(side='right',ipady=4);period.bind('<<ComboboxSelected>>',lambda e:refresh())
r=bar(board);search=query(r,refresh);pendingonly=tk.BooleanVar();tk.Checkbutton(r,text='只看未完成',variable=pendingonly,command=refresh,bg=paper,fg=ink).pack(side='left',padx=10)
hint=txt(bar(board,y=(8,0)),'',9,muted)
jobs=table(board,['货件','供应商','下一步','状态','货代','RN','清关依据','周次'],[148,82,173,90,84,96,103,102]);jobs.bind('<Double-1>',edit)
r=bar(board,y=(12,0));action(r,'更新进度',edit,True);action(r,'进入对应页面',jump);action(r,'确认实发',commit);action(r,'解除预占',release);action(r,'打开文件夹',lambda:os.startfile(lookup()[3]['path']))
def rod_totals(f):
 from decimal import Decimal as D
 z=xl.load_workbook(f,read_only=True,data_only=True)
 s=z['发货数据'] if '发货数据' in z.sheetnames else z.worksheets[0]
 head=list(next(s.values));fields=['箱数','总净重','总毛重','总发货数','体积/cbm','总货值(￥)']
 sums=[D(0)]*6
 if '总净重' not in head and '总净重(kg)' in head:head[head.index('总净重(kg)')]='总净重'
 if not set(fields)<=set(head):raise ValueError('请选择运营发货数据，缺列 '+str(set(fields)-set(head)))
 for i,row in enumerate(s.iter_rows(min_row=2,values_only=True),2):
  vals=[row[head.index(h)] for h in fields]
  if 'SKU' in head and str(row[head.index('SKU')]).strip() in ('合计','汇总','总计'):continue
  if all(v is None for v in vals):continue
  for j,v in enumerate(vals):
   try:n=D(str(v))
   except Exception:raise ValueError(f'第{i}行 {fields[j]} 缺数据，请先用 Excel 重算并保存')
   if not n.is_finite() or n<=0 or (j in (0,3) and n!=int(n)):raise ValueError(f'第{i}行 {fields[j]} 异常')
   sums[j]+=n
 if not 0<sums[1]<sums[2]:raise ValueError('请检查净重和毛重')
 return sums
def rod_write(dest,rn,values,totals):
 z=xl.load_workbook(Path(sys.executable).parent/'伊家乐报关模板.xlsx');s=z.active
 for a,v in zip('C4 D4 E4 G4 H4 I4'.split(),totals):s[a]=float(v)
 rate=values['K4']
 for a,v in values.items():
  if a!='K4':s[a]=v
 s['A2']=rn;s['F7']=rn+' 报关单号：'+rn;s['J4']='=I4*1.08';s['K4']='=J4/'+rate
 z.save(dest)
 s=xl.load_workbook(dest,data_only=False).active
 if s['A2'].value!=rn or s['B4'].value!='铁制窗帘杆' or any(abs(float(s[k].value)-float(v))>1e-7 for k,v in zip('C4 D4 E4 G4 H4 I4'.split(),totals)):raise ValueError('输出校验未通过')
def rodpage():
 import workflow_ui as wf,re,tempfile
 from decimal import Decimal
 frame=buildpage('伊家乐提前报关','交付工厂资料后，按发货数据开具正式报关表。付款后发货，清关按货代要求另行办理。')
 file=tk.StringVar();summary=tk.StringVar(value='尚未选择文件    ·    仅适用铁制窗帘杆，境内货源地为山东烟台');preview=[]
 def choose(path=None):
  f=path or fd.askopenfilename(filetypes=[('发货数据','*.xlsx')])
  if not f:return
  file.set('');summary.set('');check.set(False);v=rod_totals(f);preview[:]=v;file.set(f)
  summary.set(Path(f).name+'\n'+'     '.join(str(float(x))+u for x,u in zip(v,[' 箱',' kg 净重',' kg 毛重',' 件',' m³',' 元'])))
  ids=re.findall('FBA[A-Z0-9]{7,}',Path(f).stem.upper())
  if len(ids)==1:entries['id'].delete(0,'end');entries['id'].insert(0,ids[0])
 top=bar(frame,white,y=(0,14));action(bar(top,x=15,y=(12,4)),'选择本票发货数据',choose,True)
 tk.Label(top,textvariable=summary,justify='left',fg=muted,bg=white,anchor='w',height=2).pack(fill='x',padx=15,pady=(0,10))
 area=bar(frame);parts=[]
 for j,name in enumerate(['货件信息','报关与费用']):
  area.columnconfigure(j,weight=1,uniform='a')
  section=tk.Frame(area,bg=white,padx=16,pady=12);section.grid(row=0,column=j,sticky='nsew',padx=(0,12) if j==0 else 0)
  txt(bar(section,y=(0,8)),name,12,ink,True);parts.append(section)
 base=home;statefile=base/'报关合同号记录.json';entries={}
 for i,(k,t) in enumerate([('id','FBA 货件号'),('B16','货代'),('B13','目的仓及地址'),('B14','目的国'),('B15','运输方式'),('K4','报关汇率'),('rn','自动编号'),('A7','货代费（可空）'),('H9','车牌（可空）')]):
  row=bar(parts[int(i>=5)],y=5);txt(row,t,10,muted).config(width=13)
  e=ttk.Entry(row,width=18);e.pack(side='left',fill='x',expand=True,ipady=4);entries[k]=e
  if k=='rn':e.configure(state='readonly')
 txt(bar(parts[1],y=7),'申报人民币金额 = 货值 × 1.08',10,blue)
 txt(bar(frame,y=(14,6)),'RN 自动连续编号。请核对汇率。确认后生成正式文件并占用编号。',10,muted)
 check=tk.BooleanVar();tk.Checkbutton(frame,text='工厂资料已交付，已核对货件、金额和编号，本票尚未开具 RN',variable=check,bg=paper,fg=ink).pack(anchor='w')
 def fill(tid,v):
  for k,e in entries.items():
   if k!='rn':e.delete(0,'end')
  check.set(False);file.set('');summary.set('请选择当前货件发货数据');preview.clear()
  if Path(v.get('source','')).is_file():choose(v['source'])
  entries['id'].delete(0,'end');entries['id'].insert(0,tid);entries['B16'].insert(0,v['progress'].get(tid,[0,''])[1])
  refreshnumber()
 def refreshnumber():
  e=entries['rn'];e.configure(state='normal');e.delete(0,'end');e.insert(0,'RN'+str(next_auto(statefile)));e.configure(state='readonly')
 frame.number=refreshnumber
 frame.fill=fill
 def issue():
  v={k:e.get().strip() for k,e in entries.items()}
  if not file.get() or not check.get() or any(not x or x.startswith('=') for k,x in v.items() if k not in ('A7','H9')):raise ValueError('请选文件、填齐必填项并确认')
  tid=v.pop('id').upper();n=int(v.pop('rn')[2:]);rn='RN'+str(n)
  if not re.fullmatch('FBA[A-Z0-9]{7,}',tid) or n<=0 or not re.fullmatch(r'[0-9]+(?:\.[0-9]+)?',v['K4']) or Decimal(v['K4'])<=0:raise ValueError('核对 FBA 编号、RN 和汇率')
  if v['A7']:v['A7']=num(v['A7'],False)
  if v['H9'].startswith('='):raise ValueError('车牌号无效')
  if v['B15']=='卡航':v['B15']='公路'
  totals=rod_totals(file.get())
  if totals!=preview:raise ValueError('源文件已变化，请重新选择并核对')
  if tid:
   data=current();rec=data.get(tid)
   if not rec or not rec.get('reserved'):raise ValueError('请先在货件总览登记伊家乐已建未发货件。')
   if any(p[2]==rn for z in data.values() for p in z['progress'].values()):raise ValueError('RN 已关联货件')
   validate(cleanbook(),data)
   expected=defaultdict(int);actual=defaultdict(int)
   for row in rec['qty']:expected[row[2]]+=row[3]
   for _,(sku,q) in read(xl.load_workbook(file.get(),data_only=True)['发货数据'],['SKU','总发货数']):
    if sku and sku not in ('合计','汇总','总计'):actual[sku]+=num(q)
   if actual!=expected:raise ValueError('逐项 SKU 数量与登记不一致')
   ids=re.findall('FBA[A-Z0-9]{7,}',Path(file.get()).stem.upper())
   if ids and tid not in ids:raise ValueError('文件名货件号不匹配')
   if rec and (rec['tasks'].get(tid)!='伊家乐' or sum(x[3] for x in rec['qty'])!=int(totals[3]) or rec['progress'].get(tid,[0,'',''])[2]):raise ValueError('货件供应商、数量不匹配或已有 RN，请核对跟进记录')
  out=home/'伊家乐正式报关';out.mkdir(exist_ok=True);base.mkdir(parents=True,exist_ok=True)
  dest=out/f'{rn}-{tid}-{int(totals[0])}箱-报关资料-伊家乐.xlsx'
  if not mb.askyesno('确认正式开单',f'{tid}  {rn}\n{totals[3]}件，{totals[0]}箱，货值{totals[5]}元。确认生成并占用编号？'):return
  lock=base/'.contract.lock'
  with lock.open('x'):pass
  try:
   if n!=next_auto(statefile):refreshnumber();raise ValueError('其他货件已更新编号，已自动刷新，请重新确认。')
   if list(out.glob('*-'+tid+'-*')) or list(out.glob(rn+'-*')):raise ValueError('已存在本票或同号文件，请查原件')
   with tempfile.TemporaryDirectory(dir=out) as d:
    tmp=Path(d)/dest.name;rod_write(tmp,rn,v,totals);tmp.rename(dest)
   wf.engine.dec.write_state(statefile,n+1)
   refreshnumber();check.set(False)
   if db.exists():
    data=current()
    if tid in data and data[tid]['tasks'].get(tid)=='伊家乐':
     r=data[tid];p=r['progress'].setdefault(tid,[0,'','','待定']);p[0]=max(p[0],7);p[1:3]=[v['B16'],rn];r['issued']=rn;storedata(data)
  finally:lock.unlink(missing_ok=True)
  mb.showinfo('已生成并登记 '+rn,str(dest));os.startfile(out)
 action(bar(frame,y=10),'生成正式报关资料并记录 RN',issue,True)
 return frame

import workflow_ui as wf
def next_auto(path):
 path=Path(path)
 n=int((Path(sys.executable).parent/'rn-start.txt').read_text().strip())
 if path.exists():
  raw=json.loads(path.read_text('utf-8-sig'))['next_contract']
  if not str(raw).isdigit():raise ValueError('编号台账损坏，已停止开单。')
  n=max(n,int(raw))
 for rec in dataread().values():
  for p in rec['progress'].values():
   if re.fullmatch(r'RN\d+',p[2]):n=max(n,int(p[2][2:])+1)
 for f in home.rglob('RN*.xlsx'):
  match=re.match(r'RN(\d{5,})[-_ ]',f.name)
  if match and '报关' in f.name:n=max(n,int(match[1])+1)
 return n
wf.HOME=home
wf.engine.dec.next_contract=next_auto
rod=rodpage()
def kids(x):return list(x.winfo_children())
def allchildren(x):
 for k in kids(x):
  yield k
  yield from allchildren(k)
def theme():
 skin();st=ttk.Style()
 for key,col in [('Clean',white),('Quiet','#EFF3FB'),('Strong',blue)]:
  st.configure(key+'.TButton',font=('Microsoft YaHei UI',10,'bold' if key=='Strong' else 'normal'),borderwidth=0,relief='flat',padding=(12,6),background=col,foreground=white if key=='Strong' else ink)
  st.map(key+'.TButton',background=[('disabled','#EFF1F6'),('active','#2846B2' if key=='Strong' else '#DFE8FF')],foreground=[('disabled','#919BB0')])
 st.configure('Clean.TFrame',background=white)
 st.configure('Clean.TLabelframe',background=white,borderwidth=1,relief='solid',bordercolor=line)
 st.configure('Clean.TLabelframe.Label',font=('Microsoft YaHei UI',11,'bold'),background=white,foreground=ink)
 for typ in ('TCheckbutton','TRadiobutton'):
  st.configure('Clean.'+typ,background=white,foreground=ink,font=('Microsoft YaHei UI',10))
 st.map('Clean.TCombobox',fieldbackground=[('readonly','#F4F7FE')],foreground=[('readonly',ink)])
 st.layout('Wizard.TNotebook.Tab',[])
 st.configure('Wizard.TNotebook',background=white,tabmargins=0,borderwidth=0)
def clean(x):
 for c in allchildren(x):
  typ=c.winfo_class()
  try:
   if typ=='TCombobox':c.configure(style='Clean.TCombobox')
   if typ in ('TFrame','TLabelframe','TCheckbutton','TRadiobutton'):c.configure(style='Clean.'+typ)
   if typ in ('Frame','Canvas'):c.configure(bg=white,highlightthickness=0)
   if typ in ('Label','TLabel','Button','TButton','TCheckbutton','TLabelframe'):
    t=str(c.cget('text'));short=re.sub(r'^第[①②③④⑤⑥⑦]步\s*','',t)
    if short!=t:c.configure(text=short)
    if typ in ('Label','TLabel'):
     strong=t.startswith('第') and len(t)<44
     c.configure(background=white,foreground=ink if strong else muted,font=('Microsoft YaHei UI',10,'bold' if strong else 'normal'))
    primary=any(z in t for z in ('生成','裁剪','开始核对','核对两份','生成工厂','下一步','确认导出','下一步','最终排序')) and '下载' not in t
    if typ=='TButton':c.configure(style='Strong.TButton' if primary else 'Quiet.TButton')
    if typ=='Button':c.configure(bg=blue if primary else '#EFF3FB',fg=white if primary else ink,relief='flat',bd=0,pady=6)
   if typ in ('Text','Listbox'):c.configure(bg='#F8FAFE',fg=ink,highlightthickness=1,highlightbackground=line,relief='flat',bd=0,selectbackground=blue)
   if typ=='Treeview':c.configure(style='Desk.Treeview')
  except tk.TclError:pass
def wizard(app):
 nb=next(c for c in kids(app) if isinstance(c,ttk.Notebook))
 for c in kids(app):
  if c!=nb:c.pack_forget()
 nb.pack_forget();nb.configure(style='Wizard.TNotebook',height=360)
 app.configure(bg=paper,padx=0,pady=0)
 top=bar(app,paper,y=(0,10));tabs=[];panes=[nb.nametowidget(t) for t in nb.tabs()]
 transport=next(x for x in panes if any('下载工厂表' in str(c.cget('text')) for c in allchildren(x) if isinstance(c,ttk.Button)))
 panes.remove(transport);panes.insert(0,transport)
 def choose(j):
  nb.select(panes[j]);sync()
 def sync(*args):
  for j,b in enumerate(tabs):
   on=str(panes[j])==nb.select()
   b.configure(bg=blue if on else white,fg=white if on else ink)
 for j,t in enumerate(['运输方式','站点预检','排除问题 SKU','拆票导出']):
  top.columnconfigure(j,weight=1,uniform='stage')
  b=tk.Button(top,text=f'0{j+1}    {t}',command=lambda j=j:choose(j),cursor='hand2',font=('Microsoft YaHei UI',11,'bold'),relief='flat',bd=0,pady=11)
  b.grid(row=0,column=j,sticky='ew',padx=(0,8 if j!=3 else 0));tabs.append(b)
 viewport=tk.Frame(app,bg=white);viewport.pack(fill='both',expand=True)
 nb.place(in_=viewport,x=0,y=0,relwidth=1,relheight=1);nb.lift()
 def align(event=None):
  if not nb.winfo_exists():return
  pane=nb.nametowidget(nb.select());x=pane.winfo_x();y=pane.winfo_y()
  if x>0 or y>0:nb.place_configure(x=-x-1,y=-y-1,width=x+3,height=y+3)
 viewport.bind('<Configure>',lambda e:nb.after_idle(align),add='+');nb.after_idle(align)
 for j,p in enumerate(panes):
  p.configure(padding=(22,14))
  src=list(p.pack_slaves())
  for c in src:c.pack_forget()
  p.columnconfigure(1,weight=1)
  def row(c,r,col=0,span=1,sticky='w',py=5):
   c.grid(row=r,column=col,columnspan=span,sticky=sticky,pady=py,padx=(0,12))
  def pair(label,field,r,name):
   label.configure(text=name,foreground=ink,font=('Microsoft YaHei UI',10,'bold'));row(label,r);row(field,r,1,2,'ew')
  labs=[c for c in src if isinstance(c,ttk.Label)]
  fields=[c for c in src if any(isinstance(y,ttk.Entry) for y in kids(c))]
  btns=[c for c in src if isinstance(c,ttk.Button)]
  checks=[c for c in src if isinstance(c,ttk.Checkbutton)]
  description=['选择工厂明细。全部走海运时可留空运营表。','选择待预检站点，生成模板后去亚马逊后台试导入。','导入问题名单或粘贴报错内容。没有问题时勾选确认。','按站点和运输方式拆票，单票不超过 20 m³。'][j]
  title=tk.Label(p,text=description,bg=white,fg=ink,font=('Microsoft YaHei UI',11,'bold'));row(title,0,0,3,py=9)
  def actions(r,widgets):
   holder=tk.Frame(p,bg=white);row(holder,r,0,3,py=10)
   for b in widgets:b.pack(in_=holder,side='left',padx=(0,10));b.lift()
  if j==0:
   pair(labs[1],fields[0],1,'工厂发货表');pair(labs[2],fields[1],2,'运营表（可选）')
   row(labs[3],3,1,2)
   extras=next(c for c in src if any(isinstance(y,ttk.Button) for y in kids(c)))
   row(extras,4,1,2)
   for b in kids(extras):b.pack_forget();b.configure(text='下载工厂模板' if '工厂' in b.cget('text') else '下载运营模板');b.pack(side='left',padx=(0,10))
   btns[-1].configure(text='进入站点预检  →');actions(5,btns)
  if j==1:
   pair(labs[1],fields[0],1,'工厂确认表');actions(2,checks);actions(3,btns)
  if j==2:
   pair(labs[1],fields[0],1,'建货源表');actions(2,[btns[0],labs[2]])
   textfield=next(c for c in src if isinstance(c,tk.Text));textfield.configure(height=4);row(textfield,3,0,3,'ew')
   actions(4,[next(c for c in src if isinstance(c,ttk.Combobox))]+checks);actions(5,btns[1:])
  if j==3:
   for n,t in enumerate(['店铺确认表','运营发货模板','EU 导入模板','UK 导入模板']):pair(labs[n+1],fields[n],n+1,t)
   actions(5,btns)
  for c in src:
   if isinstance(c,ttk.Frame) and any(isinstance(x,ttk.Label) for x in kids(c)) and c not in fields:
    row(c,7,0,3,'ew');kids(c)[0].pack_forget()
 nb.bind('<<NotebookTabChanged>>',sync,add='+');nb.bind('<<NotebookTabChanged>>',lambda e:nb.after_idle(align),add='+');choose(0);app.stages=panes
def decorate(i):
 theme()
 page=ctx['pages'][i];page.config(bg=white)
 hdr=ctx['header'];hdr.config(bg=paper,height=90)
 ctx['heading'].config(text=buttons[i].cget('text'),bg=paper,fg=ink,font=('Microsoft YaHei UI',18,'bold'))
 ctx['description'].config(bg=paper,fg=muted,font=('Microsoft YaHei UI',10))
 ctx['eyebrow'].pack_forget()
 for c in kids(hdr):
  if isinstance(c,tk.Frame):
   c.configure(bg=paper)
   if i!=1:c.pack_forget()

 ctx['batch_status'].configure(bg=paper,fg=blue)
 for c in kids(hdr):
  if isinstance(c,tk.Frame):
   c.pack_forget();c.place_forget()
   if i==1:
    c.place(relx=1,x=-12,y=13,anchor='ne')
    for child in allchildren(c):
     if isinstance(child,ttk.Button):child.configure(style='Strong.TButton')
 ctx['heading'].pack_forget();ctx['description'].pack_forget()
 ctx['heading'].place(x=6,y=8);ctx['description'].place(x=6,y=52)
 for c in [shell,ctx['content'],ctx['body']]:c.configure(bg=paper)
 if getattr(page,'styled',False):return
 clean(page)
 if i==1:wizard(kids(page)[0])
 if i==3:page.configure(padx=18,pady=10)
 if i in (7,8,9):
  for child in allchildren(page):
   if isinstance(child,ttk.Entry) and child.winfo_manager()=='grid':child.grid_configure(pady=4)
 if i==6:
  wrapper=kids(page)[0];mid=kids(wrapper)[1]
  jumpbar=tk.Frame(wrapper,bg=white);jumpbar.pack(before=mid,fill='x',padx=16,pady=(8,0))
  action(jumpbar,'窗帘杆比价   →',lambda:go(-4),True);txt(jumpbar,'使用最终排序表，对比货代自提与快递寄仓。',10,muted)
  for c in allchildren(mid):
   if isinstance(c,tk.Listbox):c.configure(height=5)
   if isinstance(c,ttk.Button) and '窗帘杆比价' in c.cget('text'):c.grid_remove()
   if isinstance(c,ttk.Button) and c.winfo_manager()=='grid' and '排序' in c.cget('text'):c.configure(text=c.cget('text').split('\n')[0]);c.grid_configure(pady=2)
 if i==7:
  for c in kids(kids(page)[0]):
   if any(isinstance(k,tk.Label) and '下单发票助手' in k.cget('text') for k in kids(c)):c.pack_forget()
 if i in (8,9):
  box=kids(kids(page)[0])[0]
  for c in kids(box):
   if isinstance(c,ttk.Label) and '选择货代地区' in str(c.cget('text')):c.pack_forget()
 page.styled=True
compare=buildpage('窗帘杆比价','从最终排序表选择窗帘杆货件，比较含自提总价与寄仓后总价。窗帘货件保留原排序。')
toolsrow=bar(compare,y=(0,12))
def opencompare(path=None):
 path=path or fd.askopenfilename(title='选择第六步生成的最终排序表',filetypes=[('最终排序表','*.xlsx')])
 if not path:return
 compare_env['cc'].load_final(Path(path))
 go(-4)
 for c in kids(comparebody):c.destroy()
 source.configure(text=Path(path).name)
 compare_env['show'](comparebody,path)
 clean(comparebody)
action(toolsrow,'选择最终排序表',opencompare,True);action(toolsrow,'从货代回表开始',lambda:go(6))
source=txt(toolsrow,'未选择文件',10,muted)
comparebody=tk.Frame(compare,bg=white,padx=16,pady=14);comparebody.pack(fill='both',expand=True)
def welcome():
 for c in kids(comparebody):c.destroy()
 source.configure(text='未选择文件')
 txt(bar(comparebody,y=(10,16)),'如何比较两种交货方式',14,ink,True)
 for a,b in [('01    选择货件','打开最终排序表，勾选本次需要比较的窗帘杆货件。'),('02    核对自提价','找到每票最低含自提总价，计算各渠道的寄仓费上限。'),('03    询问寄仓费','导出工厂询价表，回填真实快递费。免费填 0，不能寄填“不接”。'),('04    确认排名','按最终总价比较，导出包含窗帘和窗帘杆的排序表。')]:
  r=bar(comparebody,y=12);txt(r,a,11,blue,True).configure(width=19);txt(r,b,10,ink)
welcome()

compare_env={'finish':welcome};exec(COMPARE_SOURCE,compare_env)
compare_env['cc'].show=lambda parent,path:opencompare(path)
buttons={}
def go(i):
 for n,b in buttons.items():b.configure(bg='#EAF0FF' if n==i else white,fg=blue if n==i else '#40516A',font=('Microsoft YaHei UI',10,'bold' if n==i else 'normal'))
 for p in (orders,board,rod,shell,compare):p.pack_forget();p.place_forget()
 if i<0:
  {-1:board,-2:orders,-3:rod,-4:compare}[i].pack(fill='both',expand=True)
  if i==-2:
   try:reloadpo()
   except ValueError as err:note.configure(text=str(err),fg="#A23827")
  if i==-1:refresh()
  if i==-3:rod.number()
 else:
  shell.pack(fill='both',expand=True);ctx['show'](i);skin()
  ctx['heading'].configure(fg=ink,font=('Microsoft YaHei UI',16,'bold'));ctx['eyebrow'].configure(fg=blue)
  if i==1:ctx['description'].configure(text='正式导入已配 EU、UK。CA 只支持内部试拆。亚马逊建件后，请到货件总览登记预占。')
  if i==9:ctx['description'].configure(text='伊家乐已提前报关，本页只办理后续清关。其他供应商按实测确认数据报关。')
  decorate(i)
def caption(t):txt(bar(rail,x=19,y=(9,3)),t,9,'#8392AC',True)
def link(i,t):
 b=tk.Button(rail,text=t,bg=white,fg=ink,relief='flat',bd=0,anchor='w',padx=12,pady=3,activebackground='#EEF3FF',activeforeground=blue,command=lambda:go(i),cursor='hand2')
 b.pack(fill='x',padx=9,pady=1);buttons[i]=b
txt(bar(rail,x=18,y=(18,12)),'每周发货',16,ink,True)
for name,items in [('工作台',[(-2,'采购校验'),(-1,'货件总览')]),('建货与核对',[(1,'建货与拆票'),(3,'核对体积'),(4,'裁剪箱贴'),(2,'工厂发货表')]),('询价与下单',[(5,'生成询价资料'),(6,'比价与议价'),(-4,'窗帘杆比价'),(7,'下单发票')]),('报关与清关',[(8,'资料预填'),(-3,'伊家乐提前报关'),(9,'正式报关与清关')])]:
 caption(name)
 for i,t in items:link(i,t)

def register(reserve=False):
 import re
 if cleanbook()['采购底账'].max_row<=1:raise ValueError('请先在采购校验导入账本')
 files=fd.askopenfilenames(title='选择已建件数据' if reserve else '选已实发的运营发货数据，每票一份。不要与整批登记重复',filetypes=[('运营发货数据','*.xlsx')])
 if not files:return
 w=cleanbook()
 for r in list(w['本周明细'].iter_rows())[1:]:
  for c in r:c.value=None
 state=current()
 rows,_=calculate(w,state);balance={tuple(r[:3]):r[7] for r in rows}
 seen={r[3].upper() for i,r in read(w['历史实发'],hist)}
 lines=[];pending={}
 for path in files:
  f=Path(path);z=xl.load_workbook(f,read_only=True,data_only=True)
  if '发货数据' not in z.sheetnames:raise ValueError(f.name+' 缺发货数据页')
  ids=re.findall('FBA[A-Z0-9]{7,}',f.stem.upper())
  tid=sd.askstring('核实实际货件号',f.name+'\n请输入唯一的亚马逊 FBA 货件号',initialvalue=ids[0] if len(ids)==1 else '')
  if not tid:return
  tid=tid.strip().upper()
  if not re.fullmatch('FBA[A-Z0-9]{7,}',tid) or tid in seen or tid in state:raise ValueError(tid+' 编号无效或已登记')
  seen.add(tid);counts=defaultdict(int)
  for i,(sku,q) in read(z['发货数据'],['SKU','总发货数']):
   if sku in ('合计','汇总','总计'):continue
   if not sku and not q:continue
   if not sku or not q:raise ValueError(f.name+' 第%d行缺SKU或数量，请在Excel重算保存后再试'%i)
   counts[sku]+=num(q)
  if not counts:raise ValueError('没有明细')
  qty=[];vendor=None
  options=sorted(set(k[0] for k,v in balance.items() if v>0 and k[2] in counts))
  if len(options)>1:
   vendor=sd.askstring('匹配供应商',tid+' 选择本票供应商 '+ ' / '.join(options))
   if vendor not in options:raise ValueError('未匹配供应商')
  for sku,q in counts.items():
   opts=[k for k,v in balance.items() if k[2]==sku and v>0 and (not vendor or vendor==k[0])]
   if not opts:raise ValueError(sku+' 未找到可用采购余额')
   while q:
    if len(opts)==1:k=opts[0]
    else:
     i=sd.askinteger('选择采购单',sku+' 待分配 '+str(q)+' 件\n'+'\n'.join(f'{j+1}. {k[0]} {k[1]} 剩{balance[k]}' for j,k in enumerate(opts)),minvalue=1,maxvalue=len(opts))
     if not i:return
     k=opts[i-1]
    vendor=k[0];n=min(q,balance[k]);balance[k]-=n;q-=n
    qty.append(list(k)+[n]);lines.append(f'{tid}  {vendor}  {k[1]}  {sku}  发{n}  余{balance[k]}')
    opts=[x for x in opts if x[0]==vendor and balance[x]>0]
    if q and not opts:raise ValueError(sku+' 超剩余 '+str(q)+' 件，未入账')
  if vendor=='伊家乐' and not reserve:raise ValueError('伊家乐请先登记已建未发，核对 RN 和付款后再确认实发。')
  pending[tid]=dict(week=week,source=str(f),sent=not reserve,reserved=reserve,path=str(f.parent),tasks={tid:vendor},progress={tid:[1,'','','待定']},qty=qty)
 win=tk.Toplevel(window);win.title('预占采购数量' if reserve else '逐票实发核对');win.geometry('850x480');win.grab_set()
 tk.Label(win,text='请确认未通过期初、历史表或整批登记计入以下数量。同一批货只能选一种登记方式。').pack(pady=10)
 t=tk.Text(win,height=18);t.pack(fill='both',expand=True);t.insert('end','\n'.join(lines));t.config(state='disabled')
 def accept():
  if not mb.askyesno('确认扣减','已建件但未发货，确认预占？' if reserve else '确认这些货件已实发，且未在其他批次登记？',parent=win):return
  for r in state.values():
   if not r['sent'] and not r.get('reserved'):r['obsolete']=True
  state.update(pending)
  validate(cleanbook(),state);storedata(state);win.destroy();period.set('全部周次');search.set('');go(-1)
 ttk.Button(win,text='登记已建件未发货' if reserve else '确认实际发出并扣减余额',command=accept).pack(pady=12)

# A native child surface for the document forms. Only attach to the launching FlowShip process.
import ctypes as C,traceback
from ctypes import wintypes as W
u=C.windll.user32
parent=int(os.environ['FLOW_PARENT'])
owner=W.DWORD()
u.GetWindowThreadProcessId(parent,C.byref(owner))
if owner.value!=os.getppid():raise RuntimeError('Host window mismatch')
window.overrideredirect(True)
window.minsize(1,1)
window.geometry('1000x650+0+0')
window.update_idletasks()
hwnd=u.GetParent(window.winfo_id())
def attach():
 u.SetWindowLongW(hwnd,-16,C.c_int32((u.GetWindowLongW(hwnd,-16)&~0x80cf0000)|0x40000000).value)
 u.SetParent(hwnd,parent)
 if u.GetParent(hwnd)!=parent:raise RuntimeError('无法嵌入工作区')
 window.deiconify()
 u.ShowWindow(hwnd,0)
attach()
last=None
def tick():
 global last
 if not u.IsWindow(parent) or (channel/'close').exists():
  window.destroy();return
 try:
  payload=(channel/'page').read_text('utf8')
  if payload!=last:
   route,x,y,width,height=map(int,payload.split(','))
   previous=last.split(',')[0] if last else None
   if route==0:u.ShowWindow(hwnd,0)
   else:
    if str(route)!=previous:
     go(route)
     window.update_idletasks()
    window.geometry(f'{width}x{height}+{x}+{y}');window.update_idletasks()
    u.SetWindowPos(hwnd,0,x,y,width,height,0x0050)
    u.ShowWindow(hwnd,4)
    window.after(40,lambda:resize_again(payload))
   last=payload
   (channel/'ready').write_text(payload,encoding='utf8')
 except FileNotFoundError:pass
 except Exception:
  (channel/'error').write_text(traceback.format_exc(),encoding='utf8')
  window.destroy();return
 window.after(100,tick)
def resize_again(payload):
 if last!=payload:return
 route,x,y,width,height=map(int,payload.split(','))
 u.SetWindowPos(hwnd,0,x,y,width,height,0x0050)
 u.SetWindowPos(window.winfo_id(),0,0,0,width,height,0x0050)
 target={-1:board,-2:orders,-3:rod,-4:compare}.get(route,shell)
 if target.winfo_manager()=='pack':
  target.pack_forget()
 target.place(x=0,y=0,width=width,height=height)
 window.update_idletasks()
tick()
