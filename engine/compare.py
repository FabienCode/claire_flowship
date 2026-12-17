import tkinter as tk, os, hashlib
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
from datetime import datetime
import openpyxl as xl
from openpyxl.styles import PatternFill,Font
import curtain_compare as cc
from decimal import Decimal

HEAD=['货件','货代及渠道','处理','筛选原因','基础总额','自提费','最低含自提','寄仓费上限','最低值','使用方式','自提状态','原表行']
def limit_of(rows):
    return max((r['limit'] for r in rows if r['limit'] is not None),default=None)

def amount_of(s):
    value=Decimal(s.strip())
    if not value.is_finite() or value<0 or cc.money(value)!=value:raise ValueError
    return value

def estimate_ui(area,state):
    for widget in area.winfo_children():widget.destroy()
    numeric=state.get('numeric',False)
    def switch():
        state['draft']={k:(v.get(),b.get()) for k,(v,b,_) in state['choices'].items()}
        state['minimum']=state['threshold'].get()
        state['numeric']=not numeric
        estimate_ui(area,state)
    top=ttk.Frame(area);top.pack(fill='x')
    ttk.Button(top,text='切换到上限判断' if numeric else '可选：按金额估算',command=switch).pack(side='right')
    main=ttk.Frame(area);main.pack(fill='both',expand=True)
    if numeric:
        numeric_ui(main,state)
        return
    ttk.Label(top,text='判断工厂寄仓费能否低于上限。相等时不能节省，默认跳过。').pack(side='left')
    state['threshold']=tk.StringVar(area,'0')
    canvas=tk.Canvas(main,highlightthickness=0)
    scrollbar=ttk.Scrollbar(main,command=canvas.yview)
    scrollbar.pack(side='right',fill='y')
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(fill='both',expand=True)
    panel=ttk.Frame(canvas)
    item=canvas.create_window(0,0,anchor='nw',window=panel)
    canvas.bind('<Configure>',lambda e:canvas.itemconfigure(item,width=e.width))
    panel.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
    panel.columnconfigure(2,weight=1)
    entries=state['choices']={}
    flags=state.setdefault('flags',{})
    count=ttk.Label(top);count.pack(side='right',padx=10)
    def refresh():
        for v,b,l in entries.values():
            l.configure(text='询价' if b.get() else '跳过',foreground='#007556' if b.get() else '#a24b26')
        count.configure(text=f'已选 {sum(b.get() for _,b,_ in entries.values())} / {len(entries)} 条')
    for j,h in enumerate(['询价','货件 / 货代','仓库地址','重量 kg','上限（元）','预计寄仓费','处理']):
        ttk.Label(panel,text=h).grid(row=0,column=j,sticky='w',padx=4,pady=6)
    for n,(k,rs) in enumerate(state['pool'].items(),1):
        code,vendor,addr=k
        _,_,dest,_,weight,_=rs[0]['shipment_key']
        cap=limit_of(rs)
        saved=state.get('draft',{}).get(k,('',True))
        value=tk.StringVar(area,saved[0])
        keep=tk.BooleanVar(area,saved[1])
        ttk.Checkbutton(panel,variable=keep,command=refresh).grid(row=n,column=0)
        for j,v in enumerate([f'{code} / {dest}'+chr(10)+vendor,addr,weight,cap if cap is not None else '无基准'],1):
            ttk.Label(panel,text=str(v),wraplength=210 if j==2 else 115).grid(row=n,column=j,sticky='w',padx=4,pady=8)
        options=['不确定','低于上限','达到或超过上限'] if cap is not None else ['不确定']
        combo=ttk.Combobox(panel,state='readonly',values=options,width=15)
        combo.set(flags.get(k,'不确定') if cap is not None else '不确定')
        combo.grid(row=n,column=5,padx=5)
        def change(event,k=k,b=keep):
            flags[k]=event.widget.get()
            b.set(flags[k]!='达到或超过上限')
            refresh()
        combo.bind('<<ComboboxSelected>>',change)
        label=ttk.Label(panel,width=5);label.grid(row=n,column=6)
        entries[k]=(value,keep,label)
    refresh()

def numeric_ui(area,state):
    for widget in area.winfo_children():widget.destroy()
    controls=ttk.Frame(area);controls.pack(fill='x',pady=5)
    ttk.Label(controls,text='最低值得节省（元）').pack(side='left')
    threshold=tk.StringVar(area,state.get('minimum','0'))
    state['threshold']=threshold
    ttk.Entry(controls,width=8,textvariable=threshold).pack(side='left')
    count=ttk.Label(controls)
    count.pack(side='right')
    canvas=tk.Canvas(area,highlightthickness=0)
    sb=ttk.Scrollbar(area,command=canvas.yview)
    sb.pack(side='right',fill='y')
    canvas.pack(fill='both',expand=True)
    canvas.config(yscrollcommand=sb.set)
    panel=ttk.Frame(canvas)
    item=canvas.create_window(0,0,anchor='nw',window=panel)
    panel.columnconfigure(3,weight=1)
    canvas.bind('<Configure>',lambda e:canvas.itemconfigure(item,width=max(760,e.width)))
    panel.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
    entries=state['choices']={}
    for j,h in enumerate(['询价','货件 / 仓码','货代','仓库地址','重量 kg','上限 元','预估 元','预计节省 / 建议']):
        ttk.Label(panel,text=h).grid(row=0,column=j,sticky='w',padx=4,pady=5)
    def refresh(changed=None):
        try:t=amount_of(threshold.get())
        except Exception:t=None
        for k,(value,keep,label) in entries.items():
            cap=limit_of(state['pool'][k])
            try:
                est=amount_of(value.get()) if value.get().strip() else None
                if t is None:raise ValueError
                if cap is None or est is None:msg,color,auto='保留询价','#42556a',True
                else:
                    diff=cap-est
                    auto=diff>t
                    msg=f'{diff:.2f} · '+('继续' if auto else '建议跳过' if diff>0 else '无优势')
                    color='#007556' if auto else '#946000' if diff>0 else '#ac382d'
            except Exception:msg,color,auto='请核对金额','#ac382d',True
            label.config(text=msg,foreground=color)
            if changed==k or changed=='all':keep.set(auto)
        count.config(text=f'已选 {sum(v[1].get() for v in entries.values())} / {len(entries)} 条')
    for n,(k,rs) in enumerate(state['pool'].items(),1):
        code,vendor,addr=k
        _,_,dest,_,weight,_=rs[0]['shipment_key']
        cap=limit_of(rs)
        saved=state.get('draft',{}).get(k,('',True))
        value=tk.StringVar(area,saved[0]);keep=tk.BooleanVar(area,saved[1])
        ttk.Checkbutton(panel,variable=keep,command=refresh).grid(row=n,column=0)
        for j,v in enumerate([f'{code} / {dest}',vendor,addr,weight,cap if cap is not None else '无基准'],1):
            ttk.Label(panel,text=str(v),wraplength=205 if j==3 else 95).grid(row=n,column=j,sticky='w',padx=4,pady=7)
        e=ttk.Entry(panel,textvariable=value,width=9)
        e.grid(row=n,column=6,padx=4)
        label=ttk.Label(panel,width=21);label.grid(row=n,column=7,sticky='w')
        entries[k]=(value,keep,label)
        value.trace_add('write',lambda *_,k=k:refresh(k))
    threshold.trace_add('write',lambda *_:refresh('all'))
    ttk.Button(controls,text='按建议重选',command=lambda:refresh('all')).pack(side='left',padx=8)
    refresh()

def select_estimates(state):
    try:t=amount_of(state['threshold'].get())
    except Exception:raise ValueError('最低值得节省金额须为非负数，最多两位小数。')
    chosen={};draft={};notes=[]
    for k,(value,keep,label) in state['choices'].items():
        rs=state['pool'][k]
        try:est=amount_of(value.get()) if state.get('numeric') and value.get().strip() else None
        except Exception:raise ValueError(f'{k[0]} · {k[1]} 请填非负金额或留空。')
        cap=limit_of(rs)
        draft[k]=(value.get(),keep.get())
        if keep.get():chosen[k]=rs
        notes.append([k[0],k[1],k[2],cap,est,cap-est if cap!=None and est!=None else None,t,'询价' if keep.get() else '跳过'])
    for c,rows in state['selected'].items():
        if not any(r['pickup'] is not None for r in rows) and not any(k[0]==c for k in chosen):
            raise ValueError(f'{c} 没有自提报价，请至少保留一家寄仓询价。')
    state.update(draft=draft,minimum=str(t),notes=notes,asks=chosen,expected=make_rows(chosen,state['tag']))
    for k,rs in state['pool'].items():
        for r in rs:
            r.update(skipped=k not in chosen,courier=None)
            r['judgment']='按金额估算' if state.get('numeric') else state['flags'].get(k,'不确定')
            row=next(a for a in state['audit'] if a[11]==r['source_row'])
            row[2:4]=[r['screen'],r['reason']] if k in chosen else ['放弃询价','预估筛选未勾选，保留可用自提']
            row[3]='判断：'+r['judgment']+'；'+('继续寄仓询价' if k in chosen else '跳过寄仓询价')
    for r in state['audit']:
        if len(r)>12:del r[12:]
        info=next((n for n in notes if any(x['source_row']==r[11] for x in state['pool'][tuple(n[:3])])),None)
        r.extend(info[4:7] if info else [None]*3)


EXTRA=["预估寄仓费","预计节省","最低值得节省"]
def plan(groups,settings=None):
    asks={}
    audit=[]
    for code,rows in groups.items():
        floor,hard=(settings or {}).get(code,(Decimal(0),False))
        totals=[r['base']+r['pickup'] for r in rows if r['pickup'] is not None]
        best=min(totals,default=None)
        for r in rows:
            limit=best-r['base'] if best is not None else None
            ask=limit is None or limit>(floor if hard else 0)
            if limit is None:reason='无已知自提总额，全部询价'
            elif limit<0:reason=f'基础价已高出最低自提总额 {-limit:.2f} 元'
            elif limit==0:reason='免费寄仓也只能持平'
            elif not ask:reason=f'确认下限 {floor:.2f} 元 ≥ 上限 {limit:.2f} 元'
            elif floor>=limit:reason='经验值不作淘汰依据，保留询价'
            else:reason=f'寄仓费低于 {limit:.2f} 元可胜出'
            status=('优先询价' if floor and limit is not None and floor<limit else '询价') if ask else ('仅比自提' if r['pickup'] is not None else '系统排除寄仓')
            r.update(ask=ask,reason=reason,limit=limit,screen=status,floor=floor,hard=hard)
            key=(code,r['vendor'],r['address'] or '')
            if ask: asks.setdefault(key,[]).append(r)
            audit.append([code,r['name'],status,reason,r['base'],r['pickup'],best,limit,floor,'确认下限' if hard else '经验参考',r['pickup_status'],r['source_row']])
    asks=dict(sorted(asks.items(),key=lambda pair:all(r['screen']!='优先询价' for r in pair[1])))
    return asks,audit

def brief(r):
    pickup,fee,limit=r['pickup'],r['courier'],r['limit']
    def money(x):return format(x,'.2f').rstrip('0').rstrip('.')
    unavailable='不提供自提' if r['pickup_status']=='不提供自提' else '自提未报价'
    if not r['ask']:
        if limit<=0:
            why='基础价已超过最低自提价' if limit<0 else '基础价等于最低自提价'
            return why+('，无需询问寄仓费。' if pickup is not None else '，且'+unavailable+'，不参与排名。')
        if pickup is not None and pickup==limit:
            return f'自提费{money(pickup)}元，'+('低于' if pickup<r['floor'] else '等于')+f"寄仓最低费{money(r['floor'])}元，选自提。"
        return '寄仓最低费已达到或超过上限，'+('保留自提。' if pickup is not None else unavailable+'，不参与排名。')
    if r.get('skipped'):
        why='预计寄仓费达到或超过上限，放弃寄仓' if r.get('judgment')=='达到或超过上限' else '未勾选寄仓询价'
        return why+('，保留自提。' if pickup is not None else '，'+unavailable+'，不参与排名。')
    if fee is None:return '工厂不接寄仓，'+('保留自提。' if pickup is not None else unavailable+'，不参与排名。')
    if pickup is None:return unavailable+'，按实际寄仓费计算。'
    if pickup==fee:return '自提和寄仓费用相同。'
    return ('自提比寄仓' if pickup<fee else '寄仓比自提')+f'节省{money(abs(pickup-fee))}元。'

def glossary(sheet,detail):
    from openpyxl.styles import Alignment
    sheet.column_dimensions['AT'].width=66
    detail.column_dimensions['Q'].width=66
    for tab,col in [(sheet,46),(detail,17)]:
        for n in range(2,tab.max_row+1):
            cell=tab.cell(n,col)
            if cell.value and not tab.row_dimensions[n].hidden:
                cell.alignment=Alignment(wrap_text=True,vertical='center')
                tab.row_dimensions[n].height=max(tab.row_dimensions[n].height or 0,23 if len(str(cell.value))<=30 else 39)
    start=sheet.max_row+2
    for n,(label,desc) in enumerate([('基础价','不含自提费、寄仓费的总金额。'),('最低自提价','各货代基础价加上各自的自提费后，最低的总金额。自提未报价的不参与比较。'),('寄仓费上限','寄仓费低于这个金额，才比最低自提价更划算。')],start):
        sheet.merge_cells(start_row=n,start_column=43,end_row=n,end_column=45)
        for j,v in [(43,label),(46,desc)]:
            c=sheet.cell(n,j,v)
            c.font=Font(name='微软雅黑',size=10,bold=j==43,color='FFFFFF' if j==43 else '163C50')
            c.fill=PatternFill('solid',fgColor='23556B' if j==43 else 'EBF4F7')
            c.alignment=Alignment(horizontal='center' if j==43 else 'left',vertical='center',wrap_text=True,indent=int(j==46))
        sheet.row_dimensions[n].height=38 if n==start+1 else 25

def explain(file,source,groups,audit):
    book=xl.load_workbook(file)
    sheet=book['货件报价']
    original=xl.load_workbook(source,data_only=True)['货件报价']
    detail=book.create_sheet('窗帘杆比价明细')
    detail.append(HEAD+EXTRA+['寄仓回价','最终处理'])
    lookup={}
    for code,rows in groups.items():
        for r in rows:
            idx=r['source_row']
            def key(s,n):
                return (code,)+tuple(s.cell(n,j).value for j in (12,14,15,16,41))
            result=brief(r)
            lookup.setdefault(key(original,idx),[]).append((r,result))
            detail.append(next(a for a in audit if a[11]==idx)+[r['courier'],result])
    for sheetcol,h in enumerate(['基础总额','寄仓费上限','工厂最低值','窗帘杆比价说明'],43):
        sheet.cell(1,sheetcol,h)
        sheet.column_dimensions[xl.utils.get_column_letter(sheetcol)].width=62 if sheetcol==46 else 17
    code=None
    for n in range(2,sheet.max_row+1):
        code=sheet.cell(n,1).value or code
        if code not in groups or sheet.row_dimensions[n].hidden:continue
        matches=lookup.get(key(sheet,n),[])
        if not matches:continue
        status=sheet.cell(n,17)
        if len(matches)>1:
            sheet.cell(n,46,'同名渠道请按原表行查看窗帘杆比价明细')
            continue
        r,result=matches[0]
        if r['pickup'] is None and r['courier'] is None and sheet.cell(n,13).value is None:
            amount=sheet.cell(n,13)
            amount.value=f"≥ {r['base']:,.2f}（下限）"
            amount.font=Font(color='92560D',italic=True)
            sheet.cell(n,20).value='未核价'
            sheet.cell(n,20).number_format='General'
        if '待核价' in str(status.value):status.value=status.value.replace('待核价',result)
        elif r.get('skipped'):status.value=str(status.value)+'；放弃寄仓询价'
        elif not r['ask']:status.value=str(status.value)+'；仅比自提（'+r['reason']+'）'
        for j,v in enumerate([r['base'],r['limit'],r['floor'],result],43):sheet.cell(n,j,v)
    sheet.column_dimensions['Q'].width=66
    sheet.column_dimensions['M'].width=24
    sheet.column_dimensions['AT'].width=103
    detail.column_dimensions['Q'].width=103
    detail.freeze_panes='C2'
    detail.auto_filter.ref=detail.dimensions
    for j,width in enumerate([14,42,17,52,15,12,17,16,13,15,16,12,17,17,18,14,62],1):
        detail.column_dimensions[xl.utils.get_column_letter(j)].width=width
    for h in list(detail[1])+list(sheet[1][42:46]):
        h.fill=PatternFill('solid',fgColor='174565')
        h.font=Font(color='FFFFFF',bold=True)
    glossary(sheet,detail)
    book.save(file)

def savebook(file,headers,rows):
    book=xl.Workbook()
    s=book.active
    s.title='寄仓询价' if len(headers)==10 else '内部筛选'
    s.append(headers)
    for row in rows:s.append(row)
    s.freeze_panes='B2'
    s.auto_filter.ref=s.dimensions
    for col in s.columns:
        h=col[0]
        s.column_dimensions[h.column_letter].width=min(75,max(16,max(len(str(c.value or ''))*1.8+4 for c in col)))
        h.fill=PatternFill('solid',fgColor='174565')
        h.font=Font(color='FFFFFF',bold=True)
        if h.column==10 and len(headers)==10:
            for cell in col[1:]:cell.fill=PatternFill('solid',fgColor='FFF0BA')
    book.save(file)

def make_rows(asks,tag):
    result={}
    for i,((code,vendor,address),rs) in enumerate(asks.items(),1):
        date,_,dest,boxes,kg,cbm=rs[0]['shipment_key']
        result[tag+'-'+str(i)]=[code,date,dest,boxes,kg,cbm,vendor,address]
    return result

def readback(file,expected,asks):
    s=xl.load_workbook(file,data_only=True).active
    values={}
    for line,row in enumerate(s.iter_rows(min_row=2,max_col=10,values_only=True),2):
        if not any(v is not None for v in row):continue
        k,*fields,fee=row
        if k not in expected or k in values or [str(v or '') for v in fields]!=[str(v or '') for v in expected[k]]:
            raise ValueError(f'第 {line} 行编号重复或货件、仓库信息不匹配。请用本批表格，只填写黄色列。')
        if str(fee).strip() in ('不接','不寄','无法寄仓'):values[k]=None
        else:
            try:
                d=Decimal(str(fee))
                if not d.is_finite() or d<0:raise ValueError
                values[k]=cc.money(d)
            except Exception:raise ValueError(f'第 {line} 行 {fields[0]} · {fields[-2]} 请填写非负金额或“不接”。')
    if expected.keys()!=values.keys():raise ValueError('缺少询价行，请恢复原表后再导入。')
    for k,rs in zip(expected,asks.values()):
        for r in rs:r['courier']=values[k]

def rank(groups):
    wins={}
    for code,rows in groups.items():
        opts=[]
        for r in rows:
            for i,fee in enumerate((r['pickup'],r['courier'])):
                if fee is not None:opts.append((r['base']+fee,i,r['source_row'],r))
        if not opts:raise ValueError(code+' 没有可用交货方案，请先补报价。')
        total,i,origin,r=min(opts)
        wins[code]=(r['name'],cc.MODES[i],total,r['address'],origin)
    return wins

old_show=cc.show
def show(parent,path):
    path=Path(path)
    try:
        digest=hashlib.sha256(path.read_bytes()).hexdigest()
        groups=cc.load_final(path)
    except Exception as e:return messagebox.showerror('无法读取',str(e),parent=parent)
    w=ttk.Frame(parent)
    w.pack(fill='both',expand=True)
    box=ttk.Frame(w,padding=16);box.pack(fill='both',expand=True)
    bar=ttk.Combobox(box,state='readonly',font=('Microsoft YaHei',12),values=['① 选窗帘杆货件','② 核对自提与筛选结果','③ 判断寄仓费与导出','④ 填写或导入寄仓费','⑤ 确认并导出排名','⑥ 完成'])
    bar.pack(fill='x')
    steps=ttk.Label(box);steps.pack(anchor='w',pady=8)
    hint=ttk.Label(box,wraplength=730);hint.pack(anchor='w',pady=5)
    footer=ttk.Frame(box);footer.pack(side='bottom',fill='x',pady=8)
    area=ttk.Frame(box);area.pack(fill='both',expand=True)
    state={'i':0}
    limits={c:(tk.StringVar(w,'0'),tk.BooleanVar(w,False)) for c in groups}
    def open_file(f):os.startfile(str(f))
    def draw(i):
        state['i']=i;bar.current(i)
        for a in [area,footer]:
            for widget in a.winfo_children():widget.destroy()
        steps.config(text='     '.join(('✓ ' if j<i else '▶ ' if j==i else '')+t for j,t in enumerate(['选择货件','核对筛选','生成询价','回填费用','确认排名','完成'])))
        hint.config(text=['选中窗帘杆货件，可多选。其余货件保留第⑥步排序。','每票以最低含自提总额为基准。寄仓费低于上限才会更便宜。无自提基准时全部询价。','不确定时保留询价。可手动改选，仅勾选项发给工厂。下一步再填实际寄仓费。','直接填写寄仓费，或从 Excel 粘贴一列。免费填 0，不能寄填“不接”。也可导入回表。','以下为已确认费用中的最低方案。未报价自提不计入，请核实后再确认。','已生成新文件，原报价表保留。'][i])
        def btn(t,fn):ttk.Button(footer,text=t,command=fn).pack(side='left',padx=4)
        if i in (1,2,4):btn('上一步',lambda:draw(2 if i==4 and not state['asks'] else i-1))
        if i==0:
            ttk.Label(area,text='工厂寄仓最低值（元/票）默认 0。未勾选只作参考，勾选后排除无法更便宜的寄仓方案。').pack(anchor='w')
            pane=ttk.Frame(area);pane.pack(side='right',fill='y')
            cv=tk.Canvas(pane,width=320,highlightthickness=0)
            sb=ttk.Scrollbar(pane,command=cv.yview);sb.pack(side='right',fill='y')
            cv.configure(yscrollcommand=sb.set);cv.pack(side='left',fill='y')
            table=ttk.Frame(cv);cv.create_window(0,0,window=table,anchor='nw')
            table.bind('<Configure>',lambda e:cv.configure(scrollregion=cv.bbox('all')))
            for n,(c,(amount,hard)) in enumerate(limits.items()):
                ttk.Label(table,text=c,wraplength=100).grid(row=n,column=0,padx=6,pady=6)
                ttk.Entry(table,textvariable=amount,width=9).grid(row=n,column=1)
                ttk.Checkbutton(table,text='确认下限',variable=hard).grid(row=n,column=2,padx=6)
            lb=tk.Listbox(area,selectmode='multiple',exportselection=False,font=('Microsoft YaHei',11))
            lb.pack(fill='both',expand=True);state['lb']=lb
            for code,rs in groups.items():
                if not rs:continue
                d,_,dest,n,kg,v=rs[0]['shipment_key']
                lb.insert('end',f'{code}     {dest}     {n} 箱     {kg} kg     {v} m³')
            state['codes']=[c for c in groups if groups[c]]
            for n,c in enumerate(state['codes']):
                if c in state.get('selected',{}):lb.selection_set(n)
            btn('全选',lambda:lb.selection_set(0,'end'))
            btn('合并寄仓与手动调整',lambda:(w.destroy(),old_show(parent,path)))
        elif i==5:
            ttk.Label(area,text=str(state['out']),wraplength=680).pack(pady=35)
            btn('打开最终排序',lambda:open_file(state['out']))
        else:
            if i==1:
                headers=HEAD;rows=[r[:12] for r in state['audit']]
                hint.config(text=f"共 {len(rows)} 条有效报价，需询价 {len(state['asks'])} 个货件与仓库组合。左滑或右滑查看全部费用。")
            elif i==4:headers=['货件','货代及渠道','交货方式','总金额','寄仓地址'];rows=[[c,*v[:3],v[3] if v[1]==cc.MODES[1] else ''] for c,v in state['wins'].items()]
            else:headers=['货件','日期','目的地','箱数','公斤','方数','货代','仓库地址'];rows=state['expected'].values()
            tree=ttk.Treeview(area,columns=headers,show='headings')
            for h in headers:
                tree.heading(h,text=h);tree.column(h,width=330 if '地址' in h else 190 if h in ('货代及渠道','处理') else 100)
            if i==1:
                tree.column('处理',width=105)
                tree.column('筛选原因',width=335)
            if i==4:btn('查看筛选原因',lambda:open_file(state['auditfile']))
            for row in rows:tree.insert('','end',values=['—' if x is None else str(x) for x in row])
            for axis,side,fill in [('x','bottom','x'),('y','right','y')]:
                sb=ttk.Scrollbar(area,orient='horizontal' if axis=='x' else 'vertical',command=getattr(tree,axis+'view'));sb.pack(side=side,fill=fill);tree.configure(**{axis+'scrollcommand':sb.set})
            tree.pack(fill='both',expand=True)
        if i==2:estimate_ui(area,state)
        action=ttk.Button(footer,text=['下一步 · 自动筛选','下一步 · 核对仓库','生成表格','确认回价并计算','确认并导出','关闭'][i],command=advance)
        action.pack(side='right');action.focus_set()
        if i==3:
            tree.destroy()
            for child in area.winfo_children():child.destroy()
            btn('调整预估',lambda:draw(2))
            btn('打开工厂表',lambda:open_file(state['factory']))
            btn('打开内部表',lambda:open_file(state['auditfile']))
            btn('导入 Excel',lambda:advance(True))
            btn('重新选择货件',lambda:draw(0))
            canvas=tk.Canvas(area,highlightthickness=0)
            scroll=ttk.Scrollbar(area,command=canvas.yview)
            scroll.pack(side='right',fill='y');canvas.pack(fill='both',expand=True)
            canvas.configure(yscrollcommand=scroll.set)
            panel=ttk.Frame(canvas)
            item=canvas.create_window(0,0,anchor='nw',window=panel)
            canvas.bind('<Configure>',lambda e:canvas.itemconfigure(item,width=e.width))
            panel.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
            panel.columnconfigure(2,weight=1)
            inputs=state['inputs']=[]
            def paste(event,n):
                try:lines=w.clipboard_get().splitlines()
                except tk.TclError:return 'break'
                if len(lines)<2:return
                if n+len(lines)>len(inputs) or any(chr(9) in x for x in lines):
                    messagebox.showerror('请检查粘贴范围','请复制一列，行数不能超过剩余货件行数。',parent=w);return 'break'
                for field,v in zip(inputs[n:],lines):field.set(v.strip())
                return 'break'
            for j,h in enumerate(['货件 / 目的地','货代','仓库地址','上限（元）','实际寄仓费（元）']):
                ttk.Label(panel,text=h).grid(row=0,column=j,sticky='w',padx=8,pady=6)
            for n,(key,row) in enumerate(state['expected'].items()):
                for j,v in enumerate([row[0]+' / '+row[2],row[6],row[7],limit_of(list(state["asks"].values())[n]) if limit_of(list(state["asks"].values())[n]) is not None else "无基准"]):
                    ttk.Label(panel,text=v,wraplength=335).grid(row=n+1,column=j,sticky='w',padx=8,pady=7)
                field=ttk.Combobox(panel,width=14,values=['不接','0'])
                field.grid(row=n+1,column=4,padx=8,pady=6)
                field.set(state.get('answers',{}).get(key,''))
                field.bind('<<Paste>>',lambda e,n=n:paste(e,n))
                field.bind('<Return>',lambda e,n=n:inputs[n+1].focus_set() if n+1<len(inputs) else advance())
                field.bind('<FocusIn>',lambda e:reveal(e.widget))
                inputs.append(field)
            def reveal(field):
                y=field.winfo_y()
                if y<canvas.canvasy(0) or y+field.winfo_height()>canvas.canvasy(canvas.winfo_height()):
                    canvas.yview_moveto(max(0,y-35)/max(1,panel.winfo_height()))
            if inputs:inputs[0].focus_set()
    def advance(importing=False):
        i=state['i']
        try:
            if i==0:
                selected={state['codes'][j]:[dict(r) for r in groups[state['codes'][j]]] for j in state['lb'].curselection()}
                if not selected:raise ValueError('请至少选择一票窗帘杆货件。')
                settings={}
                for c in selected:
                    amount,hard=limits[c]
                    try:
                        value=Decimal(amount.get().strip())
                        if not value.is_finite() or value<0 or cc.money(value)!=value:raise ValueError
                    except Exception:raise ValueError(f'{c} 的寄仓最低值请填非负金额，最多两位小数。')
                    settings[c]=(value,hard.get())
                asks,audit=plan(selected,settings)
                tag=datetime.now().strftime('%Y%m%d-%H%M%S-%f')
                state.update(flags={},draft={},numeric=False,pool=asks,selected=selected,asks=asks,audit=audit,tag=tag,expected=make_rows(asks,tag))
            if i==2:
                state['tag']=datetime.now().strftime('%Y%m%d-%H%M%S-%f')
                select_estimates(state)
                if any(not k[2] for k in state['asks']):
                    raise ValueError('有货代缺少仓库地址，请返回第一步用原版手动比价核对地址。')
                folder=path.parent/('窗帘杆比价_'+state['tag'])
                folder.mkdir(exist_ok=True)
                state.update(folder=folder,factory=folder/'工厂寄仓询价.xlsx',auditfile=folder/'内部筛选_请勿外发.xlsx')
                savebook(state['auditfile'],HEAD+EXTRA,state['audit'])
                if not state['asks']:
                    state['wins']=rank(state['selected']);return draw(4)
                savebook(state['factory'],['询价编号','货件','提货日期','目的地','箱数','重量kg','体积m³','货代','仓库地址','寄仓费（元）或不接'],[[k,*v,None] for k,v in state['expected'].items()])
            if i==3:
                if state['asks']:
                    if importing:
                        f=filedialog.askopenfilename(parent=w,initialdir=state['folder'],initialfile=state['factory'].name,filetypes=[('Excel','*.xlsx')])
                        if not f:return
                        readback(f,state['expected'],state['asks'])
                    else:
                        for field,rs in zip(state['inputs'],state['asks'].values()):
                            v=field.get().strip()
                            try:
                                fee=None if v in ('不接','不寄','无法寄仓') else Decimal(v)
                                if fee is not None and (not fee.is_finite() or fee<0 or fee!=cc.money(fee)):raise ValueError
                            except Exception:
                                field.focus_set()
                                raise ValueError(str(rs[0]['shipment_key'][1])+' · '+rs[0]['vendor']+' 请填非负金额，最多两位小数，或填“不接”。')
                            for r in rs:r['courier']=fee
                    state['answers']={k:('不接' if rs[0]['courier'] is None else str(rs[0]['courier'])) for k,rs in zip(state['expected'],state['asks'].values())}
                    savebook(state['folder']/('寄仓回价_'+datetime.now().strftime('%H%M%S%f')+'.xlsx'),['询价编号','货件','提货日期','目的地','箱数','重量kg','体积m³','货代','仓库地址','寄仓费（元）或不接'],[[k,*v,state['answers'][k]] for k,v in state['expected'].items()])
                state['wins']=rank(state['selected'])
            if i==4:
                if hashlib.sha256(path.read_bytes()).hexdigest()!=digest:raise ValueError('原表已变化，请重新打开第⑦步。')
                state['out']=state['folder']/('货件报价_窗帘和窗帘杆最终排序_'+state['tag']+'.xlsx')
                cc.export_ranking(state['out'],path,state['selected'],state['wins'])
                explain(state['out'],path,state['selected'],state['audit'])
            if i==5:return finish()
            draw(i+1)
        except Exception as e:messagebox.showerror('请核对后继续',str(e),parent=w)
    def jump(event):
        j=bar.current();i=state['i'];bar.current(i)
        if j<i and i<5 and (j!=3 or (i==4 and state['asks'])):
            if i>=3 and j==2:state['answers']={}
            draw(j)
        elif j==i+1:advance()
    bar.bind('<<ComboboxSelected>>',jump)
    draw(0)
