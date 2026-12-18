# SPDX-License-Identifier: AGPL-3.0-or-later
import tkinter as tk
from tkinter import ttk, filedialog as fd, messagebox as mb, simpledialog
import sys, os, hashlib, re, traceback, math
from pathlib import Path
from collections import Counter
import pymupdf as pdf

mm=72/25.4
modes=['身份证合页','营业执照','合同合并','拆分 / 提取','无损压缩','扫描去白边','批量水印','图像校验','图片转 PDF','导出 PNG','旋转页面','添加页码','PDF 加密','解除密码','文件指纹']
tips=[
'一份双页或两份单页。单页双面请分别框选。可交换正反面。','每页自动去白边，按横竖方向居中排到 A4。','按左侧文件顺序合并。可上移、下移调整顺序。','用 1-3,5 选择页面，支持 5-1 倒序。也可以逐页拆分。','无损清理重复资源及冗余结构。若无法缩小则保留原始字节。','按页检测白边，保留缓冲区。可在原稿上拖框修正。','为所有页面叠加斜向文字。先在预览中确认位置及透明度。','按顺序选择原件和成品，比较 PDF 内嵌图像的原始数据。','按左侧顺序将图片排入 A4，每张一页。','按所选分辨率导出每页图片，文件名包含页码。','顺时针旋转选定页。范围留空表示全部。','在底部居中添加当前页和总页数。请检查是否覆盖正文。','使用 AES-256 设置打开密码。请自行妥善保存密码。','仅处理能正常打开的文件。需要输入原密码。','生成 SHA-256 清单，便于核对传输前后的文件。']
def need(ok,msg):
    if not ok: raise ValueError(msg)
def pages(s,n):
    if not s.strip(): return list(range(n))
    ids=[]
    for piece in s.replace('，',',').replace(' ','').split(','):
        need(re.fullmatch(r'\d+(-\d+)?',piece),'页码示例为 1-3,5')
        a,*b=map(int,piece.split('-'))
        b=b[0] if b else a
        need(1<=a<=n and 1<=b<=n,'页码超出范围')
        step=1 if a<=b else -1
        ids.extend(range(a-1,b-1+step,step))
    return ids
def fingerprints(doc,ids=None):
    c=Counter()
    for i in (range(len(doc)) if ids is None else ids):
        for im in doc[i].get_images():
            for ref in im[:2]:
                if ref: c[hashlib.sha256(doc.xref_stream_raw(ref)).digest()]+=1
    return c
def compare(a,b):
    if not a and not b: return '没有可比的独立图像流'
    if a==b: return f'图像流一致（{sum(a.values())} 项）'
    return f'图像流有差异，减少 {sum((a-b).values())} 项，新增 {sum((b-a).values())} 项'
def crop(p):
    r=p.rect
    z=850/max(r.width,r.height)
    pix=p.get_pixmap(matrix=pdf.Matrix(z,z),colorspace=pdf.csGRAY,alpha=False)
    w,h=pix.width,pix.height
    buf=pix.samples
    xs=[0]*w
    ys=[0]*h
    for y in range(2,h-2):
        for x,c in enumerate(buf[y*w+2:y*w+w-2],2):
            if c<246:
                xs[x]+=1
                ys[y]+=1
    X=[i for i,v in enumerate(xs) if v>=3]
    Y=[i for i,v in enumerate(ys) if v>=3]
    if len(X)<10 or len(Y)<10: return r
    pad=max(8,5*mm*z)
    return pdf.Rect((X[0]-pad)/z,(Y[0]-pad)/z,(X[-1]+pad+1)/z,(Y[-1]+pad+1)/z)&r
def place(out,items,factor,card):
    W,H=210*mm,297*mm
    if not card and items[0][2].width>items[0][2].height: W,H=H,W
    dst=out.new_page(width=W,height=H)
    slot=H/len(items)
    cap=min(min((W-20*mm)/r.width,(slot-20*mm)/r.height) for _,_,r in items)
    scale=min(factor/100,cap) if factor else cap
    for j,(doc,i,r) in enumerate(items):
        x,y=W/2,slot*(j+.5)
        a,b=r.width*scale/2,r.height*scale/2
        dst.show_pdf_page(pdf.Rect(x-a,y-b,x+a,y+b),doc,i,clip=r)
    return scale
def mark(p,text,alpha):
    need(text.strip() and len(text)<=80,'水印文字请输入 1 至 80 个字符')
    r=p.rect
    font=pdf.Font('china-s')
    size=min(r.height*.09,r.width*.78/max(1,font.text_length(text,fontsize=1)))
    center=pdf.Point(r.width/2,r.height/2)
    p.insert_text((center.x-font.text_length(text,fontsize=size)/2,center.y+size*.32),text,fontname='china-s',fontsize=size,color=(.35,.39,.46),fill_opacity=alpha,morph=(center,pdf.Matrix(25)))
def savefile(path,data):
    for n in range(10000):
        f=path if not n else path.with_name(path.stem+'_'+str(n)+path.suffix)
        try: stream=f.open('xb')
        except FileExistsError: continue
        try:
            with stream: stream.write(data)
        except Exception:
            f.unlink(missing_ok=True)
            raise
        return f
def button(parent,name,fn,accent=False,**pack):
    b=tk.Button(parent,text=name,command=fn,bg='#087c72' if accent else '#e4edf1',fg='white' if accent else '#18364a',activebackground='#b9e3d9',relief='flat',bd=0,padx=10,pady=6,cursor='hand2')
    b.pack(**pack)
    return b
class App:
    def __init__(self,w):
        self.w=w
        w.title('PaperPair   /   离线文档工作台')
        w.geometry(f'{min(1240,w.winfo_screenwidth()-30)}x{min(830,w.winfo_screenheight()-85)}')
        w.minsize(880,580)
        w.option_add('*Font',('Microsoft YaHei UI',10))
        w.configure(bg='white')
        self.files=[]
        self.boxes={}
        self.cache={}
        self.mode=0
        self.pos=0
        self.timer=None
        self.start=None
        self.opts={}
        nav=tk.Frame(w,bg='#152c40',width=168)
        nav.pack(side='left',fill='y')
        tk.Label(nav,text='PaperPair',font=('Segoe UI',18,'bold'),bg='#152c40',fg='white',pady=10).pack(fill='x')
        self.menu=tk.Listbox(nav,bg='#152c40',fg='#dcf0f6',bd=0,highlightthickness=0,selectbackground='#087c72',selectforeground='white',activestyle='none',width=17,exportselection=False)
        for i,n in enumerate(modes): self.menu.insert('end',f'  {i+1:02}    {n}')
        self.menu.pack(fill='both',expand=True,padx=6)
        self.menu.bind('<<ListboxSelect>>',lambda e:self.change(self.menu.curselection()[0]) if self.menu.curselection() else None)
        self.menu.bind('<Configure>',lambda e:self.menu.config(font=('Microsoft YaHei UI',-max(13,min(18,e.height//28)))))
        tk.Label(nav,text='本机处理   ·   无需联网',bg='#152c40',fg='#9cdcd1',pady=12).pack()
        main=tk.Frame(w,bg='white')
        main.pack(fill='both',expand=True,padx=18,pady=12)
        self.title=tk.Label(main,bg='white',fg='#12354b',font=('Microsoft YaHei UI',17,'bold'))
        self.title.pack(anchor='w')
        self.tip=tk.Label(main,bg='white',fg='#426073')
        self.tip.pack(anchor='w',pady=(2,10))
        bar=tk.Frame(main,bg='white')
        bar.pack(fill='x')
        for name,fn in [('添加文件',self.add),('上移',lambda:self.move(-1)),('下移',lambda:self.move(1)),('移除',self.remove),('清空',self.clear)]:
            button(bar,name,fn,side='left',padx=(0,4))
        self.go=button(bar,'导出',self.export,True,side='right')
        self.l=tk.Listbox(main,height=3,bd=0,highlightthickness=1,highlightbackground='#d7e2e8',exportselection=False,selectbackground='#d1ede9',selectforeground='#12354b')
        self.l.pack(fill='x',pady=7)
        self.l.bind('<<ListboxSelect>>',self.pick)
        self.controls=tk.Frame(main,bg='white')
        self.controls.pack(fill='x',pady=2)
        self.note=tk.Label(main,bg='white',fg='#526878',anchor='w',justify='left',wraplength=700)
        self.note.pack(side='bottom',fill='x',pady=4)
        row=tk.Frame(main,bg='white')
        row.pack(side='bottom',fill='x',pady=5)
        button(row,'‹ 上一页',lambda:self.step(-1),side='left')
        self.counter=tk.Label(row,bg='white')
        self.counter.pack(side='left',padx=6)
        button(row,'下一页 ›',lambda:self.step(1),side='left')
        self.reset=button(row,'自动框选',lambda:self.setbox(None),side='right')
        self.full=button(row,'整页',lambda:self.setbox('full'),side='right',padx=5)
        self.cv=tk.Canvas(main,bg='#edf2f5',highlightthickness=0)
        self.cv.pack(fill='both',expand=True)
        self.cv.bind('<Configure>',self.schedule)
        self.cv.bind('<Button-1>',self.press)
        self.cv.bind('<B1-Motion>',self.drag)
        self.cv.bind('<ButtonRelease-1>',self.release)
        w.bind('<Control-o>',lambda e:self.add())
        self.change(0)
    def change(self,k):
        self.mode=k
        self.pos=0
        self.start=None
        self.menu.selection_clear(0,'end')
        self.menu.selection_set(k)
        self.title.config(text=modes[k])
        self.tip.config(text=tips[k])
        self.go.config(text={7:'开始校验',14:'导出清单'}.get(k,'导出文件'))
        for obj in self.controls.winfo_children(): obj.destroy()
        self.opts={}
        def field(label,default,values=None,width=14,secret=False):
            tk.Label(self.controls,text=label,bg='white').pack(side='left',padx=(0,5))
            v=tk.StringVar(value=default)
            self.opts[label]=v
            if values: obj=ttk.Combobox(self.controls,textvariable=v,values=values,state='readonly',width=width)
            else: obj=ttk.Entry(self.controls,textvariable=v,width=width,show='*' if secret else '')
            obj.pack(side='left',padx=(0,10),pady=4)
            v.trace_add('write',self.schedule)
        if k in (0,1,8):
            field('比例','150%' if k==0 else '适配',['适配','75%','100%','125%','150%','175%','200%'],8)
            if k==0: button(self.controls,'交换正反面',self.swap,side='left')
        if k in (3,10): field('页码范围','',width=20)
        if k==3: field('方式','提取为一份',['提取为一份','逐页拆分'])
        if k==6:
            field('文字','仅供本次业务办理使用',width=26)
            field('不透明度','20%',['10%','15%','20%','25%','35%','50%'],6)
        if k==9: field('分辨率','300',['150','200','300','400','600'],7)
        if k==10: field('顺时针','90',['90','180','270'],6)
        if k==12:
            field('新密码','',secret=True)
            field('确认密码','',secret=True)
        self.reverse=False
        self.schedule()
    def val(self,key): return self.opts[key].get()
    def swap(self):
        self.reverse=not self.reverse
        self.schedule()
    def load(self,path):
        path=Path(path)
        if self.mode==14:
            self.files.append((path,None))
            return
        d=pdf.open(str(path))
        if not d.is_pdf:
            d=pdf.open(stream=d.convert_to_pdf(),filetype='pdf')
        if d.needs_pass:
            password=simpledialog.askstring('打开文件',path.name+' 的打开密码',show='*',parent=self.w)
            need(password and d.authenticate(password),'密码不正确或已取消')
        need(len(d)>0,'文件没有可用页面')
        for p in d:
            if p.rotation: p.remove_rotation()
        self.files.append((path,d))
    def add(self):
        paths=fd.askopenfilenames(filetypes=[('所有文件','*.*')] if self.mode==14 else [('PDF 和图片','*.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff'),('PDF','*.pdf')])
        for path in paths:
            try: self.load(path)
            except Exception as e: mb.showerror('无法打开',str(e))
        self.refresh()
    def refresh(self):
        self.l.delete(0,'end')
        for path,d in self.files: self.l.insert('end','  '+path.name+(f'    ·    {len(d)} 页' if d else ''))
        self.pos=0
        self.reverse=False
        self.schedule()
    def move(self,n):
        if self.l.curselection():
            i=self.l.curselection()[0]
            if 0<=i+n<len(self.files):
                self.files.insert(i+n,self.files.pop(i))
                self.refresh()
                self.l.selection_set(i+n)
                self.l.see(i+n)
                self.pick(None)
    def remove(self):
        if self.l.curselection():
            _,d=self.files.pop(self.l.curselection()[0])
            if d: d.close()
            self.cache.clear()
            self.boxes.clear()
            self.refresh()
    def clear(self):
        for _,d in self.files:
            if d: d.close()
        self.files.clear()
        self.cache.clear()
        self.boxes.clear()
        self.refresh()
    def pick(self,e):
        if self.l.curselection():
            self.pos=sum(len(d) for _,d in self.files[:self.l.curselection()[0]] if d)
            self.schedule()
    def sequence(self):
        seq=[(d,i,0) for _,d in self.files if d for i in range(len(d))]
        if self.mode==0 and len(seq)==1: seq.append((seq[0][0],0,1))
        if self.mode==0 and self.reverse: seq.reverse()
        return seq
    def rect(self,item):
        d,i,j=item
        if item in self.boxes: return self.boxes[item]
        if self.mode==8: return d[i].rect
        if item not in self.cache: self.cache[item]=crop(d[i])
        return self.cache[item]
    def setbox(self,what):
        if self.mode not in (0,1,5,8) or not self.sequence(): return
        item=self.sequence()[self.pos]
        if what is None: self.boxes.pop(item,None)
        else: self.boxes[item]=item[0][item[1]].rect if what=='full' else what
        self.schedule()
    def step(self,n):
        self.pos=max(0,min(self.pos+n,len(self.sequence())-1))
        self.schedule()
    def schedule(self,*args):
        if self.timer: self.w.after_cancel(self.timer)
        self.timer=self.w.after(140,self.draw)
    def make(self,seq):
        k=self.mode
        out=pdf.open()
        info=''
        if k in (0,1,8):
            size=self.val('比例')
            factor=0 if size=='适配' else int(size[:-1])
            if k==0: need(len(seq)==2,'身份证合页需要两个页面或两个选区，请移除多余文件。')
            for group in ([seq] if k==0 else [[s] for s in seq]):
                used=place(out,[(d,i,self.rect(s)) for s in group for d,i,_ in [s]],factor,k==0)
                info=f'实际比例 {used:.1%}'+('（已限制到可打印区域）' if factor and used<factor/100-.001 else '')
        elif k==5:
            for s in seq:
                d,i,_=s
                r=self.rect(s)
                p=out.new_page(width=r.width,height=r.height)
                p.show_pdf_page(p.rect,d,i,clip=r)
        else:
            for d,i,_ in seq:
                out.insert_pdf(d,from_page=i,to_page=i)
                p=out[-1]
                if k==6: mark(p,self.val('文字'),int(self.val('不透明度')[:-1])/100)
                if k==10 and i in pages(self.val('页码范围'),len(d)): p.set_rotation(int(self.val('顺时针')))
                if k==11:
                    label=f'{i+1} / {len(d)}'
                    p.insert_text(((p.rect.width-pdf.get_text_length(label,fontsize=10))/2,p.rect.height-15),label,fontsize=10)
        return out,info
    def render(self,p,x,width,height,title):
        z=min((width-34)/p.rect.width,(height-54)/p.rect.height)
        img=p.get_pixmap(matrix=pdf.Matrix(z,z),alpha=False)
        photo=tk.PhotoImage(data=img.tobytes('ppm'),format='PPM')
        self.photos.append(photo)
        a=x+(width-img.width)/2
        b=(height-img.height+22)/2
        self.cv.create_text(x+width/2,16,text=title,fill='#32556a')
        self.cv.create_rectangle(a+2,b+2,a+img.width+2,b+img.height+2,fill='#d2dee5',outline='')
        self.cv.create_image(a,b,image=photo,anchor='nw')
        return a,b,z
    def draw(self):
        self.timer=None
        self.photos=[]
        self.cv.delete('all')
        self.origin=None
        self.start=None
        w,h=self.cv.winfo_width(),self.cv.winfo_height()
        if w<100 or h<70: return
        seq=self.sequence()
        k=self.mode
        editable=k in (0,1,5,8)
        for b in (self.full,self.reset): b.config(state='normal' if editable and seq else 'disabled')
        self.counter.config(text=f'{self.pos+1} / {len(seq)}' if seq else '—')
        self.note.config(text='导出另存新文件，不覆盖原件。')
        if not seq or k==14 or any(d is None for _,d in self.files):
            self.cv.create_text(w/2,h/2,text=('点击「导出清单」生成文件指纹' if k==14 else '点击「添加文件」开始   ·   Ctrl + O' if not self.files else '请先清空指纹清单，再添加文档'),fill='#436476',font=('Microsoft YaHei UI',13))
            return
        try:
            item=seq[self.pos]
            d,i,_=item
            if k in (2,4,7,9,12,13):
                self.render(d[i],0,w,h,'原稿  /  第 %d 页'%(i+1))
                return
            a,b,z=self.render(d[i],0,w/2,h,'原稿   ·   拖动重框' if editable else '原稿')
            if editable:
                self.origin=(a,b,z,d[i].rect)
                r=self.rect(item)
                self.cv.create_rectangle(a+r.x0*z,b+r.y0*z,a+r.x1*z,b+r.y1*z,outline='#009f91',width=2)
            if k==3:
                ids=pages(self.val('页码范围'),len(d))
                self.note.config(text=f'当前文件已选 {len(ids)} 页')
                self.render(d[ids[min(self.pos,len(ids)-1)]],w/2,w/2,h,'提取顺序预览')
                return
            out,info=self.make(seq if k==0 else [item])
            self.render(out[0],w/2,w/2,h,'导出预览   '+info)
            out.close()
            if editable: self.note.config(text='检查两侧边缘，必要时重新框选。框外内容仍可能从 PDF 中提取，不能用作脱敏。')
        except Exception as e: self.note.config(text=str(e))
    def press(self,e):
        if getattr(self,'origin',None):
            a,b,z,r=self.origin
            if a<=e.x<=a+r.width*z and b<=e.y<=b+r.height*z: self.start=(e.x,e.y)
    def drag(self,e):
        if self.start:
            self.cv.delete('box')
            self.cv.create_rectangle(*self.start,e.x,e.y,outline='#e48130',width=2,tags='box')
    def release(self,e):
        if self.start:
            x,y=self.start
            a,b,z,r=self.origin
            sel=pdf.Rect((x-a)/z,(y-b)/z,(e.x-a)/z,(e.y-b)/z).normalize()&r
            self.start=None
            self.cv.delete('box')
            if min(sel.width,sel.height)>10: self.setbox(sel)
    def export(self):
        try:
            need(self.files,'请先添加文件')
            k=self.mode
            if k==14:
                path=fd.asksaveasfilename(initialfile='SHA256.txt',defaultextension='.txt')
                if path:
                    rows=[]
                    for f,_ in self.files:
                        with f.open('rb') as stream: rows.append(hashlib.file_digest(stream,'sha256').hexdigest()+'  '+f.name)
                    mb.showinfo('清单已导出',str(savefile(Path(path),'\n'.join(rows).encode('utf-8-sig'))))
                return
            need(all(d for _,d in self.files),'请清空指纹清单并重新添加文档')
            if k==7:
                need(len(self.files)==2,'请依次添加原件和成品两份文件')
                mb.showinfo('内嵌图像校验',compare(*(fingerprints(d) for _,d in self.files))+'\n不校验可见范围、文字、遮挡或外观。')
                return
            if k==12: need(self.val('新密码')==self.val('确认密码') and 0<len(self.val('新密码').encode())<=40,'两次密码应相同，长度为 1 至 40 字节')
            seq=self.sequence()
            if k==0:
                need(len(seq)==2,'只可合并两个页面或选区')
                if seq[0][2] or seq[1][2]:
                    need(self.rect(seq[0])!=self.rect(seq[1]),'单页双面请在上、下两个选区分别框选正反面。')
            folder=fd.askdirectory(title='选择输出目录 · 重名自动编号')
            if not folder: return
            self.w.config(cursor='watch')
            self.w.update_idletasks()
            logs=self.write(Path(folder))
            preview='\n'.join(logs[:6])+('\n…' if len(logs)>6 else '')
            mb.showinfo('导出完成',f'已保存 {len(logs)} 份至 {folder}\n\n'+preview+'\n\n图像流比较不检查遮挡或裁切。')
        except Exception as e: mb.showerror('操作未完成',str(e)+'\n批量任务如已生成部分文件，会保留这些文件。')
        finally: self.w.config(cursor='')
    def write(self,folder):
        k=self.mode
        jobs=[]
        logs=[]
        if k in (0,2,8): jobs=[(self.files[0][0].stem,self.sequence())]
        else:
            for f,d in self.files:
                ids=pages(self.val('页码范围'),len(d)) if k==3 else range(len(d))
                if k==9 or (k==3 and self.val('方式')=='逐页拆分'):
                    jobs.extend((f.stem+f'_{i+1:03}',[(d,i,0)]) for i in ids)
                else: jobs.append((f.stem,[(d,i,0) for i in ids]))
        for stem,seq in jobs:
            d,i,_=seq[0]
            name=stem+'_'+modes[k].replace(' / ','')
            if k==9:
                dpi=int(self.val('分辨率'))
                r=d[i].rect
                need(r.width*r.height*(dpi/72)**2<100000000,'输出像素过多，请降低分辨率')
                logs.append(savefile(folder/(name+'.png'),d[i].get_pixmap(dpi=dpi).tobytes('png')).name)
                continue
            before=Counter()
            for doc,index,_ in seq: before.update(fingerprints(doc,[index]))
            pw=''
            note=''
            if k in (4,12,13):
                if k==4:
                    data=d.tobytes(garbage=4,deflate=True,use_objstms=1)
                    raw=self.files[[doc for _,doc in self.files].index(d)][0]
                    if raw.suffix.lower()=='.pdf' and not d.metadata.get('encryption') and len(data)>=raw.stat().st_size:
                        data=raw.read_bytes()
                        note='已是较小版本'
                    else: note=f'{len(data)/1024:.0f} KB'
                elif k==12:
                    pw=self.val('新密码')
                    data=d.tobytes(encryption=pdf.PDF_ENCRYPT_AES_256,user_pw=pw,owner_pw=pw)
                else: data=d.tobytes(encryption=pdf.PDF_ENCRYPT_NONE)
            else:
                out,note=self.make(seq)
                data=out.tobytes(garbage=1)
                out.close()
            with pdf.open(stream=data,filetype='pdf') as check:
                if pw: need(check.needs_pass and check.authenticate(pw),'密码验证失败')
                need(len(check)==(1 if k==0 else len(seq)),'页数验证失败')
                status=compare(before,fingerprints(check))
            filename=savefile(folder/(name+'.pdf'),data)
            logs.append(filename.name+'  '+note+'  '+status)
        return logs

def test():
    import tempfile
    with tempfile.TemporaryDirectory() as tmp:
        base=Path(tmp)
        src=pdf.open()
        for i in range(2):
            p=src.new_page(width=420,height=298)
            pic=pdf.Pixmap(pdf.csRGB,pdf.IRect(0,0,500,320),False)
            pic.clear_with(105+i*60)
            p.insert_image(pdf.Rect(85,69,335,229),pixmap=pic)
            p.insert_text((100,110),'Sample '+str(i))
        src.save(str(base/'测试.pdf'))
        app.load(base/'测试.pdf')
        app.refresh()
        root.update()
        results=[]
        for k in [0,1,2,3,4,5,6,9,10,11,12,13]:
            app.change(k)
            if k==3: app.opts['方式'].set('逐页拆分')
            if k==12:
                for v in app.opts.values(): v.set('test-only')
            root.update_idletasks()
            app.draw()
            lines=app.write(base)
            results+=lines
            if k==0:
                with pdf.open(str(base/'测试_身份证合页.pdf')) as q:
                    assert len(q)==1 and abs(q[0].rect.width-210*mm)<.1
                    assert fingerprints(q)==fingerprints(src)
                    assert q[0].get_pixmap().pixel(298,210)[0]<200
                    assert q[0].get_pixmap().pixel(298,630)[0]<200
            if k==3: assert len(lines)==2
            if k==5:
                with pdf.open(str(base/'测试_扫描去白边.pdf')) as q: assert q[0].rect.width<350
            if k==6:
                with pdf.open(str(base/'测试_批量水印.pdf')) as q: assert q[0].get_pixmap().samples!=src[0].get_pixmap().samples
        app.clear()
        app.change(8)
        app.load(next(base.glob('*.png')))
        results+=app.write(base)
        app.clear()
        src.close()
        Path('passed.txt').write_text('\n'.join(results),encoding='utf8')

if __name__=='__main__':
    try:
        root=tk.Tk()
        app=App(root)
        if '--self-test' in sys.argv:
            root.withdraw()
            test()
            root.destroy()
        else: root.mainloop()
    except Exception:
        if '--self-test' in sys.argv:
            Path('test.log').write_text(traceback.format_exc(),encoding='utf8')
            sys.exit(1)
        mb.showerror('PaperPair',traceback.format_exc())
