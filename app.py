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
modes+=['PDF 编辑','转 Word','转 Excel','转 PPT','提取文本']
tips+=['单文件编辑。选择操作后在页面拖框。请另存并复核，涂黑仅处理当前页面。','图文与表格模式可编辑，可能重排。整页图像模式保留外观，不能直接改字。','逐表导出 XLSX，适合有文字层与表格线的文件。','每页作为一张高清图片放入幻灯片，文字不可单独编辑。','按页面阅读顺序输出 TXT，需要原生文字层。']
modes+=['扫描转 Word','双层 PDF','合同比对','多页合一','提取原图']
tips+=['离线中英文 OCR，输出可编辑段落。重要数字请核对。','给无文字层的扫描页添加隐形文字层，便于搜索和复制。','依次添加两份合同，导出本地 HTML 文字差异报告，不比较图片。','每张 A4 放置 2 页或 4 页，适合节约打印用纸。','按原始格式导出内嵌图片。扫描件可能由多个图块构成。']
if sys.stdout is None: sys.stdout=open(os.devnull,'w',encoding='utf-8',errors='replace')
if sys.stderr is None: sys.stderr=open(os.devnull,'w',encoding='utf-8',errors='replace')
ocr_engine=None
def recognize(p):
    global ocr_engine
    if ocr_engine is None:
        from rapidocr_onnxruntime import RapidOCR
        ocr_engine=RapidOCR()
    z=min(3.5,2600/max(p.rect.width,p.rect.height))
    buf=p.get_pixmap(matrix=pdf.Matrix(z,z),alpha=False).tobytes('png')
    lines,_=ocr_engine(buf)
    return [(pdf.Rect(min(x for x,y in box)/z,min(y for x,y in box)/z,max(x for x,y in box)/z,max(y for x,y in box)/z),txt) for box,txt,score in (lines or [])]
def scan(doc,kind,notify):
    from docx import Document
    from io import BytesIO
    out=pdf.open(stream=doc.tobytes(),filetype='pdf')
    word=Document()
    seen=0
    for i,p in enumerate(out):
        notify(f'正在识别第 {i+1} / {len(out)} 页')
        if i: word.add_page_break()
        if p.get_text().strip() and kind==21:
            seen+=1
            continue
        lines=recognize(p)
        for r,t in lines:
            seen+=1
            if kind==20:
                word.add_paragraph(t)
            else:
                fontname='helv' if t.isascii() else 'china-s'
                size=min(r.height*.86,r.width/max(.1,pdf.Font(fontname).text_length(t,fontsize=1)))
                p.insert_text((r.x0,r.y1-r.height*.1),t,fontname=fontname,fontsize=size,render_mode=3)
    need(seen,'未识别到文字，请检查文件方向及清晰度。')
    if kind==21:
        return out.tobytes(garbage=1)
    buf=BytesIO()
    word.save(buf)
    return buf.getvalue()
def difference(a,b):
    from difflib import HtmlDiff
    def read(doc):
        text='\n'.join(p.get_text(sort=True) for p in doc)
        need(text.strip(),'合同没有文字层，请先使用双层 PDF 功能。')
        return text.splitlines()
    return HtmlDiff(wrapcolumn=46).make_file(read(a),read(b),'原合同','新合同',context=False).encode('utf8')
def nup(d,n):
    out=pdf.open()
    W,H=(297*mm,210*mm) if n==2 else (210*mm,297*mm)
    sw,sh=W/2,H/(n//2)
    for i in range(len(d)):
        if i%n==0: p=out.new_page(width=W,height=H)
        x,y=(i%2)*sw,((i%n)//2)*sh
        p.show_pdf_page(pdf.Rect(x+12,y+12,x+sw-12,y+sh-12),d,i)
    return out.tobytes(garbage=1)


modes+=['可编辑 PPT','扫描转 Excel','拼接长图','精简扫描件','关键词定位','去除元数据','批量转 JPG','表格汇总','Word 汇编','版面对比','文档转 PDF']
tips+=['优先保留底图并重建文字框。扫描页及不适合分层的页面将保留为整页图像。','中英文识别结果按行分组，按横向位置排序。请复核合并单元格。','多页纵向拼接为 PNG，适合聊天预览。过长请先拆分。','有损压缩为图片 PDF，将丢失文字层与交互功能。证件请用无损压缩。','导出检索命中所在的页码和文字行。扫描件请先转双层 PDF。','清除 PDF 标准信息字典和文档级 XML，不能用于完整脱敏。','逐页导出 JPEG 图片。','合并多个 XLSX 的可见表格为新工作簿，保留缓存值，不带公式和格式。','合并 DOCX 正文段落和表格，分页分隔，不保留图片和原样式。','依次添加两份 PDF，导出左右对照，右侧红色标记变化区域。','DOCX、XLSX、PPTX 内容提取并重排为 A4 文字稿，无法保留原版式。']

def layered_slides(doc):
    """Render non-text artwork once. Keep only safe visible text in editable shapes."""
    from io import BytesIO
    from pptx import Presentation
    from pptx.util import Inches,Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR
    from pptx.oxml.xmlchemy import OxmlElement
    from pptx.oxml.ns import qn
    prs=Presentation()
    r=doc[0].rect
    W,H=Inches(10),Inches(min(40,max(2.5,10*r.height/r.width)))
    prs.slide_width=W
    prs.slide_height=H
    for p in doc:
        slide=prs.slides.add_slide(prs.slide_layouts[6])
        r=p.rect
        scale=min(W/r.width,H/r.height)
        w,h=int(r.width*scale),int(r.height*scale)
        left,top=(W-w)//2,(H-h)//2
        z=min(4,2600/max(r.width,r.height))
        def picture(page):
            return page.get_pixmap(matrix=pdf.Matrix(z,z),alpha=False).tobytes('png')
        spans=[]
        background=None
        try:
            for block in p.get_text('dict',flags=0)['blocks']:
                for line in block.get('lines',[]):
                    if abs(line['dir'][0]-1)>.001 or abs(line['dir'][1])>.001: raise ValueError()
                    for s in line['spans']:
                        if not s['text'].strip(): continue
                        rect=pdf.Rect(s['bbox'])
                        if (s.get('alpha',255)!=255 or '\ufffd' in s['text'] or rect.is_empty
                            or s['size']<3 or not r.contains(rect) or re.search(r'[\x00-\x1f]',s['text'])): raise ValueError()
                        spans.append(s)
            if not spans or len(spans)>1600: raise ValueError()
            if any(t['type'] not in (0,1) or t.get('opacity',1)<.99 for t in p.get_texttrace()): raise ValueError()
            with pdf.open() as tmp:
                tmp.insert_pdf(doc,from_page=p.number,to_page=p.number,annots=False,widgets=False)
                q=tmp[0]
                if p.first_annot or p.first_widget: raise ValueError()
                q.add_redact_annot(q.rect,fill=False,cross_out=False)
                q.apply_redactions(images=0,graphics=0,text=0)
                if q.get_text().strip() or fingerprints(tmp)!=fingerprints(doc,[p.number]): raise ValueError()
                background=picture(q)
        except Exception:
            spans=[]
            background=picture(p)
        bg=slide.shapes.add_picture(BytesIO(background),left,top,w,h)
        bg.name='图形底图' if spans else '整页保留'
        for s in spans:
            x,y,right,bottom=s['bbox']
            size=min(300,max(1,s['size']*scale/12700))
            shape=slide.shapes.add_textbox(left+int(x*scale),top+int(y*scale),
                    max(1,int(min(r.width-x,right-x+1)*scale)),max(1,int((bottom-y)*scale)))
            tf=shape.text_frame
            tf.margin_top=tf.margin_bottom=tf.margin_left=tf.margin_right=0
            tf.auto_size=MSO_AUTO_SIZE.NONE
            tf.word_wrap=False
            tf.vertical_anchor=MSO_ANCHOR.MIDDLE
            par=tf.paragraphs[0]
            par.space_after=par.space_before=Pt(0)
            run=par.add_run()
            run.text=s['text']
            font=s['font'].split('+')[-1]
            east='SimSun' if re.search('宋|simsun|song|ming',font,re.I) else 'Microsoft YaHei'
            latin='Times New Roman' if 'Times' in font else 'Arial'
            run.font.name=east if re.search('[\u3400-\u9fff]',s['text']) else latin
            run.font.size=Pt(size)
            run.font.bold=bool(s['flags']&16)
            run.font.italic=bool(s['flags']&2)
            run.font.color.rgb=RGBColor.from_string('%06X'%(s['color']&0xffffff))
            ea=OxmlElement('a:ea')
            ea.set('typeface',east)
            run._r.get_or_add_rPr().append(ea)
    stream=BytesIO()
    prs.save(stream)
    return stream.getvalue()

def word_layout(doc,facsimile):
    from docx import Document
    from docx.shared import Pt,RGBColor
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from io import BytesIO
    obj=Document()
    def image(p,rect,width,height,para):
        z=min(3,3000/max(rect.width,rect.height))
        data=p.get_pixmap(matrix=pdf.Matrix(z,z),clip=rect).tobytes('png')
        factor=min(width/rect.width,height/rect.height)
        para.alignment=WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before=para.paragraph_format.space_after=Pt(0)
        para.add_run().add_picture(BytesIO(data),width=Pt(rect.width*factor),height=Pt(rect.height*factor))
    for i,p in enumerate(doc):
        sec=obj.add_section(WD_SECTION.NEW_PAGE) if i else obj.sections[0]
        r=p.rect
        scale=min(1,1500/max(r.width,r.height))
        W,H=max(144,r.width*scale),max(144,r.height*scale)
        sec.page_width,sec.page_height=Pt(W),Pt(H)
        margin=0 if facsimile else min(32,W*.06,H*.06)
        sec.top_margin=sec.bottom_margin=sec.left_margin=sec.right_margin=Pt(margin)
        sec.header_distance=sec.footer_distance=Pt(0)
        inner=W-margin*2
        if facsimile or not p.get_text().strip():
            para=obj.add_paragraph()
            para.paragraph_format.line_spacing=1.0
            para.add_run().font.size=Pt(1)
            image(p,r,inner,H-2*margin-20,para)
            continue
        tables=p.find_tables().tables
        items=[(pdf.Rect(t.bbox),'table',t) for t in tables]
        def inside(rect):
            return any((rect.tl+rect.br)*.5 in pdf.Rect(t.bbox) for t in tables)
        for b in p.get_text('dict',flags=0)['blocks']:
            for line in b.get('lines',[]):
                box=pdf.Rect(line['bbox'])
                if not inside(box): items.append((box,'text',line))
        for im in p.get_image_info():
            box=pdf.Rect(im['bbox'])&r
            if not box.is_empty and box.get_area()<.7*r.get_area() and not inside(box):
                items.append((box,'img',None))
        # A central gutter separates parallel columns. Full-width headings split bands.
        mid=r.width/2
        left=[v for v in items if v[0].x1<=mid]
        right=[v for v in items if v[0].x0>=mid]
        def key(v): return (round(v[0].y0,1),v[0].x0)
        if len(left)>=2 and len(right)>=2:
            wide=sorted([v for v in items if v[0].x0<mid<v[0].x1],key=key)
            items=[]
            low=-math.inf
            for barrier in wide+[None]:
                high=barrier[0].y0 if barrier else math.inf
                for col in [left,right]: items.extend(sorted([v for v in col if low<=v[0].y0<high],key=key))
                if barrier: items.append(barrier)
                low=high
        else: items.sort(key=key)
        for box,kind,item in items:
            if kind=='table':
                rows=item.extract()
                if not rows: continue
                t=obj.add_table(rows=len(rows),cols=max(len(row) for row in rows))
                t.style='Table Grid'
                for n,row in enumerate(rows):
                    for j,val in enumerate(row):
                        t.cell(n,j).text=val or ''
            elif kind=='img':
                image(p,box,min(inner,box.width*scale),H-2*margin-22,obj.add_paragraph())
            else:
                para=obj.add_paragraph()
                para.paragraph_format.space_after=Pt(1)
                for s in item['spans']:
                    run=para.add_run(re.sub(r'[\x00-\x08\x0b-\x1f]','',s['text']))
                    run.font.size=Pt(max(4,min(100,s['size']*scale)))
                    run.font.bold=bool(s['flags']&16)
                    run.font.italic=bool(s['flags']&2)
                    run.font.name='Times New Roman' if 'Times' in s['font'] else 'Arial'
                    run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'Microsoft YaHei')
                    run.font.color.rgb=RGBColor.from_string('%06X'%(s['color']&0xffffff))
    stream=BytesIO()
    obj.save(stream)
    return stream.getvalue()

def transform(d,k,arg=''):
    from io import BytesIO
    from PIL import Image
    out=BytesIO()
    if k==25:
        from pptx import Presentation
        from pptx.util import Inches,Pt
        obj=Presentation()
        W=Inches(10)
        H=Inches(min(40,max(2.5,10*d[0].rect.height/d[0].rect.width)))
        obj.slide_width=W
        obj.slide_height=H
        count=0
        for p in d:
            slide=obj.slides.add_slide(obj.slide_layouts[6])
            scale=min(W/p.rect.width,H/p.rect.height)
            for b in p.get_text('dict',flags=0)['blocks']:
                for line in b.get('lines',[]):
                    x,y,x1,y1=line['bbox']
                    box=slide.shapes.add_textbox(int(x*scale),int(y*scale),int((x1-x)*scale+45000),int((y1-y)*scale+45000))
                    tf=box.text_frame
                    tf.margin_top=tf.margin_left=tf.margin_bottom=tf.margin_right=0
                    tf.word_wrap=False
                    for s in line['spans']:
                        run=tf.paragraphs[0].add_run()
                        run.text=s['text']
                        run.font.size=Pt(min(300,max(1,s['size']*scale/12700*.93)))
                        run.font.name='Microsoft YaHei'
                        count+=1
        need(count,'请先对扫描页执行双层 PDF 识别')
        obj.save(out)
        return '.pptx',out.getvalue()
    if k==26:
        from openpyxl import Workbook
        obj=Workbook()
        obj.remove(obj.active)
        total=0
        for i,p in enumerate(d):
            ws=obj.create_sheet(f'第{i+1}页')
            groups=[]
            for r,t in sorted(recognize(p),key=lambda a:a[0].y0+a[0].y1):
                y=(r.y0+r.y1)/2
                if not groups or abs(y-groups[-1][0])>r.height*.6: groups.append((y,[]))
                groups[-1][1].append((r.x0,t))
                total+=1
            for n,(_,row) in enumerate(groups,1):
                for j,(_,v) in enumerate(sorted(row),1):
                    c=ws.cell(n,j,v)
                    c.data_type='s'
                    ws.column_dimensions[c.column_letter].width=max(ws.column_dimensions[c.column_letter].width,min(70,len(v)*2+3))
        need(total,'未识别到文字')
        obj.save(out)
        return '.xlsx',out.getvalue()
    if k==27:
        z=min(2,1400/max(p.rect.width for p in d),48000/sum(p.rect.height for p in d))
        need(z>.25,'页数太多，请分批拼接')
        img=Image.new('RGB',(max(math.ceil(p.rect.width*z) for p in d),sum(math.ceil(p.rect.height*z) for p in d)),'white')
        y=0
        for p in d:
            pix=p.get_pixmap(matrix=pdf.Matrix(z,z))
            img.paste(Image.frombytes('RGB',(pix.width,pix.height),pix.samples),((img.width-pix.width)//2,y))
            y+=pix.height
        img.save(out,'PNG')
        return '.png',out.getvalue()
    if k==28:
        q=pdf.open()
        for p in d:
            z=min(int(arg)/72,4200/max(p.rect.width,p.rect.height))
            data=p.get_pixmap(matrix=pdf.Matrix(z,z)).tobytes('jpeg',jpg_quality=78)
            target=q.new_page(width=p.rect.width,height=p.rect.height)
            target.insert_image(target.rect,stream=data)
        return '.pdf',q.tobytes()
    if k==29:
        need(arg.strip(),'请输入关键词')
        rows=[f'第 {i+1} 页    {s}' for i,p in enumerate(d) for s in p.get_text(sort=True).splitlines() if arg.casefold() in s.casefold()]
        return '.txt',('\n'.join(rows) or '没有匹配的文字行').encode('utf-8-sig')
    if k==30:
        q=pdf.open(stream=d.tobytes(),filetype='pdf')
        q.set_metadata({})
        q.del_xml_metadata()
        return '.pdf',q.tobytes(garbage=4)
def combine(paths,k):
    from docx import Document
    from openpyxl import Workbook,load_workbook
    from pptx import Presentation
    from io import BytesIO
    out=BytesIO()
    if k==32:
        book=Workbook()
        book.remove(book.active)
        for f in paths:
            src=load_workbook(f,read_only=True,data_only=True)
            for ws in src:
                if ws.sheet_state!='visible': continue
                target=book.create_sheet(re.sub(r'[:\\/?*\[\]]','_',f'{len(book.sheetnames)+1}_{f.stem}_{ws.title}')[:31])
                for i,row in enumerate(ws.values,1):
                    for j,v in enumerate(row,1):
                        if v is None: continue
                        c=target.cell(i,j,v)
                        if isinstance(v,str): c.data_type='s'
            src.close()
        need(book.sheetnames,'没有可见工作表')
        book.save(out)
        return '.xlsx',out.getvalue()
    doc=Document()
    q=pdf.open()
    for no,f in enumerate(paths):
        if no: doc.add_page_break()
        lines=[]
        if f.suffix.lower()=='.docx':
            from docx.text.paragraph import Paragraph
            for b in Document(f).iter_inner_content():
                if isinstance(b,Paragraph):
                    doc.add_paragraph(b.text)
                    lines.append(b.text)
                else:
                    table=doc.add_table(rows=0,cols=len(b.columns))
                    table.style='Table Grid'
                    for row in b.rows:
                        lines.append('  |  '.join(c.text for c in row.cells))
                        for dst,src in zip(table.add_row().cells,row.cells): dst.text=src.text
        elif f.suffix.lower()=='.xlsx':
            src=load_workbook(f,read_only=True,data_only=True)
            for ws in src:
                if ws.sheet_state=='visible':
                    lines.append(ws.title)
                    lines.extend(' | '.join(str(v) if v is not None else '' for v in row) for row in ws.values)
            src.close()
        else:
            for i,slide in enumerate(Presentation(f).slides):
                lines.append('第 %d 张幻灯片'%(i+1))
                lines.extend(s.text for s in slide.shapes if s.has_text_frame)
        if k==35:
            need(any(t.strip() for t in lines),'无可导出文字')
            import textwrap
            p=q.new_page()
            y=50
            for line in lines:
                for t in textwrap.wrap(line,44) or ['']:
                    if y>800: p=q.new_page(); y=50
                    p.insert_text((45,y),t,fontname='china-s',fontsize=11)
                    y+=18
    if k==35: return '.pdf',q.tobytes()
    doc.save(out)
    return '.docx',out.getvalue()
def visual(a,b):
    from PIL import Image,ImageChops
    from io import BytesIO
    q=pdf.open()
    for i in range(max(len(a),len(b))):
        p=q.new_page(width=1200,height=880)
        imgs=[]
        for j,d in enumerate((a,b)):
            img=Image.new('RGB',(1100,1580),'white')
            if i<len(d):
                r=d[i].rect
                z=min(1100/r.width,1580/r.height)
                px=d[i].get_pixmap(matrix=pdf.Matrix(z,z))
                img.paste(Image.frombytes('RGB',(px.width,px.height),px.samples))
            p.insert_text((25+j*600,34),('原稿' if not j else '对照稿')+f'   /   {i+1}'+('   缺页' if i>=len(d) else ''),fontname='china-s',fontsize=14)
            imgs.append(img)
        mask=ImageChops.difference(*imgs).convert('L').point(lambda v: 150 if v>26 else 0)
        imgs[1].paste((250,30,30),(0,0,1100,1580),mask)
        for j,img in enumerate(imgs):
            buf=BytesIO()
            img.save(buf,'PNG')
            p.insert_image(pdf.Rect(25+j*600,55,575+j*600,845),stream=buf.getvalue())
    return q.tobytes()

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

def pixels(doc):
    result=Counter()
    for p in doc:
        for img in p.get_images():
            for ref in img[:2]:
                if ref:
                    pix=pdf.Pixmap(doc,ref)
                    result[(pix.width,pix.height,pix.n,hashlib.sha256(pix.samples_mv).digest())]+=1
    return result
def office(doc,kind):
    from io import BytesIO
    from docx import Document
    from openpyxl import Workbook
    from pptx import Presentation
    from pptx.util import Inches
    stream=BytesIO()
    if kind==16:
        obj=Document()
        count=0
        for i,p in enumerate(doc):
            if i: obj.add_page_break()
            for b in p.get_text('blocks',sort=True):
                if b[6]==0:
                    obj.add_paragraph(re.sub(r'[\x00-\x08\x0b-\x1f]','',b[4]))
                    count+=1
        need(count,'没有可提取的文字层，请先 OCR。')
    elif kind==17:
        obj=Workbook()
        obj.remove(obj.active)
        for i,p in enumerate(doc):
            tables=p.find_tables()
            for j,table in enumerate(tables.tables):
                ws=obj.create_sheet(f'第{i+1}页_表{j+1}')
                for row in table.extract():
                    ws.append(row)
                    for cell in ws[ws.max_row]:
                        if cell.value is not None: cell.data_type='s'
                for col in ws.columns:
                    ws.column_dimensions[col[0].column_letter].width=min(60,max(12,max(len(str(c.value or '')) for c in col)*2+2))
        need(obj.sheetnames,'未找到可提取的表格。适用于带文字层和清晰表格线的 PDF。')
    elif kind==18:
        obj=Presentation()
        rect=doc[0].rect
        ratio=min(4,max(.25,rect.width/rect.height))
        W,H=Inches(10),Inches(10/ratio)
        obj.slide_width=W
        obj.slide_height=H
        for p in doc:
            s=obj.slides.add_slide(obj.slide_layouts[6])
            r=p.rect
            scale=min(W/r.width,H/r.height)
            w,h=int(r.width*scale),int(r.height*scale)
            z=2200/max(r.width,r.height)
            buf=p.get_pixmap(matrix=pdf.Matrix(z,z)).tobytes('png')
            s.shapes.add_picture(BytesIO(buf),(W-w)//2,(H-h)//2,w,h)
    else:
        return '\n\n'.join(p.get_text(sort=True) for p in doc).encode('utf-8-sig')
    obj.save(stream)
    return stream.getvalue()
def editpage(doc,index,tool,box,content,size,color):
    p=doc[index]
    if tool=='删除页':
        need(len(doc)>1,'至少保留一页')
        doc.delete_page(index)
    elif tool=='插空白页': doc.new_page(pno=index+1,width=p.rect.width,height=p.rect.height)
    elif tool=='左移':
        need(index>0,'已在首页')
        doc.move_page(index,index-1)
    elif tool=='右移':
        need(index+1<len(doc),'已在末页')
        doc.move_page(index+1,index)
    elif tool=='旋转': p.set_rotation(90); p.remove_rotation()
    elif tool=='插入图片': p.insert_image(box,filename=content,keep_proportion=True)
    elif tool=='高亮': p.draw_rect(box,color=None,fill=(1,.82,0),fill_opacity=.33)
    elif tool=='矩形': p.draw_rect(box,color=color,width=1.6)
    elif tool=='涂黑':
        p.add_redact_annot(box,fill=(0,0,0),cross_out=False)
        p.apply_redactions(images=2,graphics=2,text=0)
    elif tool=='删除文字':
        p.add_redact_annot(box,fill=False,cross_out=False)
        p.apply_redactions(images=0,graphics=0,text=0)
    elif tool in ('添加文字','替换文字'):
        need(content.strip(),'请输入文字')
        if tool=='替换文字':
            need(p.get_textbox(box).strip(),'框内未检测到文字层。扫描图片无法直接替换文字。')
            p.add_redact_annot(box,fill=False,cross_out=False)
            p.apply_redactions(images=0,graphics=0,text=0)
        spare=p.insert_textbox(box,content,fontsize=size,fontname='china-s',color=color)
        need(spare>=0,'文字超出选区，已撤销。请扩大框或减小字号。')
    else: raise ValueError('请选择编辑工具')

def button(parent,name,fn,accent=False,**pack):
    b=tk.Button(parent,text=name,command=fn,bg='#087c72' if accent else '#e4edf1',fg='white' if accent else '#18364a',activebackground='#b9e3d9',relief='flat',bd=0,padx=10,pady=6,cursor='hand2')
    b.pack(**pack)
    return b
class App:
    def edit(self,op=None,box=None):
        try:
            need(len(self.files)==1 and self.files[0][1] is not None,'请只添加一份 PDF')
            path,d=self.files[0]
            i=self.pos
            if op=='撤销':
                need(self.history,'没有可撤销的操作')
                data,i=self.history.pop()
                new=pdf.open(stream=data,filetype='pdf')
            else:
                op=op or self.val('操作')
                content=''
                if op in ('替换文字','添加文字'):
                    content=simpledialog.askstring(op,'输入新文字，较长内容会自动折行',initialvalue=d[i].get_textbox(box).strip() if op=='替换文字' else '',parent=self.w)
                    if not content: return
                if op=='插入图片':
                    content=fd.askopenfilename(filetypes=[('图片','*.png *.jpg *.jpeg')])
                    if not content: return
                data=d.tobytes()
                new=pdf.open(stream=data,filetype='pdf')
                color={'黑':(0,0,0),'红':(.78,.12,.1),'蓝':(.05,.28,.69)}[self.val('颜色')]
                editpage(new,i,op,box,content,int(self.val('字号')),color)
                self.history.append((data,i))
                self.history=self.history[-5:]
                while len(self.history)>1 and sum(len(x[0]) for x in self.history)>240000000: self.history.pop(0)
                i+=int(op in ('插空白页','右移'))-int(op=='左移')
            self.files[0]=(path,new)
            d.close()
            self.cache.clear()
            self.boxes.clear()
            self.refresh()
            self.pos=min(i,len(new)-1)
        except Exception as e: mb.showerror('编辑提示',str(e))
        self.schedule()
    def __init__(self,w):
        self.w=w
        w.title('PaperPair   /   离线文档工作台')
        w.geometry(f'{min(1240,w.winfo_screenwidth()-30)}x{min(830,w.winfo_screenheight()-85)}')
        w.minsize(880,580)
        w.option_add('*Font',('Microsoft YaHei UI',10))
        w.configure(bg='white')
        self.files=[]
        self.history=[]
        self.protected=set()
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
        scroll=ttk.Scrollbar(nav,orient='vertical',command=self.menu.yview)
        self.menu.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y')
        self.menu.pack(fill='both',expand=True,padx=4)
        self.menu.bind('<<ListboxSelect>>',lambda e:self.change(self.menu.curselection()[0]) if self.menu.curselection() else None)
        self.menu.bind('<Configure>',lambda e:self.menu.config(font=('Microsoft YaHei UI',-max(13,min(18,e.height//34)))))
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
        self.menu.see(k)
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
        if k==15:
            field('操作','添加文字',['添加文字','替换文字','删除文字','插入图片','矩形','高亮','涂黑'],10)
            field('字号','12',['6','8','9','10','11','12','14','16','18','22','26','32','40'],4)
            field('颜色','黑',['黑','红','蓝'],4)
            button(self.controls,'撤销',lambda:self.edit('撤销'),side='left')
            line=tk.Frame(self.controls,bg='white')
            line.pack(side='left',padx=2)
            for n in ['左移','右移','旋转','插空白页','删除页']:
                button(line,n,lambda op=n:self.edit(op),side='left',padx=1).config(padx=4)
        if k in (0,1,8):
            field('比例','150%' if k==0 else '适配',['适配','75%','100%','125%','150%','175%','200%'],8)
            if k==0: button(self.controls,'交换正反面',self.swap,side='left')
        if k in (3,10): field('页码范围','',width=20)
        if k==23: field('每张页数','2',['2','4'],5)
        if k==3: field('方式','提取为一份',['提取为一份','逐页拆分'])
        if k==6:
            field('文字','仅供本次业务办理使用',width=26)
            field('不透明度','20%',['10%','15%','20%','25%','35%','50%'],6)
        if k==16: field('版式','图文与表格',['图文与表格','整页图像','仅文字段落'],16)
        if k==25: field('版式','分层保留背景',['分层保留背景','仅文字框'],16)
        if k==29: field('关键词','',width=28)
        if k==28: field('分辨率','150',['100','150','200'],7)
        if k in (9,31): field('分辨率','300',['150','200','300','400','600'],7)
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
        if self.mode in (14,32,33,35):
            self.files.append((path,None))
            return
        d=pdf.open(stream=path.read_bytes(),filetype=path.suffix.lstrip('.').lower())
        if not d.is_pdf:
            d=pdf.open(stream=d.convert_to_pdf(),filetype='pdf')
        if d.needs_pass:
            self.protected.add(path)
            password=simpledialog.askstring('打开文件',path.name+' 的打开密码',show='*',parent=self.w)
            need(password and d.authenticate(password),'密码不正确或已取消')
        need(len(d)>0,'文件没有可用页面')
        for p in d:
            if p.rotation: p.remove_rotation()
        self.files.append((path,d))
    def add(self):
        self.history.clear()
        types={14:'*.*',32:'*.xlsx',33:'*.docx',35:'*.docx *.xlsx *.pptx'}
        paths=fd.askopenfilenames(filetypes=[('源文件',types[self.mode])] if self.mode in types else [('PDF 和图片','*.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff'),('PDF','*.pdf')])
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
        self.history.clear()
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
        self.history.clear()
        self.protected.clear()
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
            self.cv.create_text(w/2,h/2,text=('点击「导出清单」生成文件指纹' if k==14 else '按清单顺序处理，点击「导出文件」继续' if k in (32,33,35) and self.files else '点击「添加文件」开始   ·   Ctrl + O' if not self.files else '请先清空指纹清单，再添加文档'),fill='#436476',font=('Microsoft YaHei UI',13))
            return
        try:
            item=seq[self.pos]
            d,i,_=item
            if k==15:
                a,b,z=self.render(d[i],0,w,h,'编辑预览   ·   第 %d 页   /   拖动鼠标框选'%(i+1))
                self.origin=(a,b,z,d[i].rect)
                self.note.config(text='请另存副本。编辑会影响数字签名。涂黑不清除附件、元数据及其他位置的副本。')
                return
            if k>=16 or k in (2,4,7,9,12,13):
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
            if min(sel.width,sel.height)>2:
                if self.mode==15: self.edit(box=sel)
                else: self.setbox(sel)
    def export(self):
        try:
            need(self.files,'请先添加文件')
            k=self.mode
            if k in (32,33,35):
                allowed={32:['.xlsx'],33:['.docx'],35:['.xlsx','.docx','.pptx']}[k]
                need(all(f.suffix.lower() in allowed for f,d in self.files),'请清空列表后添加对应格式的文件')
                folder=fd.askdirectory(title='选择输出目录')
                if folder:
                    ext,data=combine([f for f,d in self.files],k)
                    mb.showinfo('已导出',str(savefile(Path(folder)/(modes[k]+ext),data)))
                return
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
                a,b=[d for _,d in self.files]
                result=compare(fingerprints(a),fingerprints(b))
                if fingerprints(a)!=fingerprints(b): result+='\n'+('解码像素一致' if pixels(a)==pixels(b) else '像素或图像数量有差异')
                mb.showinfo('内嵌图像校验',result+'\n不校验可见范围、文字、遮挡或外观。')
                return
            if k==12: need(self.val('新密码')==self.val('确认密码') and 0<len(self.val('新密码').encode())<=40,'两次密码应相同，长度为 1 至 40 字节')
            seq=self.sequence()
            if k==0:
                need(len(seq)==2,'只可合并两个页面或选区')
                if seq[0][2] or seq[1][2]:
                    need(self.rect(seq[0])!=self.rect(seq[1]),'单页双面请在上、下两个选区分别框选正反面。')
            if k==28 and not mb.askyesno('有损处理','此功能会将内容重新渲染为 JPEG，文字不再可选，文件也可能变大。确定继续吗？'): return
            if k==15: need(len(self.files)==1,'编辑模式只处理一份文档')
            if k!=12 and any(f in self.protected for f,d in self.files):
                if not mb.askyesno('密码保护','输出文件将不再有打开密码，仍然导出吗？'): return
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
                if k in (9,31) or (k==3 and self.val('方式')=='逐页拆分'):
                    jobs.extend((f.stem+f'_{i+1:03}',[(d,i,0)]) for i in ids)
                else: jobs.append((f.stem,[(d,i,0) for i in ids]))
        if k==34:
            need(len(self.files)==2,'请按顺序添加原稿和对照稿')
            return [savefile(folder/'版面对比.pdf',visual(*(d for _,d in self.files))).name]
        if k==22:
            need(len(self.files)==2,'请添加两份合同')
            return [savefile(folder/'合同比对.html',difference(*(d for _,d in self.files))).name]
        for stem,seq in jobs:
            d,i,_=seq[0]
            name=stem+'_'+modes[k].replace(' / ','')
            if k==16 and self.val('版式')!='仅文字段落':
                data=word_layout(d,self.val('版式')=='整页图像')
                logs.append(savefile(folder/(name+'.docx'),data).name)
                continue
            if k==25 and self.val('版式')=='分层保留背景':
                data=layered_slides(d)
                from pptx import Presentation
                from io import BytesIO
                count=sum(s.shapes[0].name=='整页保留' for s in Presentation(BytesIO(data)).slides)
                logs.append(savefile(folder/(name+'.pptx'),data).name+f'  整页保留 {count} 页')
                continue
            if 25<=k<=30:
                ext,data=transform(d,k,self.val('分辨率') if k==28 else self.val('关键词') if k==29 else '')
                logs.append(savefile(folder/(name+ext),data).name)
                continue
            if k==31:
                dpi=int(self.val('分辨率'))
                need(d[i].rect.get_area()*(dpi/72)**2<100000000,'请降低分辨率')
                logs.append(savefile(folder/(name+'.jpg'),d[i].get_pixmap(dpi=dpi).tobytes('jpeg',jpg_quality=94)).name)
                continue
            if k==24:
                refs=set()
                for p in d:
                    for im in p.get_images():
                        ref=im[0]
                        if not ref or ref in refs: continue
                        refs.add(ref)
                        img=d.extract_image(ref)
                        logs.append(savefile(folder/(name+f'_{ref}.'+img['ext']),img['image']).name)
                need(refs,'未找到独立图片对象')
                continue
            if k==23:
                logs.append(savefile(folder/(name+'.pdf'),nup(d,int(self.val('每张页数')))).name)
                continue
            if k in (20,21):
                def progress(msg):
                    self.note.config(text=msg+'  ·  完全离线，首次加载模型可能需要一点时间')
                    self.w.update_idletasks()
                data=scan(d,k,progress)
                if k==21:
                    with pdf.open(stream=data,filetype='pdf') as q: need(fingerprints(d)==fingerprints(q),'图像流校验失败')
                logs.append(savefile(folder/(name+('.pdf' if k==21 else '.docx')),data).name)
                self.note.config(text='识别完成，请人工核对关键字段。')
                continue
            if k>=16:
                data=office(d,k)
                need(k!=19 or data.decode('utf-8-sig').strip(),'文件没有文字层')
                logs.append(savefile(folder/(name+['.docx','.xlsx','.pptx','.txt'][k-16]),data).name)
                continue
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
            if k in (4,12,13,15):
                if k==15:
                    data=d.tobytes(garbage=2)
                elif k==4:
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
                after=fingerprints(check)
                status=compare(before,after)
                if k==4 and before!=after:
                    need(pixels(d)==pixels(check),'压缩后像素校验未通过，已取消该文件输出')
                    status='编码变化，解码像素一致'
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
            assert app.photos,app.note.cget('text')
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
        import zipfile,io
        table=pdf.open()
        p=table.new_page()
        for c in (50,150,250):
            p.draw_line((50,c),(250,c))
            p.draw_line((c,50),(c,250))
        for x in (60,160):
            for y in (80,180): p.insert_text((x,y),'ABC')
        for kind in (16,17,18,19):
            output=office(table,kind)
            assert zipfile.is_zipfile(io.BytesIO(output)) if kind!=19 else b'ABC' in output
        results.append('DOCX, XLSX, PPTX, TXT OK')
        from pptx import Presentation
        from docx import Document
        layout=pdf.open()
        p=layout.new_page(width=600,height=440)
        p.draw_rect((0,0,600,65),color=None,fill=(0,.2,.5))
        p.insert_text((20,40),'Layout',fontsize=20,color=(1,1,1),fontname='hebo')
        for xx,col in [(30,'Left'),(350,'Right')]:
            for row in range(3): p.insert_text((xx,100+row*25),col+str(row))
        p.insert_image((24,190,164,280),pixmap=pic)
        q=layout.new_page(width=300,height=400)
        q.insert_image(q.rect,pixmap=pic)
        deck=Presentation(io.BytesIO(layered_slides(layout)))
        assert len(deck.slides)==2 and len(deck.slides[1].shapes)==1
        shapes=deck.slides[0].shapes
        assert len(shapes)==8 and shapes[1].text=='Layout', [s.name for s in shapes]
        assert shapes[1].text_frame.paragraphs[0].runs[0].font.bold
        from PIL import Image
        bg=Image.open(io.BytesIO(shapes[0].image.blob))
        assert bg.getpixel((100,100))[2]>90 and bg.getpixel((100,100))[0]<15
        assert 130<bg.getpixel((200,880))[0]<190
        book=Document(io.BytesIO(word_layout(layout,False)))
        labels=[p.text for p in book.paragraphs]
        assert labels.index('Left2')<labels.index('Right0'),labels
        assert len(book.inline_shapes)==2
        assert len(Document(io.BytesIO(word_layout(table,False))).tables)==1
        fixed=Document(io.BytesIO(word_layout(layout,True)))
        assert len(fixed.inline_shapes)==2 and len(fixed.sections)==2
        results.append('Layered PPT, background pixels, scan fallback, DOCX columns, tables and image sections OK')
        editpage(table,0,'替换文字',pdf.Rect(55,55,135,110),'测试',12,(0,0,0))
        assert '测试' in table[0].get_text()
        editpage(table,0,'涂黑',pdf.Rect(50,50,140,120),'',12,(0,0,0))
        assert '测试' not in table[0].get_text()
        results.append('Edit and redact OK')
        sample=pdf.open()
        page=sample.new_page(width=520,height=220)
        page.insert_text((30,85),'PaperPair',fontsize=36)
        page.insert_text((30,172),'2026',fontname='hebo',fontsize=52)
        plain=pdf.open()
        blank=plain.new_page(width=520,height=220)
        blank.insert_image(blank.rect,stream=page.get_pixmap(matrix=pdf.Matrix(2,2)).tobytes('png'))
        with pdf.open(stream=scan(plain,21,results.append),filetype='pdf') as q:
            assert '2026' in q[0].get_text(), (q[0].get_text(),recognize(blank))
            assert fingerprints(q)==fingerprints(plain)
            assert q[0].get_pixmap().samples==plain[0].get_pixmap().samples
        assert zipfile.is_zipfile(io.BytesIO(scan(plain,20,results.append)))
        assert b'2026' in difference(sample,table)
        assert len(pdf.open(stream=nup(src,2),filetype='pdf'))==1
        results.append('OCR, invisible layer, image and rendered pixel verification, comparison, N-up OK')
        assert zipfile.is_zipfile(io.BytesIO(transform(plain,26)[1]))
        assert zipfile.is_zipfile(io.BytesIO(transform(sample,25)[1]))
        assert transform(src,27)[1].startswith(bytes([137,80,78,71]))
        assert b'2026' in transform(sample,29,'2026')[1]
        for data in (visual(sample,src),transform(src,28,'150')[1],transform(src,30)[1]):
            with pdf.open(stream=data,filetype='pdf') as check: assert len(check)==2
        for ext,kind,k in [('docx',16,33),('xlsx',17,32),('pptx',18,35)]:
            f=base/('source.'+ext)
            f.write_bytes(office(table,kind))
            if k!=35: assert zipfile.is_zipfile(io.BytesIO(combine([f,f],k)[1]))
            assert combine([f],35)[1].startswith(b'%PDF')
        results.append('Office merge, editable slides, OCR rows, compare, PNG, compact and metadata OK')
        app.change(15)
        app.edit('插空白页')
        assert len(app.files[0][1])==3
        app.edit('撤销')
        assert len(app.files[0][1])==2
        results+=app.write(base)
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
        root.bind('<Control-z>',lambda e:app.edit('撤销') if app.mode==15 else None)
        if '--self-test' in sys.argv:
            def fail(*args): raise RuntimeError(str(args))
            mb.showerror=fail
            root.geometry('1040x700')
            root.update()
            test()
            root.destroy()
        else: root.mainloop()
    except Exception:
        if '--self-test' in sys.argv:
            Path('test.log').write_text(traceback.format_exc(),encoding='utf8')
            sys.exit(1)
        mb.showerror('PaperPair',traceback.format_exc())
