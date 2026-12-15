#!/usr/bin/env python3
"""Thesis generator for 某职业技术学院. Uses Word heading styles + TOC field."""
import json, sys, re, io, os, zipfile
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

# ==== CONSTANTS (ASCII-safe via Unicode) ====
HEI = chr(0x9ED1)+chr(0x4F53); SONG = chr(0x5B8B)+chr(0x4F53); TIMES='Times New Roman'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

SCHOOL=chr(0x77F3)+chr(0x5BB6)+chr(0x5E84)+chr(0x5DE5)+chr(0x7A0B)+chr(0x804C)+chr(0x4E1A)+chr(0x5B66)+chr(0x9662)
THESIS=chr(0x5B66)+chr(0x751F)+chr(0x6BD5)+chr(0x4E1A)+chr(0x8BBA)+chr(0x6587)
TOPIC=chr(0x9898)+chr(0x76EE); STU=chr(0x5B66)+chr(0x751F)+chr(0x59D3)+chr(0x540D)
ADV=chr(0x6307)+chr(0x5BFC)+chr(0x6559)+chr(0x5E08); DEPT=chr(0x6240)+chr(0x5728)+chr(0x7CFB)
MAJOR=chr(0x4E13)+chr(0x4E1A); CLS=chr(0x73ED)+chr(0x7EA7)
ABS=chr(0x6458)+chr(0x8981); TOC=chr(0x76EE)+chr(0x5F55)
KW=chr(0x5173)+chr(0x952E)+chr(0x8BCD)+chr(0xFF1A)
REF=chr(0x53C2)+chr(0x8003)+chr(0x6587)+chr(0x732E); ACK=chr(0x81F4)+chr(0x8C22)
TOC_TIP=chr(0xFF08)+chr(0x53F3)+chr(0x952E)+chr(0x66F4)+chr(0x65B0)+chr(0x57DF)+chr(0x751F)+chr(0x6210)+chr(0x76EE)+chr(0x5F55)+chr(0xFF09)
INFO_FIELDS=[(STU,'student_name'),(ADV,'advisor'),(DEPT,'department'),(MAJOR,'major'),(CLS,'class_name')]
TBL_CAP=re.compile(r'^(表\d+[\-－—]\d+|Table\s*\d+[\-–—]\d+)')  # 表X-X caption pattern
FIG_CAP=re.compile(r'^(图\d+[\-－—]\d+)')  # 图X-X caption pattern


# ==== HELPERS ====
def set_font(run, cn=SONG, sz=Pt(12), bold=False):
    run.font.name=TIMES; run.font.size=sz; run.bold=bold
    rPr=run._element.get_or_add_rPr(); rFonts=rPr.find(qn('w:rFonts'))
    if rFonts is None: rFonts=OxmlElement('w:rFonts'); rPr.insert(0,rFonts)
    rFonts.set(qn('w:eastAsia'),cn)


def p_add(doc, text, cn=SONG, sz=Pt(12), bold=False, align=None,
          line=None, before=0, after=0, fl=None, left=None):
    if not text: return
    p=doc.add_paragraph()
    if align is not None: p.alignment=align
    pf=p.paragraph_format
    if line: pf.line_spacing=Pt(line/20); pf.line_spacing_rule=WD_LINE_SPACING.EXACTLY
    pf.space_before=Pt(before/20) if before else Pt(0)
    pf.space_after=Pt(after/20) if after else Pt(0)
    pf.first_line_indent=Pt(fl/20) if fl else Pt(0)
    if left: pf.left_indent=Pt(left/20)
    r=p.add_run(text); set_font(r,cn=cn,sz=sz,bold=bold)
    return p


def strip_md(text):
    text=re.sub(r'\*\*(.+?)\*\*',r'\1',text); text=re.sub(r'\*(.+?)\*',r'\1',text)
    text=re.sub(r'`([^`]+)`',r'\1',text); text=re.sub(r'\\\((.+?)\\\)',r'\1',text)
    text=re.sub(r'\\\[(.+?)\\\]',r'\1',text)
    text=re.sub(r'^#{1,4}\s+','',text)  # strip markdown heading markers
    return text


def is_md_table(line):
    return bool(line.strip().startswith('|') and line.strip().endswith('|'))

def is_table_sep(line):
    return bool(re.match(r'^\|[\s\-:|\s]+\|$', line.strip()))

def parse_table(lines):
    clean=[l.strip().strip('|').strip() for l in lines if is_md_table(l) or is_table_sep(l)]
    clean=[l for l in clean if not is_table_sep('|'+l+'|')]
    if len(clean)<2: return None,None
    headers=[c.strip() for c in clean[0].split('|')]
    data=[[c.strip() for c in row.split('|')] for row in clean[1:]]
    return headers,data


# ==== STYLES SETUP (from report_template.py) ====
def setup_styles(doc):
    """Create heading styles with outline levels so Word can build TOC."""
    specs=[(1,16,100,HEI,True,0,WD_ALIGN_PARAGRAPH.CENTER),
           (2,14,100,HEI,True,562,None),
           (3,12,50,HEI,True,964,None)]
    for lvl,sz_pt,sp_pt,cjk,bold,fl,align in specs:
        name=f'Heading {lvl}'
        cname=f'Heading {lvl} Char'
        try: hs=doc.styles[name]
        except: hs=doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        hs.font.size=Pt(sz_pt); hs.font.bold=bold
        hs.font.name=TIMES; hs.font.color.rgb=RGBColor(0,0,0)
        hs.paragraph_format.line_spacing=Pt(22)
        hs.paragraph_format.line_spacing_rule=WD_LINE_SPACING.EXACTLY
        hs.paragraph_format.first_line_indent=Pt(fl/20) if fl else Pt(0)
        if align: hs.paragraph_format.alignment=align
        rPr=hs._element.get_or_add_rPr(); rFonts=rPr.find(qn('w:rFonts'))
        if rFonts is None: rFonts=OxmlElement('w:rFonts'); rPr.insert(0,rFonts)
        # CRITICAL: clear theme attributes that override explicit font names
        for attr in ['w:asciiTheme','w:eastAsiaTheme','w:hAnsiTheme','w:cstheme']:
            try: del rFonts.attrib[qn(attr)]
            except: pass
        rFonts.set(qn('w:ascii'),cjk); rFonts.set(qn('w:hAnsi'),cjk)
        rFonts.set(qn('w:eastAsia'),cjk); rFonts.set(qn('w:cs'),cjk)
        szCs=rPr.find(qn('w:szCs'))
        if szCs is None: szCs=OxmlElement('w:szCs'); rPr.append(szCs)
        szCs.set(qn('w:val'),str(sz_pt*2))
        pPr=hs._element.get_or_add_pPr()
        # Set line spacing only (before/after set at paragraph level in add_h)
        for old_sp in pPr.findall(qn('w:spacing')): pPr.remove(old_sp)
        spacing=OxmlElement('w:spacing'); pPr.insert(0,spacing)
        spacing.set(qn('w:line'),'440'); spacing.set(qn('w:lineRule'),'exact')
        if not pPr.findall(qn('w:outlineLvl')):
            ol=OxmlElement('w:outlineLvl'); ol.set(qn('w:val'),str(lvl-1)); pPr.append(ol)
        # Also fix the linked Char style (character style)
        try:
            cs=doc.styles[cname]
            crPr=cs._element.get_or_add_rPr(); crFonts=crPr.find(qn('w:rFonts'))
            if crFonts is None: crFonts=OxmlElement('w:rFonts'); crPr.insert(0,crFonts)
            for attr in ['w:asciiTheme','w:eastAsiaTheme','w:hAnsiTheme','w:cstheme']:
                try: del crFonts.attrib[qn(attr)]
                except: pass
            crFonts.set(qn('w:ascii'),cjk); crFonts.set(qn('w:hAnsi'),cjk)
            crFonts.set(qn('w:eastAsia'),cjk); crFonts.set(qn('w:cs'),cjk)
            crsz=crPr.find(qn('w:sz'))
            if crsz is None: crsz=OxmlElement('w:sz'); crPr.append(crsz)
            crsz.set(qn('w:val'),str(sz_pt*2))
            crszCs=crPr.find(qn('w:szCs'))
            if crszCs is None: crszCs=OxmlElement('w:szCs'); crPr.append(crszCs)
            crszCs.set(qn('w:val'),str(sz_pt*2))
        except: pass


def setup_toc_styles(doc):
    """Ensure TOC styles exist with correct formatting (Word built-in names: 'TOC 1','TOC 2','TOC 3')."""
    toc_specs=[('TOC 1',SONG,'0'),('TOC 2',SONG,'420'),('TOC 3',SONG,'840')]
    for name,cjk,indent in toc_specs:
        try:
            ts=doc.styles[name]
        except KeyError:
            ts=doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        rPr=ts._element.get_or_add_rPr(); rFonts=rPr.find(qn('w:rFonts'))
        if rFonts is None: rFonts=OxmlElement('w:rFonts'); rPr.insert(0,rFonts)
        for attr in ['w:asciiTheme','w:eastAsiaTheme','w:hAnsiTheme','w:cstheme']:
            try: del rFonts.attrib[qn(attr)]
            except: pass
        rFonts.set(qn('w:ascii'),TIMES); rFonts.set(qn('w:hAnsi'),TIMES)
        rFonts.set(qn('w:eastAsia'),cjk)
        sz=rPr.find(qn('w:sz'))
        if sz is None: sz=OxmlElement('w:sz'); rPr.append(sz)
        sz.set(qn('w:val'),'22')
        szCs=rPr.find(qn('w:szCs'))
        if szCs is None: szCs=OxmlElement('w:szCs'); rPr.append(szCs)
        szCs.set(qn('w:val'),'22')
        for tag in [qn('w:b'),qn('w:bCs')]:
            el=rPr.find(tag)
            if el is not None: rPr.remove(el)
        # basedOn Normal for proper inheritance
        based=ts._element.find(qn('w:basedOn'))
        if based is None: based=OxmlElement('w:basedOn'); ts._element.insert(0,based)
        based.set(qn('w:val'),'Normal')
        # Remove link to Char style if present
        link=ts._element.find(qn('w:link'))
        if link is not None: ts._element.remove(link)
        pPr=ts._element.get_or_add_pPr()
        for old_ind in pPr.findall(qn('w:ind')): pPr.remove(old_ind)
        ind_el=OxmlElement('w:ind')
        ind_el.set(qn('w:left'),indent); ind_el.set(qn('w:firstLine'),'0')
        pPr.append(ind_el)
        for old_sp in pPr.findall(qn('w:spacing')): pPr.remove(old_sp)
        sp=OxmlElement('w:spacing')
        sp.set(qn('w:line'),'360'); sp.set(qn('w:lineRule'),'auto')
        pPr.append(sp)


def add_h(doc, text, level=1):
    """Add heading using Word style + paragraph-level formatting (matching reference)."""
    if not text: return
    h=doc.add_heading(text,level=level)
    # Center special headings: 摘要/致谢/参考文献
    special=[chr(0x6458),chr(0x81F4),chr(0x53C2),chr(0x9644)]
    if any(text.strip().startswith(s) for s in special):
        h.alignment=WD_ALIGN_PARAGRAPH.CENTER
    # Also center chapter headings (第一章, 第二章, ...)
    if re.match(r'^第.+章', text.strip()):
        h.alignment=WD_ALIGN_PARAGRAPH.CENTER

    # Apply reference spacing at paragraph level (style is clean, all spacing here)
    buf={1:(361,100,0),2:(361,100,562),3:(181,50,964)}  # (before_twips, beforeLines, fl)
    if level in buf:
        b_twips, b_lines, fl = buf[level]
        pPr = h._p.get_or_add_pPr()
        for old_sp in pPr.findall(qn('w:spacing')): pPr.remove(old_sp)
        sp = OxmlElement('w:spacing'); pPr.insert(0, sp)
        sp.set(qn('w:before'), str(b_twips))
        sp.set(qn('w:beforeLines'), str(b_lines))
        sp.set(qn('w:after'), str(b_twips))
        sp.set(qn('w:afterLines'), str(b_lines))
        sp.set(qn('w:line'), '440')
        sp.set(qn('w:lineRule'), 'exact')
        for old_ind in pPr.findall(qn('w:ind')): pPr.remove(old_ind)
        ind_el = OxmlElement('w:ind')
        ind_el.set(qn('w:firstLine'), str(fl))
        if fl: ind_el.set(qn('w:firstLineChars'), str(fl*100//280))
        pPr.append(ind_el)
        # Set run font explicitly (prevent global override on numbers)
        for run in h.runs:
            run.font.size = Pt({1:16,2:14,3:12}[level])
            run.font.name = TIMES
            run.font.bold = True
            rPr = run._r.get_or_add_rPr()
            rf = rPr.find(qn('w:rFonts'))
            if rf is None: rf = OxmlElement('w:rFonts'); rPr.insert(0, rf)
            rf.set(qn('w:ascii'), HEI)
            rf.set(qn('w:hAnsi'), HEI)
            rf.set(qn('w:eastAsia'), HEI)
            rf.set(qn('w:cs'), HEI)

    return h


# ==== TABLE BUILDER (three-line table matching ref template) ====
def add_table(doc, headers, data, caption=None):
    """Add a three-line table (三线表) matching the reference template format:
    - Caption: 黑体 bold 10pt centered (表X-X ...)
    - Table: Normal Table style, center aligned, auto width
    - Borders: top sz=12, bottom sz=12, header-bottom sz=6, no other borders
    - Header: 黑体 bold, inherited sz (11pt), center, vertical center
    - Data: 宋体, inherited sz (11pt), center, vertical center
    - Cell margins: top=0, left=108dxa, bottom=0, right=108dxa
    """
    if not headers or not data: return

    # Table caption (黑体 bold 10pt, centered)
    if caption:
        cap = caption.strip()
        if cap:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(str(cap))
            set_font(r, cn=HEI, sz=Pt(10), bold=True)

    table = doc.add_table(rows=1+len(data), cols=len(headers))
    table.style = 'Normal Table'
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # Autofit to contents
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))

    # Table width: auto
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:w'), '0'); tblW.set(qn('w:type'), 'auto')
    tblPr.append(tblW)

    # Borders: only top + bottom (sz=12), all others none
    tblBorders = OxmlElement('w:tblBorders')
    for edge, val, sz in [('top','single','12'),('left','none','0'),
                          ('bottom','single','12'),('right','none','0'),
                          ('insideH','none','0'),('insideV','none','0')]:
        b = OxmlElement(f'w:{edge}')
        b.set(qn('w:val'), val); b.set(qn('w:sz'), sz)
        b.set(qn('w:space'), '0'); b.set(qn('w:color'), 'auto')
        tblBorders.append(b)
    tblPr.append(tblBorders)

    # Cell margins
    tblCellMar = OxmlElement('w:tblCellMar')
    for edge, w_val in [('top','0'),('left','108'),('bottom','0'),('right','108')]:
        m = OxmlElement(f'w:{edge}')
        m.set(qn('w:w'), w_val); m.set(qn('w:type'), 'dxa')
        tblCellMar.append(m)
    tblPr.append(tblCellMar)

    # Header row
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]; cell.text = str(h).strip()
        # Cell properties: vertical center + bottom border (sz=6)
        tcPr = cell._tc.get_or_add_tcPr()
        # Vertical center
        vAlign = OxmlElement('w:vAlign'); vAlign.set(qn('w:val'), 'center')
        tcPr.append(vAlign)
        # Bottom border for header row only
        tcBorders = OxmlElement('w:tcBorders')
        bb = OxmlElement('w:bottom')
        bb.set(qn('w:val'), 'single'); bb.set(qn('w:sz'), '6')
        bb.set(qn('w:space'), '0'); bb.set(qn('w:color'), 'auto')
        tcBorders.append(bb)
        tcPr.append(tcBorders)
        # Paragraph formatting
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            for r in p.runs: set_font(r, cn=SONG, sz=Pt(11), bold=True)

    # Data rows
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            if j >= len(headers): break
            cell = table.rows[i+1].cells[j]; cell.text = str(val).strip()
            # Cell properties: vertical center
            tcPr = cell._tc.get_or_add_tcPr()
            vAlign = OxmlElement('w:vAlign'); vAlign.set(qn('w:val'), 'center')
            tcPr.append(vAlign)
            # Paragraph formatting
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(0)
                for r in p.runs: set_font(r, cn=SONG, sz=Pt(11))

    doc.add_paragraph()


# ==== FIGURE/CHART BUILDER ====
def _chart_type(caption, headers):
    """Guess chart type from caption keywords and headers."""
    cap=caption.lower()
    if any(w in cap for w in ['占比','构成','比例','分布','份额']): return 'pie'
    if any(w in cap for w in ['趋势','变化','走势']): return 'line'
    if any(w in cap for w in ['对比','比较']): return 'bar'
    if len(headers)==2: return 'pie'  # category + value -> pie
    return 'bar'

def _add_figure(doc, caption, headers=None, data=None):
    """Add a figure: chart if data provided, else placeholder. Caption below."""
    import matplotlib
    matplotlib.use('Agg')
    matplotlib.rcParams['font.sans-serif'] = ['WenQuanYi Micro Hei','SimHei','DejaVu Sans']
    matplotlib.rcParams['axes.unicode_minus'] = False
    import matplotlib.pyplot as plt

    if headers and data:
        # Check if data has enough numeric values to chart
        numeric_count=0
        for row in data:
            v=row[1] if len(row)>1 else '0'
            try: float(str(v).replace('%','').strip()); numeric_count+=1
            except: pass
        if numeric_count<max(len(data)*0.5,2):
            print(f'Chart data not numeric ({numeric_count}/{len(data)}), rendering as table')
            add_table(doc,headers,data,caption=caption)
            return
        # Generate chart (with fallback to table)
        try:
            ctype=_chart_type(caption, headers)
            fig,ax=plt.subplots(figsize=(5,3.5))
            labels=[row[0] for row in data]; values=[]
            for row in data:
                v=row[1] if len(row)>1 else '0'
                try: values.append(float(str(v).replace('%','').strip()))
                except: values.append(0)
            if all(v==0 for v in values): raise ValueError('all zero')
            if ctype=='pie' and sum(values)>0:
                wedges,_,_=ax.pie(values,labels=labels,autopct='%1.1f%%',startangle=90)
                for t in ax.texts: t.set_fontsize(9)
            else:
                bars=ax.bar(range(len(labels)),values,color='#4472C4')
                ax.set_xticks(range(len(labels))); ax.set_xticklabels(labels,fontsize=8)
                ax.grid(True,axis='y',alpha=0.3)
            buf=io.BytesIO(); plt.tight_layout(); plt.savefig(buf,format='png',dpi=150); plt.close()
            p_img=doc.add_paragraph(); p_img.alignment=WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.keep_with_next=True
            r_img=p_img.add_run(); r_img.add_picture(buf,width=Inches(4.5))
        except Exception as e:
            print(f'Chart failed ({e}), falling back to table')
            plt.close('all')
            add_table(doc,headers,data,caption=caption)
            return
    else:
        # Placeholder
        p_ph=doc.add_paragraph(); p_ph.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r_ph=p_ph.add_run(chr(0x56FE)+' '+chr(0x7247)+' '+chr(0x5360)+chr(0x4F4D)+chr(0x7B26))
        set_font(r_ph,cn=SONG,sz=Pt(9)); r_ph.font.color.rgb=RGBColor(192,192,192)
        p_img=doc.add_paragraph(); p_img.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.keep_with_next=True

    # Caption
    useSong=chr(0x5B8B)+chr(0x4F53); useHei=chr(0x9ED1)+chr(0x4F53)
    p_cap=doc.add_paragraph(); p_cap.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r_cap=p_cap.add_run(strip_md(caption))
    set_font(r_cap,cn=useSong,sz=Pt(10))
    doc.add_paragraph()  # spacer


# ==== MAIN BUILDER ====
def build(config_path):
    with open(config_path,'r',encoding='utf-8') as f: cfg=json.load(f)

    try:
        base=os.path.dirname(os.path.abspath(__file__))
    except:
        base=os.path.dirname(os.path.abspath(sys.argv[0]))
    cover_path=os.path.join(base, chr(0x5C01)+chr(0x9762)+chr(0x6A21)+chr(0x677F)+'.docx')
    doc=Document(cover_path) if os.path.exists(cover_path) else Document()
    setup_styles(doc)
    sec=doc.sections[0]
    sec.page_width=Cm(21); sec.page_height=Cm(29.7)
    sec.top_margin=Cm(2.5); sec.bottom_margin=Cm(2.5)
    sec.left_margin=Cm(2.5); sec.right_margin=Cm(2.0)

    ci=cfg.get('cover_info',{}); ab=cfg.get('abstract',{})
    sections=cfg.get('sections',[]); refs=cfg.get('references',{})
    ack=cfg.get('acknowledgments',{})

    # ===== PAGE BREAK: cover -> TOC =====
    doc.add_page_break()

    # ===== TOC (real Word field) =====
    p_add(doc,TOC,cn=SONG,sz=Pt(22),bold=True,align=WD_ALIGN_PARAGRAPH.CENTER,line=360,before=480,after=120)
    pt=doc.add_paragraph(); pt.paragraph_format.line_spacing=1.0
    rt=pt.add_run(); _insert_field(rt._r,' TOC \\o "1-3" \\h \\u \\t "Heading 1,1,Heading 2,2,Heading 3,3" ')
    rn=pt.add_run(' '+TOC_TIP); set_font(rn,cn=SONG,sz=Pt(10))
    rn.font.color.rgb=RGBColor(128,128,128); _insert_field_end(rn._r)

    # ===== PAGE BREAK: TOC -> abstract =====
    doc.add_page_break()

    # ===== ABSTRACT =====
    add_h(doc,ABS,level=1)
    for line in ab.get('body','').split('\n'):
        line=strip_md(line).strip()
        if line: p_add(doc,line,cn=SONG,sz=Pt(12),line=500,fl=480)
    kw=ab.get('keywords','')
    pk=doc.add_paragraph(); pk.paragraph_format.line_spacing=500/240.0
    pk.paragraph_format.space_before=Pt(6); pk.paragraph_format.space_after=Pt(6)
    pk.paragraph_format.first_line_indent=Pt(24)
    r1=pk.add_run(KW); set_font(r1,cn=HEI,sz=Pt(12),bold=True)
    r2=pk.add_run(kw); set_font(r2,cn=SONG,sz=Pt(12))
    doc.add_page_break()

    # ===== PAPER TITLE (before Chapter 1) =====
    paper_title = ci.get('project_topic', '').strip()
    if paper_title:
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_title = p_title.add_run(paper_title)
        set_font(r_title, cn=HEI, sz=Pt(16), bold=True)

    # ===== BODY SECTIONS =====
    first_section=True
    for s in sections:
        sh=strip_md(s.get('heading',''))
        if sh:
            # Chapter headings (第X章) start on new page
            if re.match(r'^第.+章', sh):
                if not first_section:
                    doc.add_page_break()
                # Tiny spacer to prevent Word from suppressing before-spacing at page top
                sp=doc.add_paragraph(); sp.paragraph_format.space_before=Pt(0)
                sp.paragraph_format.space_after=Pt(0); sp.paragraph_format.line_spacing=Pt(6)
                sp.paragraph_format.line_spacing_rule=WD_LINE_SPACING.EXACTLY
                sp.add_run(' ').font.size=Pt(1)
            add_h(doc,sh,level=1)
        first_section=False

        items=s.get('content',[])
        seen_captions=set()  # dedup figure/table captions within a chapter
        i=0
        while i<len(items):
            item=items[i]; t=item.get('type','para'); txt=strip_md(item.get('text',''))
            if t=='heading':
                add_h(doc,txt,level=item.get('level',2))
                i+=1; continue
            # Figures (charts from data tables)
            fig_match=FIG_CAP.match(txt) if txt else None
            if fig_match and i+1<len(items):
                if txt in seen_captions:
                    # Skip duplicate figure caption AND its data table
                    j=i+1
                    while j<len(items):
                        nj=items[j].get('type','para'); nj_text=strip_md(items[j].get('text',''))
                        if nj=='para' and (is_md_table(nj_text) or is_table_sep(nj_text)):
                            j+=1
                        else: break
                    i=j; continue
                nt=items[i+1]; nt_text=strip_md(nt.get('text',''))
                if is_md_table(nt_text):
                    # Figure caption + data table → generate chart
                    tl=[nt_text]; j=i+2
                    while j<len(items):
                        nj=items[j].get('type','para'); nj_text=strip_md(items[j].get('text',''))
                        if nj=='para' and (is_md_table(nj_text) or is_table_sep(nj_text)):
                            tl.append(nj_text); j+=1
                        else: break
                    h,d=parse_table(tl)
                    if h and d:
                        seen_captions.add(txt)
                        _add_figure(doc,txt,headers=h,data=d)
                    i=j; continue
                else:
                    # Figure caption without data → placeholder
                    seen_captions.add(txt)
                    _add_figure(doc,txt)
                    i+=1; continue
            # Tables
            if txt and is_md_table(txt):
                tl=[txt]; j=i+1
                while j<len(items):
                    nt=items[j].get('type','para'); nt_text=strip_md(items[j].get('text',''))
                    if nt=='para' and (is_md_table(nt_text) or is_table_sep(nt_text)):
                        tl.append(nt_text); j+=1
                    else: break
                h,d=parse_table(tl)
                if h and d:
                    # Check if previous item is a caption (表X-X or 图X-X)
                    caption=None; is_fig=False
                    if i>0:
                        prev_item=items[i-1]; prev_txt=strip_md(prev_item.get('text',''))
                        if (TBL_CAP.match(prev_txt) or FIG_CAP.match(prev_txt)) and len(prev_txt)<=40:
                            caption=prev_txt
                            is_fig=bool(FIG_CAP.match(prev_txt))
                            # Remove the already-rendered caption paragraph
                            if doc.paragraphs and doc.paragraphs[-1].text.strip()==prev_txt:
                                p_el=doc.paragraphs[-1]._element; p_el.getparent().remove(p_el)
                    if is_fig:
                        _add_figure(doc,caption,headers=h,data=d)
                    else:
                        add_table(doc,h,d,caption=caption)
                i=j; continue
            # Body text — skip figure/table captions
            if txt and is_md_table(strip_md(items[i+1].get('text',''))) if i+1<len(items) else False:
                if TBL_CAP.match(txt) or FIG_CAP.match(txt): i+=1; continue
            # Skip standalone figure captions (already handled or duplicate)
            if txt and FIG_CAP.match(txt):
                if txt in seen_captions: i+=1; continue
                seen_captions.add(txt); i+=1; continue
            if txt: p_add(doc,txt,cn=SONG,sz=Pt(12),line=440,after=0,fl=480)
            i+=1

    # ===== PAGE BREAK -> REFERENCES =====
    doc.add_page_break()
    add_h(doc,REF,level=1)
    for entry in refs.get('entries',[]):
        txt=strip_md(entry).strip(); txt=re.sub(r'^(\[\d+\])\s+',r'\1',txt)
        if txt: p_add(doc,txt,cn=SONG,sz=Pt(12),line=360,after=0,left=480)

    # ===== PAGE BREAK -> ACKNOWLEDGMENTS =====
    doc.add_page_break()
    add_h(doc,ACK,level=1)
    for line in ack.get('body','').split('\n'):
        line=strip_md(line).strip()
        if line: p_add(doc,line,cn=SONG,sz=Pt(12),line=360,after=0,fl=480)

    # ===== SAVE + POST-PROCESS =====
    out=cfg.get('meta',{}).get('output_filename','/tmp/thesis.docx')
    doc.save(out)
    _fix_styles_xml(out)
    _add_page_setup(out)
    print(f'Saved: {out} ({len(doc.paragraphs)} paragraphs)')


# ==== TOC FIELD HELPERS ====
def _insert_field(r,instr):
    b=OxmlElement('w:fldChar'); b.set(qn('w:fldCharType'),'begin'); r.append(b)
    ie=OxmlElement('w:instrText'); ie.set(qn('xml:space'),'preserve'); ie.text=instr; r.append(ie)
    s=OxmlElement('w:fldChar'); s.set(qn('w:fldCharType'),'separate'); r.append(s)

def _insert_field_end(r):
    e=OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'),'end'); r.append(e)


# ==== POST-PROCESS: TOC styles ====
def _fix_styles_xml(path):
    with open(path,'rb') as f: pkg=f.read()
    zin=zipfile.ZipFile(io.BytesIO(pkg),'r'); zout_buf=io.BytesIO()
    zout=zipfile.ZipFile(zout_buf,'w',zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        blob=zin.read(item.filename)
        if item.filename=='word/styles.xml':
            root=etree.fromstring(blob)
            # Strip theme attrs from heading styles
            for s in list(root.findall(f'{{{W}}}style')):
                sid=s.get(f'{{{W}}}styleId','')
                sname=''
                name_e=s.find(f'{{{W}}}name')
                if name_e is not None: sname=name_e.get(f'{{{W}}}val','')
                # Match heading styles by name (python-docx uses numeric styleIds)
                if sname.lower().startswith('heading') or sid.startswith('Heading'):
                    rPr=s.find(f'{{{W}}}rPr')
                    if rPr is not None:
                        rf=rPr.find(f'{{{W}}}rFonts')
                        if rf is not None:
                            for attr in ['{'+W+'}asciiTheme','{'+W+'}eastAsiaTheme',
                                         '{'+W+'}hAnsiTheme','{'+W+'}cstheme']:
                                try: del rf.attrib[attr]
                                except: pass
            # Delete old TOC styles + Char styles, recreate fresh
            for s in list(root.findall(f'{{{W}}}style')):
                sid=s.get(f'{{{W}}}styleId','')
                if sid in ['TOC1','TOC1Char','TOC2','TOC2Char','TOC3','TOC3Char']:
                    root.remove(s)
            for sid,sname,cjk,indent in [('TOC1','TOC 1',HEI,'0'),('TOC2','TOC 2',HEI,'420'),('TOC3','TOC 3',HEI,'840')]:
                px=f'<w:style w:type="paragraph" w:styleId="{sid}" xmlns:w="{W}"><w:name w:val="{sname}"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:line="240" w:lineRule="auto"/><w:ind w:left="{indent}" w:firstLine="0"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="{cjk}"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>'
                root.append(etree.fromstring(px.encode()))
            # Register in latentStyles
            latent=root.find(f'{{{W}}}latentStyles')
            if latent is not None:
                for sid in ['TOC1','TOC2','TOC3']:
                    if not any(ls.get(f'{{{W}}}name')==sid for ls in latent):
                        lsd=etree.SubElement(latent,f'{{{W}}}lsdException')
                        lsd.set(f'{{{W}}}name',sid); lsd.set(f'{{{W}}}qFormat','1')
            blob=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        elif item.filename=='word/theme/theme1.xml':
            root=etree.fromstring(blob)
            A='http://schemas.openxmlformats.org/drawingml/2006/main'
            for fs in root.iter(f'{{{A}}}fontScheme'):
                for child in fs:
                    tag=child.tag.split('}')[1]
                    if 'Font' in tag:
                        ea=child.find(f'{{{A}}}ea')
                        if ea is None:
                            ea=etree.SubElement(child,f'{{{A}}}ea')
                        ea.set('typeface',SONG)
            blob=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        zout.writestr(item,blob)
    zin.close(); zout.close()
    with open(path,'wb') as f: f.write(zout_buf.getvalue())


# ==== POST-PROCESS: page setup, headers, footers ====
def _add_page_setup(path):
    hdr_text=SCHOOL+THESIS

    def _hdr(t):
        return(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               f'<w:hdr xmlns:w="{W}"><w:p>'
               f'<w:pPr><w:spacing w:line="240" w:lineRule="auto"/>'
               f'<w:pBdr><w:bottom w:val="single" w:color="auto" w:sz="4" w:space="0"/></w:pBdr>'
               f'<w:jc w:val="right"/></w:pPr>'
               f'<w:r><w:rPr><w:rFonts w:eastAsia="{SONG}"/><w:sz w:val="21"/></w:rPr>'
               f'<w:t xml:space="preserve">{t}</w:t></w:r></w:p></w:hdr>')

    _ftr=(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<w:ftr xmlns:w="{W}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
          f'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
          f'<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
          f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
          f'<w:r><w:t>1</w:t></w:r>'
          f'<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>')

    with open(path,'rb') as f: pkg=f.read()
    zin=zipfile.ZipFile(io.BytesIO(pkg),'r'); zout_buf=io.BytesIO()
    zout=zipfile.ZipFile(zout_buf,'w',zipfile.ZIP_DEFLATED)

    for item in zin.infolist():
        blob=zin.read(item.filename)
        if item.filename=='word/document.xml':
            root=etree.fromstring(blob); body=root.find(f'{{{W}}}body')
            elements=list(body)
            # Remove all existing sectPr
            for sp in list(body.iter(f'{{{W}}}sectPr')): sp.getparent().remove(sp)

            # Find TOC paragraph
            toc_idx=None
            for i,el in enumerate(elements):
                texts=''.join(t.text or '' for t in el.iter(f'{{{W}}}t'))
                if TOC in texts and toc_idx is None: toc_idx=i

            # Front matter section before TOC
            if toc_idx and toc_idx>0:
                prev=elements[toc_idx-1]
                pPr=prev.find(f'{{{W}}}pPr')
                if pPr is None: pPr=etree.Element(f'{{{W}}}pPr'); prev.insert(0,pPr)
                fm=etree.SubElement(pPr,f'{{{W}}}sectPr')
                etree.SubElement(fm,f'{{{W}}}type').set(f'{{{W}}}val','nextPage')
                sz=etree.SubElement(fm,f'{{{W}}}pgSz')
                sz.set(f'{{{W}}}w','11906'); sz.set(f'{{{W}}}h','16838')
                pm=etree.SubElement(fm,f'{{{W}}}pgMar')
                for a in['top','bottom','left']: pm.set(f'{{{W}}}{a}','1418')
                pm.set(f'{{{W}}}right','1134')
                pm.set(f'{{{W}}}header','851'); pm.set(f'{{{W}}}footer','992')

            # Body section (from TOC onwards)
            bs=etree.SubElement(body,f'{{{W}}}sectPr')
            sz=etree.SubElement(bs,f'{{{W}}}pgSz')
            sz.set(f'{{{W}}}w','11906'); sz.set(f'{{{W}}}h','16838')
            pm=etree.SubElement(bs,f'{{{W}}}pgMar')
            for a in['top','bottom','left']: pm.set(f'{{{W}}}{a}','1418')
            pm.set(f'{{{W}}}right','1134')
            pm.set(f'{{{W}}}header','851'); pm.set(f'{{{W}}}footer','992')
            pn=etree.SubElement(bs,f'{{{W}}}pgNumType')
            pn.set(f'{{{W}}}fmt','decimal')
            for rid,typ in[('rIdHdrOdd','default'),('rIdHdrEven','even'),
                           ('rIdFtrOdd','default'),('rIdFtrEven','even')]:
                tag='headerReference'if'Hdr'in rid else'footerReference'
                r=etree.SubElement(bs,f'{{{W}}}{tag}')
                r.set(f'{{{R}}}id',rid); r.set(f'{{{W}}}type',typ)
            blob=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)

        elif item.filename=='word/settings.xml':
            root=etree.fromstring(blob)
            if root.find(f'{{{W}}}evenAndOddHeaders')is None:
                etree.SubElement(root,f'{{{W}}}evenAndOddHeaders')
            blob=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)

        elif item.filename=='[Content_Types].xml':
            root=etree.fromstring(blob)
            existing={o.get('PartName')for o in root.findall('{http://schemas.openxmlformats.org/package/2006/content-types}Override')}
            CT='http://schemas.openxmlformats.org/package/2006/content-types'
            for pn,ct in[
                ('/word/header1.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'),
                ('/word/header2.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'),
                ('/word/footer1.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'),
                ('/word/footer2.xml','application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'),
            ]:
                if pn not in existing:
                    ov=etree.SubElement(root,f'{{{CT}}}Override')
                    ov.set('PartName',pn); ov.set('ContentType',ct)
            blob=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)

        elif item.filename=='word/_rels/document.xml.rels':
            rels=etree.fromstring(blob)
            existing={r.get('Id')for r in rels}
            for rid,rtype,target in[
                ('rIdHdrOdd','header','header1.xml'),('rIdHdrEven','header','header2.xml'),
                ('rIdFtrOdd','footer','footer1.xml'),('rIdFtrEven','footer','footer2.xml'),
            ]:
                if rid not in existing:
                    rel=etree.SubElement(rels,'Relationship')
                    rel.set('Id',rid); rel.set('Target',target)
                    rel.set('Type',f'http://schemas.openxmlformats.org/officeDocument/2006/relationships/{rtype}')
            blob=etree.tostring(rels,xml_declaration=True,encoding='UTF-8',standalone=True)

        zout.writestr(item,blob)

    zout.writestr('word/header1.xml',_hdr(hdr_text).encode('utf-8'))
    zout.writestr('word/header2.xml',_hdr(hdr_text).encode('utf-8'))
    zout.writestr('word/footer1.xml',_ftr.encode('utf-8'))
    zout.writestr('word/footer2.xml',_ftr.encode('utf-8'))

    zin.close(); zout.close()
    with open(path,'wb') as f: f.write(zout_buf.getvalue())


if __name__=='__main__':
    if len(sys.argv)<2: print('Usage: python thesis_gen.py config.json'); sys.exit(1)
    build(sys.argv[1])
