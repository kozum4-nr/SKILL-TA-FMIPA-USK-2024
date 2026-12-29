#!/usr/bin/env python3
"""Generate reports; audit OOXML without modifying source; export PDF locally."""
import argparse, json, shutil, subprocess, tempfile, zipfile, re
from citations import CitationContext, italic_runs
from pathlib import Path
from lxml import etree
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
from docx.shared import Cm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
PROFILE = json.loads((ROOT/'config/fmipa-usk-2024.json').read_text(encoding='utf-8'))
PROFILES = {'ta-proposal-tesis': 'fmipa-usk-2024.json', 'magang-kkp': 'magang-kkp.json'}

def load_profile(name):
    if name not in PROFILES: raise ValueError('Profil tidak dikenal: '+name)
    return json.loads((ROOT/'config'/PROFILES[name]).read_text(encoding='utf-8'))
FONT = 'Times New Roman'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS = {'w': W}

def el(tag, **attrs):
    x=OxmlElement('w:'+tag)
    for k,v in attrs.items(): x.set(qn('w:'+k),str(v))
    return x

def fonts(root):
    # Eliminate theme overrides, including East Asian and complex script fonts.
    for f in root.iter(qn('w:rFonts')):
        for k in list(f.attrib):
            if k.rsplit('}',1)[-1].lower().endswith('theme'): del f.attrib[k]
        for k in ('ascii','hAnsi','eastAsia','cs'): f.set(qn('w:'+k),FONT)

def setup(d):
    for s in d.styles:
        if s.type not in (1,2,3): continue
        s.font.name=FONT; s.font.color.rgb=RGBColor(0,0,0)
    n=d.styles['Normal']; n.font.size=Pt(12)
    n.paragraph_format.line_spacing=1.5; n.paragraph_format.first_line_indent=Cm(1.25)
    n.paragraph_format.alignment=A.JUSTIFY; n.paragraph_format.space_after=Pt(0)
    for level in range(1,4):
        s=d.styles[f'Heading {level}']; s.font.size=Pt(14 if level==1 else 12);s.font.bold=True
        p=s.paragraph_format;p.first_line_indent=Cm(0);p.line_spacing=1;p.keep_with_next=True
        p.alignment=A.CENTER if level==1 else A.LEFT;p.space_before=Pt(0 if level==1 else 18 if level==2 else 9);p.space_after=Pt(18 if level==1 else 6)
    for name in ('Caption','Footer','Header'):
        s=d.styles[name];s.font.size=Pt(12);s.font.bold=False;s.font.italic=False
        s.paragraph_format.first_line_indent=Cm(0);s.paragraph_format.line_spacing=1
    for i in range(1,10):
        name=f'TOC {i}'
        if name not in d.styles: d.styles.add_style(name,1)
        s=d.styles[name];s.font.name=FONT;s.font.size=Pt(12);s.paragraph_format.line_spacing=1;s.paragraph_format.first_line_indent=Cm(0)
    for name in ('Front Matter','Cover Text','Back Matter','Appendix Title'):
        s=d.styles.add_style(name,1);s.base_style=n;s.font.name=FONT;s.paragraph_format.first_line_indent=Cm(0);s.paragraph_format.alignment=A.CENTER
    d.styles['Front Matter'].font.bold=True;d.styles['Front Matter'].font.size=Pt(14)
    d.styles['Cover Text'].paragraph_format.line_spacing=1
    for name in ('Back Matter','Appendix Title'):
        t=d.styles[name];t.font.bold=True;t.font.size=Pt(12 if name=='Appendix Title' else 14);t.paragraph_format.keep_with_next=True
    d.styles['Appendix Title'].paragraph_format.alignment=A.LEFT
    for s in d.sections:
        s.page_height=Cm(29.7);s.page_width=Cm(21);s.left_margin=Cm(3.5);s.right_margin=Cm(3);s.top_margin=Cm(3);s.bottom_margin=Cm(3);s.footer_distance=Cm(2)

def field(p,instruction,cached=''):
    p.add_run()._r.append(el('fldChar',fldCharType='begin',dirty='true'))
    i=el('instrText');i.set(qn('xml:space'),'preserve');i.text=' '+instruction+' ';p.add_run()._r.append(i)
    p.add_run()._r.append(el('fldChar',fldCharType='separate'));p.add_run(cached);p.add_run()._r.append(el('fldChar',fldCharType='end'))

def page_number(s,fmt,start=None,visible=True,align=A.CENTER):
    s.footer.is_linked_to_previous=False
    p=s.footer.paragraphs[0];p.alignment=align;p.paragraph_format.first_line_indent=Cm(0)
    x=s._sectPr.find(qn('w:pgNumType'))
    if x is None: x=el('pgNumType');s._sectPr.insert_element_before(x,'w:cols','w:formProt','w:vAlign','w:titlePg','w:docGrid')
    x.set(qn('w:fmt'),fmt);x.attrib.pop(qn('w:start'),None)
    if start is not None:x.set(qn('w:start'),str(start))
    if visible:field(p,'PAGE')

def numbering(d,chapter_fmt):
    root=d.part.numbering_part.element
    aid=max([int(x.get(qn('w:abstractNumId'))) for x in root.findall(qn('w:abstractNum'))]+[-1])+1
    nid=max([int(x.get(qn('w:numId'))) for x in root.findall(qn('w:num'))]+[0])+1
    ab=el('abstractNum',abstractNumId=aid);ab.append(el('multiLevelType',val='multilevel'))
    for i,pattern in enumerate(('BAB %1','%1.%2','%1.%2.%3')):
        lvl=el('lvl',ilvl=i);lvl.append(el('start',val=1));lvl.append(el('numFmt',val=chapter_fmt if i==0 else 'decimal'))
        lvl.append(el('pStyle',val=f'Heading{i+1}'))
        if i>0:lvl.append(el('isLgl'))
        lvl.append(el('suff',val='space'));lvl.append(el('lvlText',val=pattern));lvl.append(el('lvlJc',val='center' if i==0 else 'left'))
        rp=el('rPr');rp.append(el('rFonts',ascii=FONT,hAnsi=FONT,eastAsia=FONT,cs=FONT));lvl.append(rp);ab.append(lvl)
    first=root.find(qn('w:num'));root.insert(list(root).index(first),ab) if first is not None else root.append(ab)
    num=el('num',numId=nid);num.append(el('abstractNumId',val=aid));root.append(num)
    return nid

def heading(d,title,level,nid,newpage=False):
    p=d.add_paragraph(('\n'+title.upper()) if level==1 else title.upper() if level==2 else title,style=f'Heading {level}');p.paragraph_format.page_break_before=newpage
    rpr=el('rPr');rpr.append(el('rFonts',ascii=FONT,hAnsi=FONT,eastAsia=FONT,cs=FONT));p._p.get_or_add_pPr().append(rpr)
    np=p._p.get_or_add_pPr().get_or_add_numPr();np.get_or_add_ilvl().val=level-1;np.get_or_add_numId().val=nid
    return p

def diploma_name(name):
    roman={'I':'1','II':'2','III':'3','IV':'4'}
    return re.sub(r'\b(?:D(?:iploma)?[ -]*)(IV|III|II|I|[1-4])\b',lambda m:'D'+roman.get(m.group(1).upper(),m.group(1)),name,flags=re.I)

def cover(d,data):
    def line(t,sz=14,bold=True,space=10):
        p=d.add_paragraph(t,style='Cover Text');p.paragraph_format.space_after=Pt(space);r=p.runs[0];r.font.size=Pt(sz);r.bold=bold;return p
    line(data['title'].upper(),18,True,28).paragraph_format.space_before=Pt(36);line(data.get('document_type','PROPOSAL PROYEK AKHIR').upper(),16,True,24)
    if data.get('purpose'):line(data['purpose'],12,False,24)
    line('Oleh:',14,False);line(data['author'].upper());line(data['student_id'])
    p=d.add_paragraph(style='Cover Text');p.add_run().add_picture(str(ROOT/'assets/logo-usk.png'),width=Cm(3.8));p.paragraph_format.space_before=Pt(10);p.paragraph_format.space_after=Pt(18)
    for key in ('program','department','faculty','university','year'):
        if data.get(key):
            p=line((diploma_name(str(data[key])) if key=='program' else str(data[key])).upper(),14,True,2)
            if key=='program':p.paragraph_format.space_before=Pt(96)

def create(src,dst):
    data=json.loads(Path(src).read_text(encoding='utf-8'));d=Document();setup(d);ctx=CitationContext(data)
    def para(t):
        p=d.add_paragraph();ctx.write(p,t);return p
    def named(title,style='Front Matter',newpage=False):
        p=d.add_paragraph(title,style=style);p.paragraph_format.page_break_before=newpage
        if title:field(p,'TC "'+title.replace('"','')+'" \\l 1')
        return p
    def toc_field(code):
        p=d.add_paragraph(style='TOC 1');field(p,code,'Perbarui field di Word (F9).')
    kind=data.get('report_kind','proposal')
    if kind not in ('proposal','final'):raise ValueError('report_kind: proposal/final')
    if kind=='final':
        headings={x['title'].upper() for x in data.get('front_matter',[])}
        if not {'PERNYATAAN BEBAS PLAGIASI','ABSTRAK','ABSTRACT'}<=headings:raise ValueError('Laporan akhir memerlukan pernyataan bebas plagiasi dan abstrak ID/EN yang diberikan pengguna')
    for item in data.get('front_matter',[]):
        if item['title'].upper() in ('ABSTRAK','ABSTRACT') and sum(len(t.split()) for t in item.get('paragraphs',[]))>250:raise ValueError('Abstrak maksimum 250 kata')
    def iter_blocks():
        for ch in data['chapters']:
            yield ch
            for sec in ch.get('sections',[]):
                yield sec
                yield from sec.get('subsections',[])
    table_count=sum(len(x.get('tables',[])) for x in iter_blocks())
    figure_count=sum(len(x.get('figures',[])) for x in iter_blocks())
    level=data.get('program_level')
    if level not in ('diploma','sarjana','magister'):raise ValueError('program_level wajib: diploma/sarjana/magister')
    chapter_fmt='upperRoman'
    front_fmt=data.get('front_page_format','lowerRoman')
    if front_fmt not in ('decimal','lowerRoman'):raise ValueError('front_page_format tidak valid')
    nid=numbering(d,chapter_fmt)
    if kind=='final':
        cover(d,data);page_number(d.sections[0],front_fmt,1,False); d.add_section()
    cover(d,data);page_number(d.sections[-1],front_fmt,1,False)
    field(d.paragraphs[-1],r'TC "Halaman Judul" \l 1')
    for item in data.get('approval_pages',[]):
        s=d.add_section();page_number(s,front_fmt,visible=False);named(item['title'])
        for t in item.get('paragraphs',[]):para(t)
    front=d.add_section();page_number(front,front_fmt,align=A.CENTER)
    for i,item in enumerate(data.get('front_matter',[])):
        p=named(item['title'],newpage=i>0)
        for t in item.get('paragraphs',[]):
            p=para(t)
            if item['title'].upper() in ('ABSTRAK','ABSTRACT'):p.paragraph_format.line_spacing=1
    p=named('DAFTAR ISI',newpage=bool(data.get('front_matter')))
    toc_field(r'TOC \o "1-3" \f \h \z')
    for title,label,count in [('DAFTAR TABEL','Tabel',table_count),('DAFTAR GAMBAR','Gambar',figure_count),('DAFTAR LAMPIRAN','Lampiran',len(data.get('appendices',[])))]:
        if label=='Lampiran' and data.get('abbreviation_list'):
            named('DAFTAR SINGKATAN',newpage=True)
            for abbr,meaning in data['abbreviation_list'].items():para(abbr+' — '+meaning)
        if count>2 or (label=='Lampiran' and count>1) or (count and data.get('include_all_lists')):
            named(title,newpage=True);toc_field(r'TOC \h \z \c "'+label+'"')
    main=d.add_section();page_number(main,'decimal',1,align=A.RIGHT)
    def body(items,chapter):
        for t in items.get('paragraphs',[]):para(t)
        for table in items.get('tables',[]):
            cap=d.add_paragraph(style='Caption');cap.alignment=A.CENTER;cap.paragraph_format.keep_with_next=True
            cap.add_run(f'Tabel {chapter}.');field(cap,r'SEQ Tabel \s 1');ctx.write(cap,'. '+table['caption'].rstrip('.'))
            if len(table['caption'])>75:cap.alignment=A.LEFT
            headers=table['headers'];tb=d.add_table(rows=1,cols=len(headers));tb.style='Table Grid';tb.rows[0]._tr.get_or_add_trPr().append(el('tblHeader'))
            for row,values in [(tb.rows[0],headers)]+[(tb.add_row(),v) for v in table['rows']]:
                if len(values)!=len(headers):raise ValueError('Jumlah kolom tabel tidak konsisten')
                for cell,value in zip(row.cells,values):
                    cell.text=str(value);p=cell.paragraphs[0];p.paragraph_format.first_line_indent=Cm(0);p.paragraph_format.line_spacing=1
            if table.get('source'):
                p=para(table['source']);p.paragraph_format.first_line_indent=Cm(0);p.paragraph_format.line_spacing=1;p.runs[0].font.size=Pt(10)
        for fig in items.get('figures',[]):
            path=(Path(src).resolve().parent/fig['path']).resolve()
            if not path.is_file():raise ValueError('Gambar tidak ditemukan: '+str(path))
            p=d.add_paragraph();p.alignment=A.CENTER;p.paragraph_format.first_line_indent=Cm(0);p.paragraph_format.keep_with_next=True
            sh=p.add_run().add_picture(str(path),width=Cm(min(float(fig.get('width_cm',14.5)),14.5)))
            if sh.height>Cm(19):
                ratio=Cm(19)/sh.height;sh.width=int(sh.width*ratio);sh.height=Cm(19)
            cap=d.add_paragraph(style='Caption');cap.alignment=A.LEFT if len(fig['caption'])>75 else A.CENTER
            cap.add_run(f'Gambar {chapter}.');field(cap,r'SEQ Gambar \s 1');ctx.write(cap,'. '+fig['caption'].rstrip('.')+(' ('+fig['source']+')' if fig.get('source') else ''))
    for i,ch in enumerate(data['chapters'],1):
        heading(d,ch['title'],1,nid,i>1);body(ch,i)
        for sec in ch.get('sections',[]):
            heading(d,sec['title'],2,nid);body(sec,i)
            for sub in sec.get('subsections',[]):heading(d,sub['title'],3,nid);body(sub,i)
    if ctx.refs:
        named('DAFTAR KEPUSTAKAAN','Back Matter',True);ctx.bibliography(d)
    for app_no,app in enumerate(data.get('appendices',[]),1):
        p=named('','Appendix Title',True);p.add_run('Lampiran ');field(p,'SEQ Lampiran');ctx.write(p,'. '+app['title']);field(p,'TC "Lampiran '+str(app_no)+'. '+app['title'].replace('"','')+'" \\l 1')
        for t in app.get('paragraphs',[]):para(t)
    if data.get('biodata'):
        named('BIODATA','Back Matter',True)
        for t in data['biodata']:para(t)
    d.settings.element.append(el('updateFields',val='true'))
    for part in d.part.package.parts:
        if hasattr(part,'element'):fonts(part.element)
    # Normalize opaque OOXML parts (e.g. stylesWithEffects) as well.
    import io
    buf=io.BytesIO();d.save(buf);buf.seek(0)
    with zipfile.ZipFile(buf) as source, zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as target:
        for item in source.infolist():
            payload=source.read(item.filename)
            if item.filename.startswith('word/') and item.filename.endswith('.xml'):
                root=etree.fromstring(payload);fonts(root)
                if item.filename.startswith('word/theme/'):
                    for node in root.xpath('//*[local-name()="latin" or local-name()="ea" or local-name()="cs" or local-name()="font"]'):
                        if 'typeface' in node.attrib:node.set('typeface',FONT)
                payload=etree.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
            target.writestr(item,payload)

def edit_font(src,dst):
    # Preserve every ZIP entry and only normalize existing run-font attributes.
    # Reject signatures, protection, and external active content; do not rebuild DOCX.
    import hashlib
    with zipfile.ZipFile(src) as source:
        names=source.namelist()
        if any(x.startswith('_xmlsignatures/') or 'vbaProject' in x for x in names):raise ValueError('Dokumen bertanda tangan atau mengandung macro; hentikan')
        settings=etree.fromstring(source.read('word/settings.xml'))
        if settings.find(qn('w:documentProtection')) is not None:raise ValueError('Dokumen memiliki proteksi; hentikan')
        with zipfile.ZipFile(dst,'x',zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                payload=source.read(item.filename)
                if item.filename.startswith('word/') and item.filename.endswith('.xml') and not item.filename.startswith('word/fontTable'):
                    root=etree.fromstring(payload)
                    before=etree.tostring(root)
                    fonts(root)
                    if item.filename.startswith('word/theme/'):
                        for node in root.xpath('//*[local-name()="latin" or local-name()="ea" or local-name()="cs" or local-name()="font"]'):
                            if 'typeface' in node.attrib:node.set('typeface',FONT)
                    if etree.tostring(root)!=before:payload=etree.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
                target.writestr(item,payload)
    return audit(dst)

def audit(path,profile_name='ta-proposal-tesis'):
    profile=load_profile(profile_name)
    d=Document(path);sections=[];violations=[]
    for i,s in enumerate(d.sections):
        margins={k:round(getattr(s,k+'_margin').cm,2) for k in ('left','right','top','bottom')};pn=s._sectPr.find(qn('w:pgNumType'))
        sections.append({'index':i,'margin_cm':margins,'page_format':pn.get(qn('w:fmt')) if pn is not None else None})
        if margins!=profile['margin_cm']:violations.append(f'Margin section {i}: {margins}')
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.startswith('word/') or not name.endswith('.xml') or name.startswith(('word/theme/','word/fontTable')):continue
            root=etree.fromstring(z.read(name));bad=set()
            for f in root.findall('.//w:rFonts',NS):
                for k,v in f.attrib.items():
                    key=k.rsplit('}',1)[-1];
                    if key in ('ascii','hAnsi','eastAsia','cs') and v!=FONT:bad.add(v)
                    elif key.lower().endswith('theme'):bad.add('theme:'+v)
            if bad:violations.append(f'{name}: other/indirect fonts {sorted(bad)}')
    return {'sections':sections,'headings':[p.text for p in d.paragraphs if p.style.name.startswith('Heading')],'tables':len(d.tables),'violations':violations,'warnings':['Audit struktural saja; periksa font aktual PDF, field, gambar, dan layout secara visual.']}

def render(src,dst):
    exe=shutil.which('libreoffice') or shutil.which('soffice')
    if not exe:raise RuntimeError('LibreOffice tidak tersedia; gunakan Word untuk refresh seluruh field dan ekspor PDF.')
    if shutil.which('fc-match'):
        actual=subprocess.check_output(['fc-match','-f','%{family}',FONT],text=True).strip()
        if FONT.lower() not in actual.lower():raise RuntimeError(f'Times New Roman tidak tersedia (fallback: {actual}); ekspor dibatalkan.')
    with tempfile.TemporaryDirectory() as tmp:
        r=subprocess.run([exe,'-env:UserInstallation='+Path(tmp,'lo').as_uri(),'--headless','--convert-to','pdf','--outdir',tmp,str(Path(src).resolve())],capture_output=True,text=True,timeout=120)
        p=Path(tmp)/(Path(src).stem+'.pdf')
        if r.returncode or not p.exists():raise RuntimeError(r.stdout+' '+r.stderr)
        shutil.copyfile(p,dst)

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('command',choices=['create','audit','render','edit-font']);p.add_argument('--input',required=True);p.add_argument('--output');p.add_argument('--profile',choices=list(PROFILES),default='ta-proposal-tesis');a=p.parse_args()
    if a.command=='audit':print(json.dumps(audit(a.input,profile_name=a.profile),ensure_ascii=False,indent=2))
    else:
        if not a.output:p.error('--output wajib')
        if Path(a.input).resolve()==Path(a.output).resolve() or Path(a.output).exists():p.error('Output sudah ada atau sama dengan input; gunakan nama baru')
        if a.command=='edit-font':print(json.dumps(edit_font(a.input,a.output),ensure_ascii=False,indent=2))
        else:
            if a.command=='create' and a.profile!='ta-proposal-tesis':p.error('Generator KKP belum diimplementasikan; gunakan audit --profile magang-kkp dan pemeriksaan manual')
            (create if a.command=='create' else render)(a.input,a.output)
