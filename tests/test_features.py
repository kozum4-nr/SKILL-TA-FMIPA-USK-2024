import json,sys,zipfile,subprocess,hashlib
from pathlib import Path
from docx import Document
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
from citations import CitationContext,citation,validate,italic_runs
from integrations import stop_slop,word_config,chen
from report import create,edit_font
from docx.shared import Pt
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
def data():
    d=json.loads((ROOT/'assets/example-report.json').read_text(encoding='utf-8'))
    d['foreign_terms']=['waterfall','web service','ERD','et al.'];d['abbreviations']=['ERD','API','UML']
    d['references']=[{'id':'a','authors':[{'family':'Contoh','initials':'A.'},{'family':'Uji','initials':'B.'},{'family':'Tes','initials':'C.'}],'year':'2024','title':'Data sintetis untuk uji','type':'journal','journal':'Jurnal Simulasi','volume':'1','issue':'2','pages':'1–3'}]
    d['chapters'][0]['sections'][0]['paragraphs']=['Model waterfall dan web service menggunakan ERD, API, UML [[cite:a]]. [[narr:a]] menguji data sintetis.']
    d['chapters'][1]['sections'][0]['tables']*=3
    d['chapters'][1]['sections'][0]['figures']=[{'path':str(ROOT/'assets/logo-usk.png'),'caption':f'Gambar uji {i}','width_cm':3} for i in range(1,4)]
    d['appendices']=[{'title':'Data uji','paragraphs':['Data sintetis.']},{'title':'Catatan uji','paragraphs':['Catatan sintetis.']}]
    d['abbreviation_list']={'ERD':'Entity Relationship Diagram'}
    return d

def test_citation_format(tmp_path):
    d=Document();p=d.add_paragraph();ctx=CitationContext(data());ctx.write(p,'Model waterfall, ERD, API. [[cite:a]]')
    assert p.text=='Model waterfall, ERD, API. (Contoh et al., 2024)'
    assert [r.text for r in p.runs if r.italic]==['waterfall','et al.']
    p=d.add_paragraph();italic_runs(p,'et.al dan ERD',[],['ERD']);assert p.text=='et al. dan ERD'
    assert citation({'authors':[{'family':'Kim'},{'family':'Lee'}],'year':'2002'})=='(Kim and Lee, 2002)'

def test_lists_references_figures(tmp_path):
    inp=tmp_path/'in.json';inp.write_text(json.dumps(data()),encoding='utf-8');out=tmp_path/'out.docx';create(inp,out)
    d=Document(out);assert len(d.tables)==3 and len(d.inline_shapes)==4
    assert all(any(t in p.text for p in d.paragraphs) for t in ['DAFTAR TABEL','DAFTAR GAMBAR','DAFTAR LAMPIRAN','DAFTAR KEPUSTAKAAN','DAFTAR SINGKATAN'])
    assert any(p.paragraph_format.first_line_indent and p.paragraph_format.first_line_indent.cm<0 for p in d.paragraphs)
    with zipfile.ZipFile(out) as z:
        root=etree.fromstring(z.read('word/document.xml'));codes=root.xpath('//w:instrText/text()',namespaces=NS)
        assert any('TC "Halaman Judul"' in x for x in codes)
        assert all(any('TOC' in x and label in x for x in codes) for label in ['Tabel','Gambar','Lampiran'])

def test_unknown_citation(tmp_path):
    p=Document().add_paragraph();ctx=CitationContext(data())
    try:ctx.write(p,'[[cite:missing]]')
    except ValueError:pass
    else:raise AssertionError('Missing citation accepted')

def test_safe_edit(tmp_path):
    d=Document();d.add_paragraph('teks asli').runs[0].font.name='Calibri';src=tmp_path/'source.docx';d.save(src);before=src.read_bytes();out=tmp_path/'edited.docx'
    edit_font(src,out);assert src.read_bytes()==before
    assert Document(out).paragraphs[0].text=='teks asli'
    assert Document(out).paragraphs[0].runs[0].font.name=='Times New Roman'

def test_style_review(tmp_path):
    t='Di era digital saat ini ERD digunakan (Contoh, 2024).'
    assert stop_slop(t)[0]['type']=='pembuka umum' and '(Contoh, 2024)' in t

def test_word_local_config(tmp_path):
    exe=tmp_path/'word-mcp-live.exe';exe.touch();c=word_config(exe)
    assert c['mcpServers']['word']['env']['MCP_TRANSPORT']=='stdio'
    assert c['mcpServers']['word']['env']['MCP_HOST']=='127.0.0.1'

def test_chen_confirmation(tmp_path):
    try:chen(tmp_path,tmp_path/'model.json',tmp_path/'out','test',False)
    except ValueError:pass
    else:raise AssertionError('No confirmation gate')

def test_chen_fonts(tmp_path):
    from integrations import normalize_chen_fonts
    draw=tmp_path/'test.drawio';svg=tmp_path/'test.svg'
    draw.write_text('<mxfile><diagram><mxGraphModel><root><mxCell id="1" vertex="1" style="shape=ellipse;fontFamily=Arial;" value="A"/></root></mxGraphModel></diagram></mxfile>')
    svg.write_text('<svg><text font-family="Arial">A</text></svg>')
    normalize_chen_fonts(draw,svg)
    assert 'fontFamily=Times New Roman;' in draw.read_text()
    assert 'font-family="Times New Roman"' in svg.read_text()
    assert 'value="A"' in draw.read_text()

def test_bibliography_punctuation(tmp_path):
    from citations import bibliography_parts
    r=data()['references'][0]
    t=''.join(s for s,_ in bibliography_parts(r))
    assert 'C..' not in t
    assert 'C. (2024).' in t

def test_final_required_front_matter(tmp_path):
    d=data();d['report_kind']='final'
    inp=tmp_path/'in.json';inp.write_text(json.dumps(d),encoding='utf-8')
    try:create(inp,tmp_path/'out.docx')
    except ValueError as e:assert 'abstrak' in str(e)
    else:raise AssertionError('Final missing required front matter')

def test_final_document(tmp_path):
    d=data();d['report_kind']='final'
    d['front_matter']=[
      {'title':'PERNYATAAN BEBAS PLAGIASI','paragraphs':['Contoh sintetis.']},
      {'title':'ABSTRAK','paragraphs':['Contoh abstrak.']},
      {'title':'ABSTRACT','paragraphs':['Synthetic abstract.']},
      *d['front_matter']]
    inp=tmp_path/'in.json';inp.write_text(json.dumps(d),encoding='utf-8')
    out=tmp_path/'final.docx';create(inp,out)
    doc=Document(out)
    assert len(doc.inline_shapes)==5
    assert all(any(p.text==t for p in doc.paragraphs) for t in ['ABSTRAK','ABSTRACT','PERNYATAAN BEBAS PLAGIASI'])
