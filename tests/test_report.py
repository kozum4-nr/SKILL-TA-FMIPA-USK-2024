import json, subprocess, sys, zipfile
from pathlib import Path
from docx import Document
from lxml import etree
ROOT=Path(__file__).resolve().parents[1]
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
def run(*args):
    return subprocess.check_output([sys.executable,str(ROOT/'scripts/report.py'),*map(str,args)],text=True)
def test_create(tmp_path):
    out=tmp_path/'test.docx';run('create','--input',ROOT/'assets/example-report.json','--output',out);d=Document(out)
    assert len(d.sections)==4
    assert abs(d.sections[0].left_margin.cm-3.5)<0.02
    assert len(d.inline_shapes)==1
    assert len(d.tables)==1
    assert any('D3 MANAJEMEN INFORMATIKA' in p.text for p in d.paragraphs)
    assert json.loads(run('audit','--input',out))['violations']==[]
    with zipfile.ZipFile(out) as z:
        n=etree.fromstring(z.read('word/numbering.xml'));assert n.xpath('//w:lvl[w:lvlText/@w:val="BAB %1"]/w:numFmt/@w:val',namespaces=NS)==['upperRoman']
        assert n.xpath('//w:lvlText[@w:val="%1.%2.%3"]',namespaces=NS)
        doc=etree.fromstring(z.read('word/document.xml'));assert doc.xpath('//w:pgNumType/@w:fmt',namespaces=NS)==['lowerRoman','lowerRoman','lowerRoman','decimal']
        assert doc.xpath('//w:tblHeader',namespaces=NS)
        assert any('TOC' in t for t in doc.xpath('//w:instrText/text()',namespaces=NS))
        assert any('SEQ Tabel' in t for t in doc.xpath('//w:instrText/text()',namespaces=NS))
        assert len(doc.xpath('//w:pPr/w:numPr',namespaces=NS))==5
        for name in z.namelist():
            if name.startswith('word/') and name.endswith('.xml'):
                x=etree.fromstring(z.read(name));assert not x.xpath('//w:rFonts/@w:ascii[.!="Times New Roman"]',namespaces=NS),name

def test_legacy_diploma_name(tmp_path):
    data=json.loads((ROOT/'assets/example-report.json').read_text());data['program']='Program Studi D-IV Teknik';src=tmp_path/'input.json';src.write_text(json.dumps(data));out=tmp_path/'out.docx';run('create','--input',src,'--output',out);assert any('D4 TEKNIK' in p.text for p in Document(out).paragraphs)

def test_audit_no_mutation(tmp_path):
    out=tmp_path/'test.docx';run('create','--input',ROOT/'assets/example-report.json','--output',out);before=out.read_bytes();run('audit','--input',out);assert out.read_bytes()==before
