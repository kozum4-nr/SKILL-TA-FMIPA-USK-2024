"""Read-only verification on generated PDFs; requires PyMuPDF."""
import argparse,json
from pathlib import Path
def verify(path):
    import pymupdf
    d=pymupdf.open(path);bad=[];pages=[];errors=[]
    for i,p in enumerate(d,1):
        text=p.get_text();footer=p.get_text(clip=pymupdf.Rect(0,p.rect.height-75,p.rect.width,p.rect.height)).strip()
        pages.append({'page':i,'footer':footer,'characters':len(text.strip())})
        for b in p.get_text('dict')['blocks']:
            for l in b.get('lines',[]):
                for s in l['spans']:
                    if s['text'].strip() and 'timesnewroman' not in s['font'].replace(' ','').casefold():bad.append({'page':i,'font':s['font'],'text':s['text'][:40]})
        if any(x in text for x in ['Error! Reference source not found','Error! Bookmark not defined','Perbarui field di Word','No table of contents entries found','No table of figures entries found']):errors.append(i)
    return {'pages':pages,'visible_non_tnr':bad,'field_error_pages':errors,'pass_text_gate':not bad and not errors,'warning':'Pemeriksaan teks saja; gambar, margin, nomor halaman dan layout tetap harus ditinjau visual.'}
if __name__=='__main__':
    a=argparse.ArgumentParser();a.add_argument('input');p=a.parse_args();r=verify(p.input);print(json.dumps(r,ensure_ascii=False,indent=2));raise SystemExit(not r['pass_text_gate'])
