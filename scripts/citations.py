"""Author-date citations per FMIPA 2024; explicit source metadata only."""
import re

ETAL=re.compile(r'\bet\s*\.?\s*al\b(?:\s*\.)?',re.I)

def italic_runs(p,text,terms=(),abbreviations=()):
    """Never guess foreign vocabulary; caller supplies reviewed terms."""
    text=ETAL.sub('et al.',str(text))
    acronyms={x.casefold() for x in abbreviations}
    candidates=['et al.']+[t for t in terms if t.casefold() not in acronyms and not re.fullmatch(r'[A-Z0-9][A-Z0-9./-]+',t)]
    pat=re.compile(r'(?<!\w)('+'|'.join(re.escape(t) for t in sorted(set(candidates),key=len,reverse=True))+r')(?!\w)',re.I)
    start=0
    for m in pat.finditer(text):
        if m.start()>start:p.add_run(text[start:m.start()])
        r=p.add_run(m.group());r.italic=True
        start=m.end()
    if start<len(text):p.add_run(text[start:])

def validate(refs):
    index={}
    for r in refs:
        for k in ('id','authors','year','title','type'):
            if not r.get(k):raise ValueError('Metadata rujukan wajib: '+k)
        if r['id'] in index:raise ValueError('ID rujukan duplikat: '+r['id'])
        if not isinstance(r['authors'],list) or any(not (a.get('name') or (a.get('family') and a.get('initials'))) for a in r['authors']):raise ValueError('Nama penulis/instansi tidak lengkap')
        if not re.fullmatch(r'(?:\d{4}[a-z]?|n\.d\.)',str(r['year'])):raise ValueError('Tahun tidak valid')
        required={'journal':['journal','volume'], 'book':['publisher'], 'chapter':['book_title','editors','publisher'], 'thesis':['institution','degree'], 'website':['url'], 'proceedings':['book_title','publisher']}
        if r['type'] not in required:raise ValueError('Tipe rujukan belum didukung: '+r['type'])
        for k in required[r['type']]:
            if not r.get(k):raise ValueError(f"Rujukan {r['id']}: wajib {k}")
        if r.get('doi') and not re.fullmatch(r'(?:https://doi\.org/)?10\.\d{4,9}/\S+',r['doi']):raise ValueError('DOI tidak valid')
        if r.get('url') and not re.match(r'^https?://[^/\s]+/.+',r['url']):raise ValueError('URL harus spesifik')
        index[r['id']]=r
    signatures={}
    for r in refs:
        sig=(author_label(r),str(r['year']))
        if sig in signatures:raise ValueError('Sitasi ambigu, gunakan suffix tahun a/b sesuai daftar pustaka: '+str(sig))
        signatures[sig]=r['id']
    return index

def author_label(ref):
    names=[x.get('name') or x['family'] for x in ref['authors']]
    if len(names)==1:return names[0]
    if len(names)==2:return ' and '.join(names)
    return names[0]+' et al.'

def citation(ref,narrative=False,page=None):
    a=author_label(ref); y=str(ref['year'])
    extra=', p. '+str(page) if page is not None else ''
    return f'{a} ({y}{extra})' if narrative else f'({a}, {y}{extra})'

def bibliography_parts(r):
    names=[a.get('name') or f"{a['family']}, {a['initials']}" for a in r['authors']]
    if len(names)>20: authors=', '.join(names[:19])+', … '+names[-1]
    else: authors=', '.join(names[:-1])+', & '+names[-1] if len(names)>2 else ' & '.join(names) if len(names)==2 else names[0]
    y=str(r['year']); date=r.get('date',y)
    parts=[(authors.rstrip('.')+'. ('+str(date)+'). ',False)]
    typ=r['type']; title=r['title'].rstrip('.')
    if typ=='journal':
        parts.extend([(title+'. ',False),(r['journal']+', '+str(r['volume']),True)])
        if r.get('issue'):parts.append(('('+str(r['issue'])+')',False))
        if r.get('pages'):parts.append((', '+str(r['pages']),False))
    elif typ in ('chapter','proceedings'):
        parts.extend([(title+'. ',False),(('In '+str(r['editors'])+' ') if r.get('editors') else 'In ',False),(r['book_title'],True)])
        if r.get('pages'):parts.append((' (pp. '+str(r['pages'])+')',False))
        parts.append(('. '+r['publisher'],False))
    else:
        parts.append((title,True))
        if typ=='book':
            if r.get('edition'):parts.append((' ('+str(r['edition'])+' ed.)',False))
            parts.append(('. '+r['publisher'],False))
        elif typ=='thesis':parts.append((' ['+r['degree']+', '+r['institution']+']',False))
        elif r.get('site'):parts.append(('. '+r['site'],False))
    parts.append(('.',False))
    if r.get('doi'):parts.append((' https://doi.org/'+r['doi'].removeprefix('https://doi.org/'),False))
    elif r.get('url'):parts.append((' '+r['url'],False))
    return parts

TOKEN=re.compile(r'\[\[(cite|narr):([A-Za-z0-9_.-]+)(?:\|([^\]]+))?\]\]')
class CitationContext:
    def __init__(self,data):
        self.refs=validate(data.get('references',[])); self.used=set()
        self.terms=data.get('foreign_terms',[]);self.abbr=data.get('abbreviations',[])
    def write(self,p,text):
        start=0
        for m in TOKEN.finditer(str(text)):
            italic_runs(p,text[start:m.start()],self.terms,self.abbr)
            key=m.group(2)
            if key not in self.refs:raise ValueError('Sitasi tanpa metadata: '+key)
            self.used.add(key)
            italic_runs(p,citation(self.refs[key],m.group(1)=='narr',m.group(3)),self.terms,self.abbr)
            start=m.end()
        suffix=text[start:]
        if '[[' in suffix or ']]' in suffix:raise ValueError('Token sitasi salah')
        italic_runs(p,suffix,self.terms,self.abbr)
    def bibliography(self,d):
        from docx.shared import Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        for key in sorted(self.used,key=lambda k:(author_label(self.refs[k]).casefold(),str(self.refs[k]['year']),self.refs[k]['title'].casefold())):
            p=d.add_paragraph();p.paragraph_format.left_indent=Cm(1.25);p.paragraph_format.first_line_indent=Cm(-1.25);p.paragraph_format.line_spacing=1;p.alignment=WD_ALIGN_PARAGRAPH.LEFT
            for text,it in bibliography_parts(self.refs[key]):p.add_run(text).italic=it
        if set(self.refs)-self.used:raise ValueError('Daftar rujukan tidak dikutip: '+', '.join(sorted(set(self.refs)-self.used)))
