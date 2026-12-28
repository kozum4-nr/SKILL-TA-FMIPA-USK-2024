"""Opt-in local integrations. No downloads, telemetry, or network transports."""
import argparse,json,subprocess,sys,os,re
import xml.etree.ElementTree as ET
from pathlib import Path

def checked(root,relative):
    root=Path(root).resolve();p=(root/relative).resolve()
    if not p.is_relative_to(root) or not p.is_file():raise ValueError('File integrasi tidak ditemukan: '+relative)
    return p

def chen(root,model,output,name,confirmed):
    if not confirmed:raise ValueError('Konfirmasi sumber, bahasa, kardinalitas, partisipasi dan kunci terlebih dahulu')
    if not name.replace('-','').isalnum():raise ValueError('Nama ERD tidak valid')
    root=Path(root).resolve();model=Path(model).resolve();output=Path(output).resolve()
    renderer=checked(root,'scripts/render_erd.py');validator=checked(root,'scripts/validate_erd.py')
    output.mkdir(parents=True,exist_ok=True)
    if (output/(name+'.drawio')).exists():raise FileExistsError('Gunakan nama versi baru')
    def run(script,*args):
        result=subprocess.run([sys.executable,str(script),*map(str,args)],cwd=output.parent,check=True,capture_output=True,text=True,timeout=120)
        return result.stdout
    run(renderer,model,'--check')
    print(run(renderer,model,'--out-dir',output,'--name',name))
    target=output/(name+'.drawio')
    if not target.is_file():raise RuntimeError('Renderer tidak menghasilkan diagram yang diminta')
    normalize_chen_fonts(target, output/(name+'.svg'))
    print(run(validator,target))
    print('ERD editable:',target)
    print('Periksa SVG/PNG, font TNR, hubungan dan keterbacaan; ekspor PNG lokal pada ukuran cetak sebelum masukkan ke figures.')
    return target

def normalize_chen_fonts(drawio,svg):
    """Normalize editable and SVG labels without changing geometry or relation data."""
    tree=ET.parse(drawio)
    cells=list(tree.iter('mxCell'))
    if not cells:raise ValueError('Diagram compressed or unsupported; cannot verify font')
    for cell in cells:
        if cell.get('vertex')=='1' or cell.get('edge')=='1':
            style=cell.get('style','')
            style=re.sub(r'(^|;)fontFamily=[^;]*;?',r'\1',style)
            cell.set('style',style.rstrip(';')+';fontFamily=Times New Roman;')
    tree.write(drawio,encoding='utf-8',xml_declaration=True)
    content=svg.read_text(encoding='utf-8')
    content,n=re.subn(r'font-family="[^"]+"','font-family="Times New Roman"',content)
    if not n:raise ValueError('No SVG font family found; inspect output')
    svg.write_text(content,encoding='utf-8')


def stop_slop(text):
    """Review-only Indonesian adaptation; preserve citations and meaning."""
    import re
    patterns={'pembuka umum':r'\b(di era digital (?:saat ini|ini)|dalam era globalisasi|seiring dengan perkembangan zaman)\b',
              'penekanan tanpa bukti':r'\b(sangat penting sekali|tidak dapat dipungkiri|tentunya|jelas sekali)\b',
              'ungkapan kabur':r'\b(berperan penting dalam berbagai aspek|memberikan dampak yang signifikan|solusi yang sangat efektif)\b',
              'pengulangan':r'\b(\w+)\s+\1\b'}
    findings=[]
    for kind,pattern in patterns.items():
        for m in re.finditer(pattern,text,re.I):findings.append({'type':kind,'start':m.start(),'end':m.end(),'text':m.group(),'action':'Tinjau konteks; ganti dengan fakta spesifik bila perlu. Jangan hapus sitasi.'})
    return findings

def word_config(executable):
    """Generate configuration for an already audited local executable; never launch automatically."""
    p=Path(executable).resolve()
    if not p.is_file() or p.name.lower() not in ('word-mcp-live','word-mcp-live.exe','word_mcp_server','word_mcp_server.exe'):
        raise ValueError('Gunakan executable Word MCP Live yang sudah diaudit dan terpasang lokal')
    return {'mcpServers':{'word':{'command':str(p),'args':[],'env':{'MCP_TRANSPORT':'stdio','MCP_HOST':'127.0.0.1'}}}}

def main():
    p=argparse.ArgumentParser();sub=p.add_subparsers(dest='cmd',required=True)
    c=sub.add_parser('chen');c.add_argument('--upstream',required=True);c.add_argument('--model',required=True);c.add_argument('--output',required=True);c.add_argument('--name',default='conceptual-erd');c.add_argument('--confirmed',action='store_true')
    c=sub.add_parser('style-review');c.add_argument('--input',required=True)
    c=sub.add_parser('word-config');c.add_argument('--executable',required=True)
    a=p.parse_args()
    if a.cmd=='chen':chen(a.upstream,a.model,a.output,a.name,a.confirmed)
    elif a.cmd=='style-review':print(json.dumps(stop_slop(Path(a.input).read_text(encoding='utf-8')),ensure_ascii=False,indent=2))
    else:print(json.dumps(word_config(a.executable),indent=2))
if __name__=='__main__':main()
