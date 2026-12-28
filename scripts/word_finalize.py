"""Finalize a newly generated or approved copy with local Microsoft Word (Windows)."""
import argparse, shutil, sys
from pathlib import Path

def finalize(source,docx,pdf):
    source,docx,pdf=map(lambda p:Path(p).resolve(),(source,docx,pdf))
    if len({source,docx,pdf})!=3 or docx.exists() or pdf.exists():raise ValueError('Gunakan dua output baru, bukan dokumen asli')
    if sys.platform!='win32':raise RuntimeError('Backend ini membutuhkan Microsoft Word Windows')
    import win32com.client
    shutil.copy2(source,docx)
    word=win32com.client.DispatchEx('Word.Application');word.Visible=False;word.DisplayAlerts=0
    word.AutomationSecurity=3 # disable macros
    old_update_links=word.Options.UpdateLinksAtOpen
    d=None
    try:
        word.Options.UpdateLinksAtOpen=False
        d=word.Documents.Open(str(docx),ReadOnly=False,AddToRecentFiles=False)
        if d.ReadOnly:raise RuntimeError('Salinan hanya-baca')
        for _ in range(2):
            d.Repaginate()
            for story in d.StoryRanges:
                current=story
                while current is not None:
                    current.Fields.Update()
                    current=current.NextStoryRange
            for toc in d.TablesOfContents:toc.Update()
            for tof in d.TablesOfFigures:tof.Update()
            d.Repaginate()
        # Caption alignment based on actual rendered line count.
        for p in d.Paragraphs:
            if str(p.Style.NameLocal).casefold() in ('caption','keterangan'):
                p.Alignment=0 if p.Range.ComputeStatistics(1)>1 else 1
        d.Repaginate()
        for toc in d.TablesOfContents:toc.Update()
        for tof in d.TablesOfFigures:tof.Update()
        # Word may reinstate theme or automatic list fonts during field refresh.
        for story in d.StoryRanges:
            current=story
            while current is not None:
                current.Font.Name='Times New Roman'
                current=current.NextStoryRange
        for template in d.ListTemplates:
            for level in template.ListLevels:
                level.Font.Name='Times New Roman'
        d.Repaginate()
        d.Save();d.ExportAsFixedFormat(str(pdf),17)
    finally:
        if d is not None:d.Close(False)
        word.Options.UpdateLinksAtOpen=old_update_links
        word.Quit()
    if not pdf.exists():raise RuntimeError('Ekspor PDF gagal')

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--input',required=True);p.add_argument('--docx',required=True);p.add_argument('--pdf',required=True);a=p.parse_args();finalize(a.input,a.docx,a.pdf)
