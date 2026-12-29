import json
from pathlib import Path
from docx import Document
from importlib.util import spec_from_file_location, module_from_spec

ROOT=Path(__file__).resolve().parents[1]
spec=spec_from_file_location("report",ROOT/"scripts"/"report.py")
import sys
sys.path.insert(0,str(ROOT/"scripts"))
mod=module_from_spec(spec)
spec.loader.exec_module(mod)

def test_profiles_distinct_margins(tmp_path):
    ta=mod.load_profile("ta-proposal-tesis")
    kp=mod.load_profile("magang-kkp")
    assert ta["margin_cm"]["right"] == 3
    assert kp["margin_cm"]["right"] == 2.5
    assert ta["footer_cm"] == 2
    assert kp["footer_cm"] == 1.5

def test_audit_profile_selection(tmp_path):
    doc=Document()
    s=doc.sections[0]
    from docx.shared import Cm
    s.left_margin=Cm(3.5);s.right_margin=Cm(2.5);s.top_margin=Cm(3);s.bottom_margin=Cm(3)
    path=tmp_path/"kp.docx";doc.save(path)
    kp=mod.audit(path,profile_name="magang-kkp")
    ta=mod.audit(path,profile_name="ta-proposal-tesis")
    assert not any("Margin" in x for x in kp["violations"])
    assert any("Margin" in x for x in ta["violations"])

def test_unknown_profile_rejected(tmp_path):
    try:mod.load_profile("other")
    except ValueError:pass
    else:assert False
