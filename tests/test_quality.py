import json
from pathlib import Path
from docx import Document
from importlib.util import spec_from_file_location, module_from_spec

ROOT = Path(__file__).resolve().parents[1]
spec = spec_from_file_location("quality_audit", ROOT / "scripts" / "quality_audit.py")
qa = module_from_spec(spec)
spec.loader.exec_module(qa)

def test_quality_json_detects_missing_and_empty(tmp_path):
    source = tmp_path / "input.json"
    source.write_text(json.dumps({"chapters": [{"title": "", "figures": [{"path": "missing.png", "caption": ""}]}]}), encoding="utf-8")
    codes = {x["code"] for x in qa.check_json(source)}
    assert {"EMPTY_HEADING", "EMPTY_CAPTION", "MISSING_IMAGE"} <= codes

def test_quality_json_example_no_errors(tmp_path):
    source = ROOT / "assets" / "example-report.json"
    issues = qa.check_json(source)
    assert not [x for x in issues if x["severity"] == "error"]

def test_quality_docx_heading_and_caption(tmp_path):
    path = tmp_path / "test.docx"
    doc = Document()
    doc.add_paragraph("BAB", style="Heading 1")
    doc.add_paragraph("", style="Heading 2")
    doc.save(path)
    original = path.read_bytes()
    issues = qa.check_docx(path)
    assert any(x["code"] == "EMPTY_HEADING" for x in issues)
    assert path.read_bytes() == original
