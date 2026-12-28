"""Read-only, conservative quality checks for report JSON and DOCX."""
import argparse
import json
from pathlib import Path

from docx import Document


def check_json(path):
    data = json.loads(path.read_text(encoding="utf-8"))
    issues = []
    def add(code, where, message, severity="warning"):
        issues.append({"severity": severity, "code": code, "where": where, "message": message})
    chapters = data.get("chapters", [])
    if not chapters:
        add("NO_CHAPTERS", "chapters", "Tidak ada bab", "error")
    for i, chapter in enumerate(chapters, 1):
        blocks = [(f"chapters[{i}]", chapter)]
        for j, sec in enumerate(chapter.get("sections", []), 1):
            blocks.append((f"chapters[{i}].sections[{j}]", sec))
            for k, sub in enumerate(sec.get("subsections", []), 1):
                blocks.append((f"chapters[{i}].sections[{j}].subsections[{k}]", sub))
        for loc, block in blocks:
            if not str(block.get("title", "")).strip():
                add("EMPTY_HEADING", loc, "Judul kosong", "error")
            if not any(block.get(key) for key in ("paragraphs", "tables", "figures", "sections", "subsections")):
                add("EMPTY_BLOCK", loc, "Blok belum berisi materi")
            for k, fig in enumerate(block.get("figures", []), 1):
                if not str(fig.get("caption", "")).strip():
                    add("EMPTY_CAPTION", f"{loc}.figures[{k}]", "Caption gambar kosong", "error")
                source = fig.get("path", "")
                if not source or not (path.parent / source).is_file():
                    add("MISSING_IMAGE", f"{loc}.figures[{k}]", "Berkas gambar tidak ditemukan", "error")
            for k, table in enumerate(block.get("tables", []), 1):
                headers = table.get("headers", [])
                if not headers or any(len(row) != len(headers) for row in table.get("rows", [])):
                    add("TABLE_COLUMNS", f"{loc}.tables[{k}]", "Jumlah kolom tidak konsisten", "error")
                if not str(table.get("caption", "")).strip():
                    add("EMPTY_TABLE_CAPTION", f"{loc}.tables[{k}]", "Caption tabel kosong", "error")
    return issues


def check_docx(path):
    doc = Document(path)
    issues = []
    paragraphs = doc.paragraphs
    seen_body = False
    prev_level = None
    for i, p in enumerate(paragraphs):
        style = p.style.name if p.style else ""
        if style.startswith("Heading "):
            try:
                level = int(style.split()[-1])
            except ValueError:
                continue
            if not p.text.strip():
                issues.append({"severity": "error", "code": "EMPTY_HEADING", "where": f"paragraph[{i+1}]", "message": "Heading kosong"})
            if prev_level is not None and level > prev_level + 1:
                issues.append({"severity": "warning", "code": "HEADING_JUMP", "where": f"paragraph[{i+1}]", "message": "Lompatan tingkat heading"})
            prev_level = level
            if level == 1:
                seen_body = True
        if seen_body and p._p.xpath(".//w:drawing"):
            next_text = paragraphs[i+1].text.strip() if i+1 < len(paragraphs) else ""
            if not next_text.startswith("Gambar "):
                issues.append({"severity": "warning", "code": "POSSIBLE_MISSING_CAPTION", "where": f"paragraph[{i+1}]", "message": "Gambar inline tanpa caption tepat sesudahnya; periksa manual"})
    for i, table in enumerate(doc.tables, 1):
        if not table.rows:
            issues.append({"severity": "warning", "code": "EMPTY_TABLE", "where": f"table[{i}]", "message": "Tabel tanpa baris"})
    return issues


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", type=Path, required=True)
    args = parser.parse_args()
    if args.input.suffix.lower() == ".json":
        issues = check_json(args.input)
    elif args.input.suffix.lower() == ".docx":
        issues = check_docx(args.input)
    else:
        parser.error("Hanya JSON atau DOCX")
    result = {"input": str(args.input), "errors": sum(x["severity"] == "error" for x in issues), "warnings": sum(x["severity"] == "warning" for x in issues), "issues": issues, "note": "Audit heuristik read-only; verifikasi Word/PDF visual tetap diperlukan."}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(1 if result["errors"] else 0)


if __name__ == "__main__":
    main()
