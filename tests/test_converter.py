import json

import pytest

import converter
from file_converter import get_default_registry


def test_text_markdown_html_roundtrip(tmp_path):
    reg = get_default_registry()
    md_file = tmp_path / "note.md"
    md_file.write_text("# Hello\n\nThis is **bold**.", encoding="utf-8")

    html_out = reg.convert_file(md_file, "html")
    html_text = html_out.read_text(encoding="utf-8")
    assert "<h1>Hello</h1>" in html_text
    assert "bold" in html_text

    txt_out = reg.convert_file(html_out, "txt", tmp_path / "out.txt")
    assert "Hello" in txt_out.read_text(encoding="utf-8")


def test_csv_json_md_html_conversions(tmp_path):
    reg = get_default_registry()
    csv_file = tmp_path / "items.csv"
    csv_file.write_text("name,qty\napple,3\nbanana,5\n", encoding="utf-8")

    json_out = reg.convert_file(csv_file, "json")
    loaded = json.loads(json_out.read_text(encoding="utf-8"))
    assert loaded[0]["name"] == "apple"

    csv_roundtrip = reg.convert_file(json_out, "csv", tmp_path / "roundtrip.csv")
    assert "apple,3" in csv_roundtrip.read_text(encoding="utf-8")

    md_out = reg.convert_file(csv_file, "md")
    assert "| name | qty |" in md_out.read_text(encoding="utf-8")

    html_out = reg.convert_file(csv_file, "html")
    assert "<th>name</th>" in html_out.read_text(encoding="utf-8")


def test_docx_xlsx_pdf_pipeline_and_batch(tmp_path):
    reg = get_default_registry()
    txt_file = tmp_path / "sample.txt"
    txt_file.write_text("Line 1\nLine 2\n", encoding="utf-8")

    docx_out = reg.convert_file(txt_file, "docx")
    txt_back = reg.convert_file(docx_out, "txt", tmp_path / "back.txt")
    assert "Line 1" in txt_back.read_text(encoding="utf-8")

    pdf_out = reg.convert_file(txt_file, "pdf")
    pdf_txt = reg.convert_file(pdf_out, "txt", tmp_path / "from_pdf.txt")
    assert "Line 1" in pdf_txt.read_text(encoding="utf-8")

    csv_file = tmp_path / "sheet.csv"
    csv_file.write_text("col1,col2\n10,20\n", encoding="utf-8")
    xlsx_out = reg.convert_file(csv_file, "xlsx")
    json_from_xlsx = reg.convert_file(xlsx_out, "json", tmp_path / "from_xlsx.json")
    assert json.loads(json_from_xlsx.read_text(encoding="utf-8"))[0]["col1"] == "10"


def test_unsupported_conversion_and_cli_flags(tmp_path, capsys):
    reg = get_default_registry()
    bad = tmp_path / "unknown.xyz"
    bad.write_text("data", encoding="utf-8")

    with pytest.raises(ValueError):
        reg.convert_file(bad, "pdf")

    assert converter.main(["--list-formats"]) == 0
    captured = capsys.readouterr()
    assert ".md ->" in captured.out
