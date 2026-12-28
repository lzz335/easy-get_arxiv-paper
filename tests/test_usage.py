import json
import subprocess
import sys

import pytest
from docx import Document
from openpyxl import load_workbook

import get_paper
from easy_arxiv import ArxivError, ExportError, LookupResult, SearchPage, cli, export_papers
from easy_arxiv.exporters.excel import COLUMNS


def test_import_no_side_effects(tmp_path):
    code = """import sys
def guard(event, args):
    if event in ('socket.connect', 'socket.getaddrinfo', 'os.mkdir'):
        raise RuntimeError(event)
sys.addaudithook(guard)
import easy_arxiv, get_paper
"""
    from pathlib import Path

    root = str(Path(__file__).resolve().parents[1])
    subprocess.run(
        [sys.executable, "-B", "-c", f"import sys;sys.path.insert(0,{root!r})\n" + code],
        cwd=tmp_path,
        check=True,
    )
    assert not list(tmp_path.iterdir())


def test_old_script(tmp_path, monkeypatch, papers):
    monkeypatch.setattr(get_paper, "search", lambda *a, **k: SearchPage(papers, 2, None))
    monkeypatch.setattr(get_paper, "folder_name", tmp_path / "中文")
    get_paper.main()
    get_paper.main()
    assert len(list((tmp_path / "中文").iterdir())) == 4
    sheet = load_workbook(tmp_path / "中文/Embedding 2023.xlsx").active
    assert tuple(c.value for c in sheet[1]) == COLUMNS
    assert sheet["D2"].value == "B" and sheet["C2"].data_type == "s"
    assert sheet["L2"].value == "One two."
    doc = Document(tmp_path / "中文/Embedding 2023.docx")
    assert papers[0].title in [p.text for p in doc.paragraphs]


def test_exports(tmp_path, papers):
    md = tmp_path / "文献.md"
    export_papers(papers, format="md", path=md)
    original = md.read_text(encoding="utf8")
    assert papers[0].abs_url in original
    with pytest.raises(ExportError):
        export_papers([], format="md", path=md)
    assert md.read_text(encoding="utf8") == original
    out = tmp_path / "out.json"
    export_papers(papers, format="json", path=out)
    assert json.loads(out.read_bytes())["count"] == 2


def test_cli(capsys, monkeypatch, papers, tmp_path):
    monkeypatch.setattr(cli, "search", lambda *a, **k: SearchPage(papers, 2, None))
    assert cli.main(["test", "--json"]) == 0
    captured = capsys.readouterr()
    assert (
        not captured.err and json.loads(captured.out)["papers"][1]["arxiv_id"] == papers[1].arxiv_id
    )
    assert cli.main(["--limit", "bad", "--json"]) == 2
    assert json.loads(capsys.readouterr().err)["code"] == "invalid_argument"
    monkeypatch.setattr(cli, "get_papers", lambda ids: LookupResult([], ids))
    output = tmp_path / "missing.md"
    assert cli.main(["--ids", "1706.03762v2", "--output", str(output)]) == 3
    assert not output.exists()

    def fail(*a, **k):
        raise ArxivError("timeout", retryable=True)

    monkeypatch.setattr(cli, "search", fail)
    assert cli.main(["test"]) == 3
