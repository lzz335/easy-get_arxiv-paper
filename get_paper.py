"""Compatibility entry point. Install the office extra before exporting."""

import sys
from pathlib import Path

from easy_arxiv import ArxivError, export_papers, search
from easy_arxiv.cli import main as cli
from easy_arxiv.query import legacy_query

# 可直接修改这些条件。co 是作者备注，文件名中的年份不参与筛选。
Main_search = "abs:Embedding"
And_search = ["abs:Search", "abs:System"]
Or_search = ["co:ACL", "co:EMNLP", "co:NAACL", "co:NeurIPS", "co:ICML", "co:NIPS", "co:COLING"]
ANDNOT_search = []
co_filter = True
start = 0
max_results = 2000
folder_name = "output"
save_name = "Embedding 2023"


def main():
    expr = legacy_query(Main_search, And_search, Or_search, ANDNOT_search)
    venues = [item[3:] for item in Or_search if item.startswith("co:")] if co_filter else []
    page = search(expr, raw=True, start=start, limit=max_results, venues=venues)
    folder = Path(folder_name)
    folder.mkdir(parents=True, exist_ok=True)
    name = save_name
    number = 1
    while any((folder / f"{name}.{ext}").exists() for ext in ("xlsx", "docx")):
        name = f"{save_name} ({number})"
        number += 1
    for ext in ("xlsx", "docx"):
        result = export_papers(page.papers, format=ext, path=folder / f"{name}.{ext}")
        print(result.path)


if __name__ == "__main__":
    if len(sys.argv) > 1:
        raise SystemExit(cli())
    try:
        main()
    except (ArxivError, ValueError, OSError) as exc:
        raise SystemExit(str(exc)) from exc
