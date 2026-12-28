import json
from dataclasses import asdict


def write(papers, stream):
    data = {"schema_version": 1, "count": len(papers), "papers": [asdict(p) for p in papers]}
    stream.write(json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8"))
