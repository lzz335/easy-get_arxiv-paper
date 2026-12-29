import asyncio
import sys
from pathlib import Path

import pytest
from mcp.client import Client
from mcp.client.stdio import StdioServerParameters

from easy_arxiv.mcp_server import _target, create_server


@pytest.mark.parametrize(
    "bad", ["../escape", r"..\bad", "NUL", "test.xlsx", "a:b", "/tmp/z", "COM1", " "]
)
def test_restricted_names(bad, tmp_path):
    with pytest.raises(ValueError):
        _target(tmp_path, bad, "md")


def test_read_only():
    async def run():
        async with Client(create_server()) as session:
            assert {t.name for t in (await session.list_tools()).tools} == {
                "search_papers",
                "get_papers",
            }
            err = await session.call_tool("search_papers", {"query": "x", "limit": 100})
            assert err.is_error and "limit" in err.content[0].text

    asyncio.run(run())


def test_stdio(tmp_path):
    # Only the transport is real. Fail on redundant network lookups.
    script = """
import sys
from pathlib import Path
from dataclasses import replace
from easy_arxiv.mcp_server import create_server
from easy_arxiv.service import Service
from easy_arxiv.parser import parse_feed
paper=parse_feed(Path('tests/fixtures/example.xml').read_bytes())[0][0]
def fetch(params,**kwargs):
    assert 'search_query' in params
    return [replace(paper,arxiv_id=f'2401.0000{i}v1') for i in range(10)],10
create_server(Path(sys.argv[1]),service=Service(fetch=fetch,cache_size=200)).run()
"""
    params = StdioServerParameters(
        command=sys.executable,
        args=["-c", script, str(tmp_path)],
        cwd=Path(__file__).resolve().parents[1],
    )

    async def run():
        async with Client(params) as session:
            assert len((await session.list_tools()).tools) == 3
            result = await session.call_tool("search_papers", {"query": "test"})
            rows = result.structured_content["papers"]
            assert len(rows) == 10 and "abstract" not in rows[0]
            ids = [rows[i]["arxiv_id"] for i in [7, 1, 4]]
            detail = await session.call_tool("get_papers", {"ids": ids})
            assert detail.structured_content["papers"][0]["abstract"] == "One two."
            args = {"ids": ids, "format": "md", "filename": "论文"}
            output = await session.call_tool("export_papers", args)
            assert output.structured_content["count"] == 3
            text = (tmp_path / "论文.md").read_text(encoding="utf8")
            assert [text.index(i) for i in ids] == sorted(text.index(i) for i in ids)
            assert (await session.call_tool("export_papers", args)).is_error
            assert (
                await session.call_tool("export_papers", dict(args, filename="../test"))
            ).is_error

    asyncio.run(run())
