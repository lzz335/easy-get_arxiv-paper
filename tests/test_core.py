import io
from dataclasses import replace
from urllib.error import HTTPError
from urllib.parse import parse_qs, urlsplit

import pytest

from easy_arxiv import ArxivError, client
from easy_arxiv.parser import parse_feed
from easy_arxiv.query import build_query, legacy_query, matches_comment, validate_ids
from easy_arxiv.service import Service


def test_query():
    assert build_query("deep learning", category="cs.CL", year=2024) == (
        'all:"deep learning" AND cat:cs.CL AND submittedDate:[202401010000 TO 202412312359]'
    )
    assert build_query("ti:x OR ti:y", raw=True, category="cs.AI") == "(ti:x OR ti:y) AND cat:cs.AI"
    assert legacy_query("ti:x", ["ti:y"], ["co:ACL", "co:NAACL"], ["ti:z"]) == (
        "(ti:x) AND (ti:y) AND (co:ACL OR co:NAACL) ANDNOT (ti:z)"
    )
    assert matches_comment("accepted at ACL-24", ["ACL"])
    assert not matches_comment("NAACL", ["ACL"])
    assert not matches_comment(None, ["ACL"])
    assert matches_comment(None, [])


@pytest.mark.parametrize("ident", ["../x", "https://arxiv.org", "1234.5", ""])
def test_invalid_ids(ident):
    with pytest.raises(ValueError):
        validate_ids([ident])


def test_parse(papers):
    a, b = papers
    assert (a.title, a.abstract, a.primary_category, a.authors) == (
        "=title 示例",
        "One two.",
        "cs.CL",
        ["A", "B"],
    )
    assert a.comment == "NAACL 2024" and a.categories == ["cs.AI", "cs.CL"]
    assert b.pdf_url == "https://arxiv.org/pdf/cond-mat/0207270v1"
    assert b.primary_category is None and b.comment is None and b.authors == []


def test_atom_error(feed):
    with pytest.raises(ArxivError, match="One two"):
        parse_feed(feed.replace(b"/abs/2401.00001v2", b"/api/errors#bad"))
    with pytest.raises(ArxivError):
        parse_feed(b"<html>oops</html>")


def test_paging_filters_and_offsets(papers):
    calls = []

    def fetch(params, **kw):
        calls.append((params["start"], params["max_results"]))
        if len(calls) == 1:
            return [papers[0]] * 199 + [papers[1]], 300
        return [replace(papers[0], arxiv_id="2401.00002v1")], 300

    page = Service(fetch=fetch).search("x", limit=201, venues=["NAACL"])
    assert calls == [(0, 200), (200, 1)]
    assert (page.count, page.next_start, page.upstream_total) == (2, 201, 300)


def test_missing_expiration_and_order(papers, monkeypatch):
    calls = []

    def fetch(params, **kw):
        calls.append(params)
        return papers, 2

    api = Service(fetch=fetch, cache_size=2)
    api.search("x")
    keys = [p.arxiv_id for p in reversed(papers)]
    assert api.get_papers(keys + keys).papers == papers[::-1]
    assert len(calls) == 1
    api.ttl = 0
    assert api.get_papers(keys + ["2301.12345v3"]).missing_ids == ["2301.12345v3"]
    assert "search_query" not in calls[1]
    assert api.get_papers(["2401.00001"]).papers == papers[:1]


def test_empty():
    page = Service(fetch=lambda *a, **kw: ([], 0)).search("x")
    assert page.count == 0 and page.next_start is None


def test_http_rate_and_encoding(tmp_path, feed, monkeypatch):
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    monkeypatch.setenv("XDG_CACHE_HOME", str(tmp_path))
    sleeps = []
    urls = []
    monkeypatch.setattr(client.time, "sleep", sleeps.append)
    monkeypatch.setattr(client.time, "time", lambda: 100)

    def respond(request, timeout):
        urls.append(request.full_url)
        if len(urls) == 1:
            raise HTTPError("test", 429, "busy", {"Retry-After": "8"}, None)
        return io.BytesIO(feed)

    monkeypatch.setattr(client, "urlopen", respond)
    Service().search("C++ & ML")
    assert sleeps == [3, 8]
    assert parse_qs(urlsplit(urls[-1]).query)["search_query"] == ['all:"C++ & ML"']


def test_repeated_page(monkeypatch, feed, papers):
    sleeps = []
    monkeypatch.setattr(client.time, "sleep", sleeps.append)
    monkeypatch.setattr(client, "_download", lambda url: feed)
    with pytest.raises(ArxivError, match="Repeated"):
        client.request({"search_query": "x", "start": 0}, previous=[p.arxiv_id for p in papers])
    assert sleeps == [3, 6]
