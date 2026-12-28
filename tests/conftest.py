from pathlib import Path

import pytest

from easy_arxiv.parser import parse_feed


@pytest.fixture
def feed():
    return (Path(__file__).parent / "fixtures/example.xml").read_bytes()


@pytest.fixture
def papers(feed):
    return parse_feed(feed)[0]


@pytest.fixture(autouse=True)
def offline(monkeypatch):
    def deny(*args, **kwargs):
        raise AssertionError("Unexpected network request")

    monkeypatch.setattr("easy_arxiv.client.urlopen", deny)
