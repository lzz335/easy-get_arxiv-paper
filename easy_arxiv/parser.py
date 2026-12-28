"""Parse Atom from bytes, never from a user-provided URL."""

from datetime import datetime
from io import BytesIO
from urllib.parse import urlsplit

import feedparser

from .models import ArxivError, Paper
from .query import ID


def _text(value):
    return " ".join(value.split()) if value else None


def _paper(entry) -> Paper:
    path = urlsplit(entry.id).path
    if "/api/errors" in path or entry.get("title", "").lower() == "error":
        raise ArxivError(_text(entry.get("summary")) or "arXiv returned an error")
    identifier = path.partition("/abs/")[2]
    if not ID.fullmatch(identifier):
        raise ArxivError("Invalid paper identifier in Atom feed")
    categories = [tag.term for tag in entry.get("tags", []) if tag.get("term")]
    primary = entry.get("arxiv_primary_category", {}).get("term")
    published = entry.published
    updated = dict.get(entry, "updated", published)
    for value in (published, updated):
        if datetime.fromisoformat(value).tzinfo is None:
            raise ValueError("Timestamp without timezone")
    return Paper(
        arxiv_id=identifier,
        title=_text(entry.title) or "",
        authors=[_text(a.name) for a in entry.get("authors", []) if a.get("name")],
        published=published,
        updated=updated,
        abstract=_text(entry.get("summary")) or "",
        abs_url=f"https://arxiv.org/abs/{identifier}",
        pdf_url=f"https://arxiv.org/pdf/{identifier}",
        categories=categories,
        primary_category=primary or next(iter(categories), None),
        comment=_text(entry.get("arxiv_comment")),
        journal_ref=_text(entry.get("arxiv_journal_ref")),
    )


def parse_feed(data: bytes) -> tuple[list[Paper], int]:
    feed = feedparser.parse(BytesIO(data))
    if feed.bozo or not feed.version.startswith("atom"):
        raise ArxivError("Malformed arXiv Atom response", retryable=True)
    try:
        records = [_paper(entry) for entry in feed.entries]
        total = int(feed.feed.opensearch_totalresults)
        if total < 0:
            raise ValueError("Negative total")
    except (KeyError, AttributeError, TypeError, ValueError) as exc:
        raise ArxivError(f"Invalid arXiv metadata: {exc}") from exc
    return records, total
