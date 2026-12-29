"""Shared, JSON-compatible records and public errors."""

from dataclasses import asdict, dataclass, field


class ArxivError(Exception):
    code = "upstream_error"

    def __init__(self, message: str, *, retryable: bool = False):
        super().__init__(message)
        self.retryable = retryable


class ExportError(ArxivError):
    code = "export_error"


@dataclass(frozen=True)
class Paper:
    arxiv_id: str
    title: str
    authors: list[str]
    published: str
    updated: str
    abstract: str
    abs_url: str
    pdf_url: str
    primary_category: str | None
    categories: list[str]
    comment: str | None = None
    journal_ref: str | None = None

    def brief(self) -> dict:
        return {
            "arxiv_id": self.arxiv_id,
            "title": self.title,
            "authors": self.authors[:3],
            "author_count": len(self.authors),
            "published": self.published,
            "abs_url": self.abs_url,
        }


@dataclass
class SearchPage:
    papers: list[Paper]
    upstream_total: int
    next_start: int | None
    warnings: list[str] = field(default_factory=list)

    @property
    def count(self) -> int:
        return len(self.papers)

    def to_dict(self, *, brief: bool = False) -> dict:
        return {
            "schema_version": 1,
            "count": self.count,
            "upstream_total": self.upstream_total,
            "next_start": self.next_start,
            "warnings": self.warnings,
            "papers": [p.brief() if brief else asdict(p) for p in self.papers],
        }


@dataclass
class LookupResult:
    papers: list[Paper]
    missing_ids: list[str]

    def to_dict(self) -> dict:
        return dict(schema_version=1, count=len(self.papers), **asdict(self))


@dataclass(frozen=True)
class ExportResult:
    path: str
    count: int
    format: str
