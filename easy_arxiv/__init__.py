"""Search arXiv and export selected metadata."""

from .exporters import export_papers
from .models import ArxivError, ExportError, ExportResult, LookupResult, Paper, SearchPage
from .service import get_papers, search

__all__ = [
    "ArxivError",
    "ExportError",
    "ExportResult",
    "LookupResult",
    "Paper",
    "SearchPage",
    "export_papers",
    "get_papers",
    "search",
]
