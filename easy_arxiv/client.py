"""Single-connection arXiv transport shared by the CLI and local MCP."""

import os
import time
from datetime import UTC, datetime
from email.utils import parsedate_to_datetime
from http.client import HTTPException
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from filelock import FileLock

from .models import ArxivError
from .parser import parse_feed

ENDPOINT = "https://export.arxiv.org/api/query"


def _retry_after(header: str | None) -> float:
    if not header:
        return 0
    if header.isdecimal():
        return float(header)
    try:
        return max(0.0, (parsedate_to_datetime(header) - datetime.now(UTC)).total_seconds())
    except (TypeError, ValueError, OverflowError):
        return 0


def _download(url: str) -> bytes:
    base = os.getenv("LOCALAPPDATA") or os.getenv("XDG_CACHE_HOME") or Path.home() / ".cache"
    folder = Path(base) / "easy-arxiv"
    folder.mkdir(parents=True, exist_ok=True)
    stamp = folder / "next-request"
    with FileLock(str(folder / "request.lock"), timeout=90):
        if stamp.exists():
            try:
                delay = float(stamp.read_text(encoding="ascii")) - time.time()
            except ValueError:
                delay = 3
            if delay > 0:
                time.sleep(delay)
        stamp.write_text(str(time.time() + 3), encoding="ascii")
        request = Request(
            url,
            headers={
                "User-Agent": "easy-get-arxiv-paper/0.1.0 (https://github.com/lzz335/easy-get_arxiv-paper)"
            },
        )
        try:
            with urlopen(request, timeout=25) as response:
                return response.read()
        except HTTPError as exc:
            delay = _retry_after(exc.headers.get("Retry-After")) if exc.headers else 0
            if delay:
                stamp.write_text(str(time.time() + max(3, delay)), encoding="ascii")
            exc.close()
            raise


def request(params: dict, *, previous=None):
    url = ENDPOINT + "?" + urlencode(params)
    for attempt in range(3):
        try:
            papers, total = parse_feed(_download(url))
            if "search_query" in params:
                if not papers and params["start"] < total:
                    raise ArxivError("Unexpected empty page", retryable=True)
                if papers and previous == [p.arxiv_id for p in papers]:
                    raise ArxivError("Repeated page returned by arXiv", retryable=True)
            return papers, total
        except HTTPError as exc:
            error = ArxivError(
                f"arXiv HTTP {exc.code}", retryable=exc.code in (429, 500, 502, 503, 504)
            )
        except (URLError, TimeoutError, HTTPException, ConnectionError) as exc:
            error = ArxivError(f"arXiv request failed: {exc}", retryable=True)
        except ArxivError as exc:
            error = exc
        except OSError as exc:
            raise ArxivError(f"Request or rate-limit state unavailable: {exc}") from exc
        if not error.retryable or attempt == 2:
            raise error
        time.sleep(3 * 2**attempt)
