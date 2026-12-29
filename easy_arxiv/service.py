"""One public search implementation for direct and agent callers."""

import re
import time
from collections import OrderedDict
from threading import Lock

from .client import request
from .models import LookupResult, Paper, SearchPage
from .query import SORTS, build_query, matches_comment, validate_ids


class Service:
    def __init__(self, *, fetch=request, cache_size=0, ttl=900):
        self.fetch = fetch
        self.cache_size = cache_size
        self.ttl = ttl
        self.cache = OrderedDict()
        self.lock = Lock()

    def _remember(self, papers):
        if self.cache_size:
            with self.lock:
                for paper in papers:
                    key = paper.arxiv_id
                    self.cache[key] = (time.monotonic(), paper)
                    self.cache.move_to_end(key)
                    if len(self.cache) > self.cache_size:
                        self.cache.popitem(last=False)

    def _cached(self, identifiers):
        found = {}
        with self.lock:
            for key in identifiers:
                if key not in self.cache:
                    continue
                created, paper = self.cache[key]
                if time.monotonic() - created >= self.ttl:
                    del self.cache[key]
                else:
                    found[key] = paper
        return found

    def search(
        self,
        query: str,
        *,
        category: str | None = None,
        year: int | None = None,
        sort: str = "relevance",
        start: int = 0,
        limit: int = 10,
        raw: bool = False,
        venues: list[str] | None = None,
    ) -> SearchPage:
        """Scan at most limit upstream candidates and preserve their ordering."""
        if sort not in SORTS:
            raise ValueError("Invalid sort order")
        if (
            not isinstance(start, int)
            or not isinstance(limit, int)
            or start < 0
            or limit < 1
            or start + limit > 30000
        ):
            raise ValueError("Use start >= 0, limit >= 1 and start + limit <= 30000.")
        field, order = SORTS[sort]
        expr = build_query(query, category=category, year=year, raw=raw)
        stop = start + limit
        unique: dict[str, Paper] = {}
        previous = None
        while start < stop:
            params = {
                "search_query": expr,
                "start": start,
                "max_results": min(200, stop - start),
                "sortBy": field,
                "sortOrder": order,
            }
            rows, total = self.fetch(params, previous=previous)
            if not rows:
                break
            previous = [p.arxiv_id for p in rows]
            for paper in rows:
                if matches_comment(paper.comment, venues or []):
                    unique.setdefault(paper.arxiv_id, paper)
            start += len(rows)
            if start >= total:
                break
        papers = list(unique.values())
        self._remember(papers)
        warnings = []
        if total > 30000:
            warnings.append("Only 30000 results accessible. Narrow your query.")
        return SearchPage(papers, total, start if start < min(total, 30000) else None, warnings)

    def get_papers(self, ids: list[str]) -> LookupResult:
        """Preserve requested order. A bare ID asks arXiv for the latest version."""
        keys = validate_ids(ids)
        found = self._cached(keys)
        pending = [i for i in keys if i not in found]
        # Separate explicit versions from latest-version requests for the same paper.
        for versioned in (False, True):
            group = [k for k in pending if bool(re.search(r"v\d+$", k)) == versioned]
            for offset in range(0, len(group), 50):
                batch = group[offset : offset + 50]
                rows, _ = self.fetch({"id_list": ",".join(batch), "max_results": len(batch)})
                self._remember(rows)
                for paper in rows:
                    key = paper.arxiv_id if versioned else re.sub(r"v\d+$", "", paper.arxiv_id)
                    if key in batch:
                        found[key] = paper
        distinct = {found[i].arxiv_id: found[i] for i in keys if i in found}
        return LookupResult(list(distinct.values()), [i for i in keys if i not in found])


_default = Service()
search = _default.search
get_papers = _default.get_papers
