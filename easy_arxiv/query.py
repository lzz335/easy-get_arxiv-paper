"""Build unencoded expressions. Only the HTTP layer URL-encodes them."""

import re

ID = re.compile(r"(?:\d{4}\.\d{4,5}|[a-zA-Z]+(?:[.-][a-zA-Z]+)*/\d{7})(?:v[1-9]\d*)?", re.ASCII)
SORTS = {
    "relevance": ("relevance", "descending"),
    "newest": ("submittedDate", "descending"),
    "updated": ("lastUpdatedDate", "descending"),
    "oldest": ("submittedDate", "ascending"),
}


def validate_ids(ids) -> list[str]:
    if isinstance(ids, str) or not ids:
        raise ValueError("Pass a nonempty list of arXiv IDs.")
    if any(not isinstance(i, str) or not ID.fullmatch(i) for i in ids):
        raise ValueError("Expected arXiv IDs such as 1706.03762 or cond-mat/0207270v1.")
    return list(dict.fromkeys(ids))


def build_query(query: str, *, category=None, year=None, raw=False) -> str:
    query = query.strip()
    if not query:
        raise ValueError("Query cannot be blank.")
    if raw:
        term = f"({query})" if category or year else query
    else:
        if '"' in query:
            raise ValueError("Use raw mode for expressions containing quotes.")
        term = f'all:"{query}"' if re.search(r"\s|[:()]", query) else f"all:{query}"
    groups = [term]
    if category is not None:
        if not re.fullmatch(r"[a-zA-Z][\w.-]*", category, re.ASCII):
            raise ValueError("Invalid category, e.g. cs.CL.")
        groups.append(f"cat:{category}")
    if year is not None:
        if not isinstance(year, int) or not 1991 <= year <= 9999:
            raise ValueError("Invalid submission year.")
        groups.append(f"submittedDate:[{year}01010000 TO {year}12312359]")
    return " AND ".join(groups)


def legacy_query(main, required, alternatives, excluded):
    groups = [main, *required]
    if alternatives:
        groups.append(" OR ".join(alternatives))
    expr = " AND ".join(f"({g})" for g in groups)
    return expr + "".join(f" ANDNOT ({g})" for g in excluded)


def matches_comment(comment: str | None, venues: list[str]) -> bool:
    return not venues or any(
        re.search(rf"(?<!\w){re.escape(v)}(?!\w)", comment or "", re.IGNORECASE) for v in venues
    )
