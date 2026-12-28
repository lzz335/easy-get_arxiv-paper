"""Local stdio adapter. The host, never a tool argument, grants export access."""

import argparse
import re
from dataclasses import asdict
from functools import wraps
from pathlib import Path
from typing import Literal

from .exporters import export_papers as render
from .models import ArxivError
from .service import Service


def _target(root: Path, filename: str, fmt: str) -> Path:
    if (
        not re.fullmatch(r"[\w -]{1,100}", filename)
        or filename != filename.strip()
        or re.fullmatch(r"CON|PRN|AUX|NUL|(?:COM|LPT)[0-9¹²³]", filename, re.IGNORECASE)
        or root.resolve(strict=True) != root
    ):
        raise ValueError(
            "Use a plain file name without a path or extension, in a valid export directory."
        )
    target = root / f"{filename}.{fmt}"
    if target.is_symlink() or target.exists():
        raise ValueError("File already exists. Choose another name.")
    return target


def create_server(export_dir: Path | None = None, *, service: Service | None = None):
    try:
        from mcp.server import MCPServer
        from mcp.server.mcpserver.exceptions import ToolError
    except ImportError as exc:
        raise RuntimeError('Install MCP support: python -m pip install ".[mcp]"') from exc
    server = MCPServer("easy-arxiv")
    api = service or Service(cache_size=200)

    def tool(fn):
        @wraps(fn)
        def checked(*args, **kwargs):
            try:
                return fn(*args, **kwargs)
            except (ValueError, ArxivError, OSError) as exc:
                raise ToolError(str(exc)) from exc

        return server.tool(structured_output=True)(checked)

    @tool
    def search_papers(
        query: str,
        category: str | None = None,
        year: int | None = None,
        sort: Literal["relevance", "newest", "oldest", "updated"] = "relevance",
        start: int = 0,
        limit: int = 10,
        raw: bool = False,
    ) -> dict:
        """Find 1–50 arXiv records. Pass next_start as start. Use raw for arXiv syntax."""
        if not 1 <= limit <= 50:
            raise ValueError("limit must be 1–50")
        return api.search(
            query, category=category, year=year, sort=sort, start=start, limit=limit, raw=raw
        ).to_dict(brief=True)

    @tool
    def get_papers(ids: list[str]) -> dict:
        """Read full abstracts and metadata for 1–10 arXiv IDs, preserving versions."""
        if not 1 <= len(ids) <= 10:
            raise ValueError("Provide 1–10 IDs")
        return api.get_papers(ids).to_dict()

    if export_dir is not None:
        if not export_dir.is_absolute() or not export_dir.is_dir():
            raise ValueError("Use an existing absolute export directory.")
        root = export_dir.resolve(strict=True)

        @tool
        def export_papers(
            ids: list[str], format: Literal["md", "docx", "xlsx"], filename: str
        ) -> dict:
            """Save 1–100 selected papers. Give a new plain base name without an extension."""
            if not 1 <= len(ids) <= 100:
                raise ValueError("Provide 1–100 IDs")
            _target(root, filename, format)
            result = api.get_papers(ids)
            if result.missing_ids:
                raise ArxivError("Missing IDs: " + ", ".join(result.missing_ids))
            return asdict(
                render(result.papers, format=format, path=_target(root, filename, format))
            )

    return server


def main():
    parser = argparse.ArgumentParser(description="Start local arXiv MCP server")
    parser.add_argument(
        "--export-dir", type=Path, help="Existing absolute output directory (default: read only)"
    )
    args = parser.parse_args()
    try:
        server = create_server(args.export_dir)
    except (RuntimeError, ValueError, OSError) as exc:
        parser.error(str(exc))
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
