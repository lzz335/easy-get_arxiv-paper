"""Terminal interface. Keep stdout safe for piping into another program."""

import argparse
import json
import sys
from dataclasses import asdict
from pathlib import Path

from . import ArxivError, ExportError, export_papers, get_papers, search
from .query import SORTS


class Parser(argparse.ArgumentParser):
    def error(self, message):
        raise ValueError(message)


def _parser():
    parser = Parser(prog="arxiv-search", description="Search arXiv metadata or fetch IDs.")
    parser.add_argument("query", nargs="?", help="Keyword or phrase")
    parser.add_argument("--ids", nargs="+", help="Fetch specific arXiv IDs in given order")
    parser.add_argument("--raw", action="store_true", help="Use native arXiv expression")
    parser.add_argument("--category", help="e.g. cs.CL")
    parser.add_argument("--year", type=int, help="UTC submission year")
    parser.add_argument("--sort", choices=SORTS, default="relevance")
    parser.add_argument("--start", type=int, default=0)
    parser.add_argument("--limit", type=int, default=10)
    parser.add_argument("--output", type=Path, help="New file (.json, .md, .xlsx, .docx)")
    parser.add_argument("--json", action="store_true", help="Print JSON to stdout")
    return parser


def _print_json(data, stream):
    payload = json.dumps(data, ensure_ascii=False) + "\n"
    if hasattr(stream, "buffer"):
        stream.buffer.write(payload.encode("utf-8"))
    else:
        stream.write(payload)


def main(argv=None):
    parser = _parser()
    argv = sys.argv[1:] if argv is None else argv
    if not argv:
        parser.print_help()
        return 0
    try:
        args = parser.parse_args(argv)
        if args.ids:
            if (
                args.query is not None
                or args.raw
                or args.year is not None
                or args.category
                or args.start
                or args.sort != "relevance"
                or args.limit != 10
            ):
                raise ValueError("Use --ids without search options.")
            result = get_papers(args.ids)
            if result.missing_ids and args.output:
                raise ArxivError("Missing IDs: " + ", ".join(result.missing_ids))
        else:
            if not args.query:
                raise ValueError("Provide a query or --ids")
            result = search(
                args.query,
                raw=args.raw,
                category=args.category,
                year=args.year,
                sort=args.sort,
                start=args.start,
                limit=args.limit,
            )
        data = result.to_dict()
        if args.output:
            fmt = args.output.suffix.lower().lstrip(".")
            data["export"] = asdict(export_papers(result.papers, format=fmt, path=args.output))
        if args.json:
            _print_json(data, sys.stdout)
        else:
            for item in result.papers:
                print(f"{item.arxiv_id}  {item.title}\n  {item.abs_url}")
            print(f"{len(result.papers)} paper(s)")
            if data.get("next_start") is not None:
                print(f"Next: --start {data['next_start']}")
            for msg in data.get("warnings", []):
                print(msg, file=sys.stderr)
            if data.get("missing_ids"):
                print("Missing IDs: " + ", ".join(data["missing_ids"]), file=sys.stderr)
            if args.output:
                print(data["export"]["path"])
        return 0
    except (ValueError, ArxivError) as exc:
        error = {
            "code": getattr(exc, "code", "invalid_argument"),
            "message": str(exc),
            "retryable": getattr(exc, "retryable", False),
        }
        if "--json" in argv:
            _print_json(error, sys.stderr)
        else:
            print(error["message"], file=sys.stderr)
        return 4 if isinstance(exc, ExportError) else 3 if isinstance(exc, ArxivError) else 2


if __name__ == "__main__":
    raise SystemExit(main())
