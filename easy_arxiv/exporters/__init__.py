from pathlib import Path

from ..models import ExportError, ExportResult, Paper
from . import excel, json_exporter, markdown, word

_WRITERS = {
    "docx": word.write,
    "xlsx": excel.write,
    "md": markdown.write,
    "json": json_exporter.write,
}


def export_papers(papers: list[Paper], *, format: str, path: str | Path) -> ExportResult:
    """Render supplied records offline. Never replace an existing file."""
    target = Path(path)
    if format not in _WRITERS or target.suffix.lower() != "." + format:
        raise ValueError("Use a matching .docx, .xlsx, .md or .json file name")
    try:
        stream = target.open("xb")
    except OSError as exc:
        raise ExportError(f"Cannot create {target}: {exc}") from exc
    try:
        with stream:
            _WRITERS[format](papers, stream)
    except BaseException as exc:
        target.unlink(missing_ok=True)
        if isinstance(exc, ImportError):
            raise ExportError('Install Office support: python -m pip install ".[office]"') from exc
        if isinstance(exc, Exception):
            raise ExportError(f"Export failed: {exc}") from exc
        raise
    return ExportResult(str(target.absolute()), len(papers), format)
