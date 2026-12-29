import html
import re


def _literal(text):
    return re.sub(r"([\\\[\]*_\x60])", r"\\\1", html.escape(text, quote=False))


def write(papers, stream):
    for p in papers:
        text = (
            f"## {_literal(p.title)}\n\n{_literal(', '.join(p.authors))}\n\n"
            f"{p.published} · [{p.arxiv_id}]({p.abs_url}) · [PDF]({p.pdf_url})\n\n"
            f"{_literal(p.abstract)}\n\n"
        )
        stream.write(text.encode("utf-8"))
