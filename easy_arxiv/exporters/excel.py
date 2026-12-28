COLUMNS = (
    "arxiv-id",
    "Published",
    "Title",
    "Last Author",
    "Authors",
    "abs page link",
    "pdf link",
    "Journal reference",
    "Comments",
    "Primary Category",
    "All Categories",
    "Abstract",
)


def write(papers, stream):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    book = Workbook()
    sheet = book.active
    sheet.title = "arXiv"
    sheet.append(COLUMNS)
    sheet.freeze_panes = "A2"
    for i, width in enumerate((23, 24, 55, 24, 45, 35, 35, 25, 30, 20, 25, 90), 1):
        sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.cell(1, i).font = Font(bold=True)
    for row, p in enumerate(papers, 2):
        values = (
            p.arxiv_id,
            p.published,
            p.title,
            p.authors[-1] if p.authors else "",
            ", ".join(p.authors),
            p.abs_url,
            p.pdf_url,
            p.journal_ref,
            p.comment,
            p.primary_category,
            ", ".join(p.categories),
            p.abstract,
        )
        for col, value in enumerate(values, 1):
            cell = sheet.cell(row, col, value)
            if value is not None:
                cell.data_type = "s"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    sheet.auto_filter.ref = sheet.dimensions
    book.save(stream)
