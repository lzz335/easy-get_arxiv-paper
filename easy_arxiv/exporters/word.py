def write(papers, stream):
    from docx import Document

    doc = Document()
    doc.add_heading(f"arXiv 论文清单 · {len(papers)} 篇", 0)
    for i, p in enumerate(papers):
        if i:
            doc.add_page_break()
        doc.add_heading(p.title, 1)
        doc.add_paragraph(", ".join(p.authors))
        doc.add_paragraph(f"{p.published}  ·  {', '.join(p.categories)}")
        doc.add_paragraph(p.abs_url)
        doc.add_paragraph(p.pdf_url)
        if p.journal_ref:
            doc.add_paragraph("期刊信息　" + p.journal_ref)
        if p.comment:
            doc.add_paragraph("作者备注　" + p.comment)
        doc.add_heading("摘要", 2)
        doc.add_paragraph(p.abstract)
    doc.save(stream)
