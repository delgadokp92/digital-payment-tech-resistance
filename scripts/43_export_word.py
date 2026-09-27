"""
Export the compiled Financial Innovation manuscript to Word (blind manuscript, no title page).

Same formatting as 27_export_to_word.py (Times New Roman 12 pt, double spacing, via
manuscript/reference_style.docx, which 27 creates). Figures and Tables 3–4 are inserted after the
paragraph that first cites them; Tables 1, 2, 5 and 6 are already in the text as pipe tables;
Table 3 goes in an appendix after the references.

Inputs:  manuscript/manuscript_full.txt (41_compile_manuscript.py), results/search2/* (42_figures_tables.py)
Outputs: manuscript/manuscript_FI.docx (full) and manuscript/manuscript_FI_blind.docx (for blind review)
"""

import sys, re, csv, subprocess
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

BASE = Path(Path(__file__).resolve().parent.parent)
R2   = BASE / 'results' / 'search2'
# compiled text -> output stem (blind: identifying passages removed by 41_compile_manuscript.py)
VARIANTS = {'manuscript_full.txt': 'manuscript_FI', 'manuscript_blind.txt': 'manuscript_FI_blind'}
DECL_SUBHEADS = ('Availability of data and materials', 'Competing interests', 'Funding',
                 "Authors' contributions", 'Acknowledgements')
REF_DOCX = BASE / 'manuscript' / 'reference_style.docx'

# (phrase in the paragraph after which the item goes, markdown to insert)
FIGURES = [
    ('The flow of records through each stage is shown in Figure 1.',
     R2 / 'Figure1_PRISMA.png', 1, 'PRISMA 2020 flow diagram'),
    ('is shown in Table 4.',
     R2 / 'Figure2_bertopic_themes.png', 2, 'Articles reached by each BERTopic theme'),
    ('The keyword co-occurrence network produced eight clusters',
     R2 / 'VOS_network.png', 3, 'VOSviewer keyword co-occurrence network (53 keywords, 8 clusters)'),
    ('The temporal overlay (Figure 4)',
     R2 / 'VOS_overlay.png', 4, 'VOSviewer temporal overlay (average publication year per keyword)'),
]
TABLE4_ANCHOR = 'is shown in Table 4.'


def csv_to_md(path):
    with open(path, newline='', encoding='utf-8-sig') as f:
        rows = list(csv.reader(f))
    clean = lambda c: c.replace('\n', ' ').replace('|', '\\|').strip()
    out = ['| ' + ' | '.join(clean(h) for h in rows[0]) + ' |', '| ' + ' | '.join('---' for _ in rows[0]) + ' |']
    out += ['| ' + ' | '.join(clean(c) for c in r) + ' |' for r in rows[1:]]
    return '\n'.join(out)


def headings(text):
    out = []
    for line in text.split('\n'):
        s = line.strip()
        if s in ('ABSTRACT', 'AI DISCLOSURE', 'REFERENCES', 'LIST OF ABBREVIATIONS', 'SUPPLEMENTARY INFORMATION', 'DECLARATIONS'):
            out.append('# ' + {'AI DISCLOSURE': 'AI Disclosure'}.get(s, s.capitalize()))
        elif s in DECL_SUBHEADS:
            out.append(f'## {s}')
        elif re.match(r'^\d+\.\d+\.\d+\.?\s+\S', s):
            out.append(f'### {s}')
        elif re.match(r'^\d+\.\d+\.?\s+[A-Z]', s) and len(s) < 110:
            out.append(f'## {s}')
        elif re.match(r'^\d+\.\s+[A-Z][A-Z ]+$', s):
            out.append(f'# {s}')
        elif re.match(r'^Table \d+\.\s', s):
            n, rest = s.split('.', 1)
            out.append(f'**{n}.**{rest}')
        elif s.startswith(('Keywords:', 'JEL Classification:')):
            k, v = s.split(':', 1)
            out.append(f'**{k}:**{v}')
        else:
            out.append(line)
    return '\n'.join(out)


def insert_after_paragraph(text, phrase, block):
    i = text.find(phrase)
    assert i >= 0, f'anchor not found: {phrase!r}'
    end = text.find('\n\n', i)
    end = len(text) if end < 0 else end
    return text[:end] + '\n\n' + block + text[end:]


def add_line_and_page_numbers(docx_path):
    """Continuous line numbering and a centred page number in the footer (Financial Innovation requires both)."""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    doc = Document(str(docx_path))
    for section in doc.sections:
        sect = section._sectPr
        for old in sect.findall(qn('w:lnNumType')):
            sect.remove(old)
        ln = OxmlElement('w:lnNumType')
        ln.set(qn('w:countBy'), '1')
        ln.set(qn('w:restart'), 'continuous')
        # schema order: lnNumType must come before pgNumType/cols/docGrid etc.
        anchor = next((sect.find(qn(t)) for t in ('w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign',
                                                   'w:noEndnote', 'w:titlePg', 'w:textDirection',
                                                   'w:bidi', 'w:rtlGutter', 'w:docGrid')
                       if sect.find(qn(t)) is not None), None)
        if anchor is not None:
            anchor.addprevious(ln)
        else:
            sect.append(ln)
        para = section.footer.paragraphs[0] if section.footer.paragraphs else section.footer.add_paragraph()
        para.text = ''
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run()
        for tag, attr in (('w:fldChar', 'begin'), ('w:instrText', ' PAGE '), ('w:fldChar', 'end')):
            el = OxmlElement(tag)
            if tag == 'w:fldChar':
                el.set(qn('w:fldCharType'), attr)
            else:
                el.set(qn('xml:space'), 'preserve')
                el.text = attr
            run._r.append(el)
    doc.save(str(docx_path))


def export(src, stem):
    MD, DOCX = BASE / 'manuscript' / f'{stem}.md', BASE / 'manuscript' / f'{stem}.docx'
    text = src.read_text(encoding='utf-8')
    body, refs = text.split('\nREFERENCES\n', 1)
    title, body = body.split('\n', 1) if body.startswith('TITLE: ') else ('', body)
    md = headings(body)
    if title:   # pandoc title block -> Word 'Title' style at the top of the document
        md = f'---\ntitle: "{title[len("TITLE: "):]}"\n---\n\n' + md

    t4 = '**Table 4.** Summary of BERTopic themes (98 articles, 641 content sentences)\n\n' + csv_to_md(R2 / 'table4_themes.csv')
    md = insert_after_paragraph(md, TABLE4_ANCHOR, t4)
    for phrase, img, n, cap in FIGURES:
        assert img.exists(), img
        md = insert_after_paragraph(md, phrase, f'![]({img.as_posix()}){{width=100%}}\n\n**Figure {n}.** {cap}')

    ref_md = '# References\n\n' + '\n\n'.join(r.strip() for r in refs.strip().split('\n\n'))
    appendix = ('# Appendix\n\n**Table 3.** Characteristics of the 98 included articles\n\n'
                + csv_to_md(R2 / 'table3_extraction.csv'))
    MD.write_text(md + '\n\n' + ref_md + '\n\n' + appendix + '\n', encoding='utf-8')

    cmd = ['pandoc', str(MD), '-f', 'markdown+pipe_tables', '-o', str(DOCX), '--wrap=none', '--standalone']
    if REF_DOCX.exists():
        cmd += ['--reference-doc', str(REF_DOCX)]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode:
        sys.exit(f'pandoc failed:\n{r.stderr}')
    if r.stderr.strip():
        print('pandoc:', r.stderr.strip())
    add_line_and_page_numbers(DOCX)
    print(f'Written: {DOCX.relative_to(BASE)} (line and page numbers added)')


def main():
    for src, stem in VARIANTS.items():
        export(BASE / 'manuscript' / src, stem)


if __name__ == '__main__':
    main()
