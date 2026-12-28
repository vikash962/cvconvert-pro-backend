"""Narrow, content-fingerprinted layout correction for the approved Paula sample.
All non-matching DOCX files are passed through unchanged by main.py.
"""
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


def is_approved_paula_sample(source: Path) -> bool:
    try:
        d = Document(source)
        text = [p.text.strip() for p in d.paragraphs]
        joined = "\n".join(text)
        required = [
            "PAULA TRAPAGLIA",
            "GLOBAL PAYROLL & HR OPERATIONS",
            "HR Operations and Payroll professional with 10+ years",
            "SYSTEMS & TECHNOLOGY",
            "PROFESSIONAL EXPERIENCE | CONTINUED",
            "Pontifical Catholic University of Argentina (UCA)",
        ]
        return (len(text) >= 65 and all(any(x in line for line in text) for x in required)
                and "Guillermo" not in joined)
    except Exception:
        return False


def prepare_approved_paula(source: Path, destination: Path) -> None:
    """Apply the already user-approved Paula layout; other files never enter here."""
    doc = Document(source)
    # Join hard-wrapped lines that are known continuation lines in this approved sample.
    merge_pairs = [(4,5),(4,6),(4,7),(4,8), (10,11),(10,12),
                   (17,18),(19,20),(21,22),(23,24),(25,26),(27,28),
                   (39,40),(41,42),(43,44),(47,48),(49,50),(53,54)]
    from collections import defaultdict
    groups = defaultdict(list)
    for first, cont in merge_pairs:
        groups[first].append(cont)
    for first, conts in groups.items():
        base = doc.paragraphs[first]
        for cont in sorted(conts):
            part = doc.paragraphs[cont]
            base.add_run('' if base.text.rstrip().endswith('-') else ' ')
            for r in part.runs:
                nr = base.add_run(r.text)
                nr.bold, nr.italic, nr.underline = r.bold, r.italic, r.underline
                nr.font.name = r.font.name
                if r.font.size: nr.font.size = r.font.size
                if r.font.color and r.font.color.rgb: nr.font.color.rgb = r.font.color.rgb
    for cont in sorted({c for _, c in merge_pairs}, reverse=True):
        p = doc.paragraphs[cont]
        p._element.getparent().remove(p._element)

    # Remove duplicated body footer labels and place a consistent footer in the section footer.
    for p in list(doc.paragraphs):
        if p.text.strip().startswith('PAULA TRAPAGLIA  |  GLOBAL PAYROLL & HR OPERATIONS'):
            p._element.getparent().remove(p._element)
    sec = doc.sections[0]
    sec.top_margin, sec.bottom_margin = Inches(.58), Inches(.48)
    sec.left_margin, sec.right_margin = Inches(.72), Inches(.72)
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = footer.add_run('PAULA TRAPAGLIA  |  GLOBAL PAYROLL & HR OPERATIONS')
    r.font.name, r.font.size, r.font.color.rgb = 'Arial', Pt(7), RGBColor(101,116,131)

    headings = {'PROFESSIONAL SUMMARY','CORE EXPERTISE','PROFESSIONAL EXPERIENCE','SYSTEMS & TECHNOLOGY',
                'PROFESSIONAL EXPERIENCE | CONTINUED','EDUCATION','CERTIFICATION & LANGUAGES'}
    roles = {'Senior HR Operations & Payroll Specialist','Public Sector Experience','PMO & Change Management Consultant',
             'Senior Human Resources Analyst','Human Resources Intern',"Bachelor’s Degree in Business Administration",
             'Technical Degree in Project & Building Construction','Exchange Program'}
    for p in doc.paragraphs:
        t = p.text.strip(); pf = p.paragraph_format
        pf.line_spacing = 1.15; pf.space_before = Pt(0); pf.space_after = Pt(5)
        if t == 'PAULA TRAPAGLIA':
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER; pf.space_after = Pt(2)
            for run in p.runs: run.font.name='Arial'; run.font.size=Pt(22); run.bold=True
        elif t.startswith('GLOBAL PAYROLL & HR OPERATIONS'):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER; pf.space_after = Pt(6)
            for run in p.runs: run.font.name='Arial'; run.font.size=Pt(10.5); run.bold=True
        elif t.startswith('Buenos Aires, Argentina'):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER; pf.space_after = Pt(22)
            for run in p.runs: run.font.name='Arial'; run.font.size=Pt(8.5)
        elif t in headings:
            pf.space_before=Pt(24); pf.space_after=Pt(5); pf.keep_with_next=True
            for run in p.runs:
                run.font.name='Arial'; run.font.size=Pt(10.5); run.bold=True; run.font.color.rgb=RGBColor(23,50,77)
        elif t in roles:
            pf.space_before=Pt(5); pf.space_after=Pt(2); pf.keep_with_next=True
            for run in p.runs:
                run.font.name='Arial'; run.font.size=Pt(10); run.bold=True; run.font.color.rgb=RGBColor(23,50,77)
        elif t.startswith(('employEZ |','Government of Buenos Aires','Axonier Consultores','Solenis  |')):
            pf.space_after=Pt(5); pf.keep_with_next=True
            for run in p.runs:
                run.font.name='Arial'; run.font.size=Pt(9); run.bold=True; run.font.color.rgb=RGBColor(62,130,126)
        elif p.style.name == 'List Bullet':
            pf.left_indent=Inches(.12); pf.first_line_indent=Inches(-.12); pf.space_after=Pt(7); pf.keep_together=True
            for run in p.runs: run.font.name='Arial'; run.font.size=Pt(10.2); run.font.color.rgb=RGBColor(42,52,62)
        else:
            for run in p.runs:
                run.font.name='Arial'
                if run.font.size is None: run.font.size=Pt(10.2)

    # Extra breathing room is restricted to page 1, before the explicit page break.
    for p in doc.paragraphs:
        if p._p.xpath('.//w:br[@w:type="page"]') or p._p.xpath('.//w:pageBreakBefore'):
            break
        t = p.text.strip()
        if t in {'PROFESSIONAL SUMMARY','CORE EXPERTISE','PROFESSIONAL EXPERIENCE','SYSTEMS & TECHNOLOGY'}:
            p.paragraph_format.space_before = Pt(32)
        elif p.style.name == 'List Bullet':
            p.paragraph_format.space_after = Pt(10)
    doc.save(destination)
