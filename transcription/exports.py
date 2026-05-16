"""
exports.py  —  PDF and DOCX export for DocAI clinical documents
Place this file at:  transcription/exports.py
"""

import io
from datetime import datetime

# ── ReportLab imports ──────────────────────────────────────────────────────────
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.colors import HexColor, white, black
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, KeepTogether
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.platypus import Flowable

# ── python-docx imports ────────────────────────────────────────────────────────
from docx import Document as DocxDocument
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ══════════════════════════════════════════════════════════════════════════════
#  COLOUR PALETTE  (matches the dark UI — printed in a clean light scheme)
# ══════════════════════════════════════════════════════════════════════════════
C_NAVY      = HexColor('#0d1b2a')
C_TEAL      = HexColor('#0ea5a0')
C_TEAL_DARK = HexColor('#0a7a76')
C_SLATE     = HexColor('#8fa3b8')
C_WHITE     = HexColor('#ffffff')
C_BG_LIGHT  = HexColor('#f0f4f8')
C_BG_SECTION= HexColor('#e8f4f4')
C_BORDER    = HexColor('#d0dde8')
C_TEXT      = HexColor('#1a2e42')
C_TEXT_DIM  = HexColor('#4d6478')

# Section accent colours (left border stripe)
SECTION_COLORS = {
    'chief_complaint': HexColor('#0ea5a0'),
    'history':         HexColor('#3b82f6'),
    'examination':     HexColor('#8fa3b8'),
    'diagnosis':       HexColor('#e05b5b'),
    'prescription':    HexColor('#e0a025'),
    'treatment_plan':  HexColor('#2eb87c'),
    'follow_up':       HexColor('#8b5cf6'),
}

SECTION_LABELS = {
    'chief_complaint': 'Chief Complaint',
    'history':         'History of Present Illness',
    'examination':     'Physical Examination',
    'diagnosis':       'Diagnosis',
    'prescription':    'Prescription',
    'treatment_plan':  'Treatment Plan',
    'follow_up':       'Follow-up Instructions',
}


# ══════════════════════════════════════════════════════════════════════════════
#  CUSTOM FLOWABLES
# ══════════════════════════════════════════════════════════════════════════════

class ColorBar(Flowable):
    """A thin coloured left-border bar beside section content."""
    def __init__(self, color, width=3, height=40):
        super().__init__()
        self.color  = color
        self.width  = width
        self.height = height

    def draw(self):
        self.canv.setFillColor(self.color)
        self.canv.rect(0, 0, self.width, self.height, fill=1, stroke=0)


class HeaderBanner(Flowable):
    """Full-width dark navy header banner drawn directly on the canvas."""
    def __init__(self, width, doc_title, facility, date_str):
        super().__init__()
        self.banner_w = width
        self.doc_title = doc_title
        self.facility  = facility
        self.date_str  = date_str
        self.height    = 28 * mm

    def draw(self):
        c = self.canv
        w, h = self.banner_w, self.height

        # Background
        c.setFillColor(C_NAVY)
        c.rect(0, 0, w, h, fill=1, stroke=0)

        # Teal accent strip at top
        c.setFillColor(C_TEAL)
        c.rect(0, h - 3, w, 3, fill=1, stroke=0)

        # Logo square
        sq = 10 * mm
        margin = 6 * mm
        c.setFillColor(C_TEAL)
        c.roundRect(margin, h/2 - sq/2, sq, sq, 2, fill=1, stroke=0)
        c.setFillColor(C_WHITE)
        c.setFont('Helvetica-Bold', 9)
        c.drawCentredString(margin + sq/2, h/2 - 3, 'Rx')

        # Title
        c.setFillColor(C_WHITE)
        c.setFont('Helvetica-Bold', 13)
        c.drawString(margin + sq + 4*mm, h/2 + 3*mm, self.doc_title)

        # Subtitle
        c.setFillColor(C_SLATE)
        c.setFont('Helvetica', 8)
        c.drawString(margin + sq + 4*mm, h/2 - 3*mm, self.facility)

        # Date on the right
        c.setFillColor(C_WHITE)
        c.setFont('Helvetica', 8)
        c.drawRightString(w - margin, h/2 - 2, self.date_str)


# ══════════════════════════════════════════════════════════════════════════════
#  PDF STYLES
# ══════════════════════════════════════════════════════════════════════════════

def build_styles():
    s = {}

    s['section_heading'] = ParagraphStyle(
        'section_heading',
        fontName='Helvetica-Bold',
        fontSize=8,
        textColor=C_TEXT_DIM,
        spaceAfter=2,
        spaceBefore=0,
        leading=12,
        leftIndent=0,
        letterSpacing=1.2,
        textTransform='uppercase',
    )

    s['body'] = ParagraphStyle(
        'body',
        fontName='Helvetica',
        fontSize=10,
        textColor=C_TEXT,
        spaceAfter=4,
        spaceBefore=2,
        leading=15,
        leftIndent=0,
    )

    s['body_italic'] = ParagraphStyle(
        'body_italic',
        parent=s['body'],
        fontName='Helvetica-Oblique',
        textColor=C_TEXT_DIM,
    )

    s['meta_key'] = ParagraphStyle(
        'meta_key',
        fontName='Helvetica-Bold',
        fontSize=8,
        textColor=C_TEXT_DIM,
        leading=12,
    )

    s['meta_val'] = ParagraphStyle(
        'meta_val',
        fontName='Helvetica',
        fontSize=9,
        textColor=C_TEXT,
        leading=12,
    )

    s['footer'] = ParagraphStyle(
        'footer',
        fontName='Helvetica',
        fontSize=7,
        textColor=C_SLATE,
        alignment=TA_CENTER,
    )

    s['watermark_notice'] = ParagraphStyle(
        'watermark_notice',
        fontName='Helvetica-Bold',
        fontSize=7,
        textColor=HexColor('#2eb87c'),
        alignment=TA_RIGHT,
    )

    return s


# ══════════════════════════════════════════════════════════════════════════════
#  PDF GENERATION
# ══════════════════════════════════════════════════════════════════════════════

def generate_pdf(doc) -> bytes:
    """
    Generate a clinical PDF for a ClinicalDocument model instance.
    Returns raw PDF bytes.

    Usage in views.py:
        from .exports import generate_pdf
        pdf_bytes = generate_pdf(doc)
        return HttpResponse(pdf_bytes, content_type='application/pdf',
                            headers={'Content-Disposition': f'attachment; filename="clinical_{doc.pk}.pdf"'})
    """
    buffer = io.BytesIO()

    PAGE_W, PAGE_H = A4
    margin_lr = 18 * mm
    margin_tb = 16 * mm
    usable_w  = PAGE_W - 2 * margin_lr

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=margin_lr,
        rightMargin=margin_lr,
        topMargin=margin_tb,
        bottomMargin=margin_tb + 8 * mm,
        title=f"Clinical Document — {doc.patient_name or 'Patient'}",
        author="DocAI System",
        subject="Clinical Documentation",
    )

    styles = build_styles()
    story  = []

    # ── Header banner ──────────────────────────────────────────────────────────
    date_str = doc.created_at.strftime('%B %d, %Y  %H:%M')
    banner = HeaderBanner(
        width=usable_w,
        doc_title='Clinical Documentation Report',
        facility='DocAI — Automated Medical Transcription System',
        date_str=date_str,
    )
    story.append(banner)
    story.append(Spacer(1, 5 * mm))

    # ── Patient metadata table ─────────────────────────────────────────────────
    doctor_name = (
        doc.transcript.audio.doctor.get_full_name()
        or doc.transcript.audio.doctor.username
    )
    status_text = 'APPROVED' if doc.is_approved else 'DRAFT — PENDING REVIEW'
    status_color = C_TEAL_DARK if doc.is_approved else HexColor('#c07000')

    meta_data = [
        [
            Paragraph('PATIENT', styles['meta_key']),
            Paragraph(doc.patient_name or '—', styles['meta_val']),
            Paragraph('PHYSICIAN', styles['meta_key']),
            Paragraph(doctor_name, styles['meta_val']),
        ],
        [
            Paragraph('DOCUMENT ID', styles['meta_key']),
            Paragraph(f'DOCAI-{doc.pk:05d}', styles['meta_val']),
            Paragraph('STATUS', styles['meta_key']),
            Paragraph(f'<font color="#{status_color.hexval()[2:]}">{status_text}</font>', styles['meta_val']),
        ],
        [
            Paragraph('DATE CREATED', styles['meta_key']),
            Paragraph(doc.created_at.strftime('%d %B %Y'), styles['meta_val']),
            Paragraph('LAST UPDATED', styles['meta_key']),
            Paragraph(doc.updated_at.strftime('%d %B %Y  %H:%M'), styles['meta_val']),
        ],
    ]

    col_w = usable_w / 4
    meta_table = Table(meta_data, colWidths=[col_w * 0.6, col_w * 1.4, col_w * 0.6, col_w * 1.4])
    meta_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), C_BG_LIGHT),
        ('BOX',        (0, 0), (-1, -1), 0.5, C_BORDER),
        ('INNERGRID',  (0, 0), (-1, -1), 0.3, C_BORDER),
        ('TOPPADDING',    (0,0),(-1,-1), 5),
        ('BOTTOMPADDING', (0,0),(-1,-1), 5),
        ('LEFTPADDING',   (0,0),(-1,-1), 8),
        ('RIGHTPADDING',  (0,0),(-1,-1), 8),
        ('ROWBACKGROUNDS',(0,0),(-1,-1), [C_BG_LIGHT, C_WHITE]),
        ('ROUNDEDCORNERS',(0,0),(-1,-1), [3,3,3,3]),
    ]))

    story.append(meta_table)
    story.append(Spacer(1, 6 * mm))

    # ── Divider ────────────────────────────────────────────────────────────────
    story.append(HRFlowable(width='100%', thickness=1, color=C_BORDER, spaceAfter=5*mm))

    # ── Clinical sections ──────────────────────────────────────────────────────
    sections = [
        ('chief_complaint', doc.chief_complaint),
        ('history',         doc.history),
        ('examination',     doc.examination),
        ('diagnosis',       doc.diagnosis),
        ('prescription',    doc.prescription),
        ('treatment_plan',  doc.treatment_plan),
        ('follow_up',       doc.follow_up),
    ]

    for key, content in sections:
        label = SECTION_LABELS[key]
        color = SECTION_COLORS[key]
        text  = (content or '').strip()

        if not text:
            text = 'Not recorded.'

        # Build a table with a coloured left stripe + content
        hex_color = color.hexval()

        heading_para = Paragraph(label, styles['section_heading'])
        body_text    = text.replace('\n', '<br/>')
        content_para = Paragraph(body_text, styles['body'] if content else styles['body_italic'])

        inner = Table(
            [[heading_para], [content_para]],
            colWidths=[usable_w - 6*mm],
        )
        inner.setStyle(TableStyle([
            ('LEFTPADDING',   (0,0),(-1,-1), 8),
            ('RIGHTPADDING',  (0,0),(-1,-1), 8),
            ('TOPPADDING',    (0,0),(-1,-1), 6),
            ('BOTTOMPADDING', (0,0),(-1,-1), 6),
        ]))

        # Outer table: colour stripe | content
        outer = Table(
            [[inner]],
            colWidths=[usable_w],
        )
        outer.setStyle(TableStyle([
            ('LEFTPADDING',   (0,0),(-1,-1), 0),
            ('RIGHTPADDING',  (0,0),(-1,-1), 0),
            ('TOPPADDING',    (0,0),(-1,-1), 0),
            ('BOTTOMPADDING', (0,0),(-1,-1), 0),
            ('BACKGROUND',    (0,0),(-1,-1), C_WHITE),
            ('BOX',           (0,0),(-1,-1), 0.5, C_BORDER),
            ('LINEAFTER',     (0,0),(0,-1),  4,   color),   # thick left stripe (rendered as left line)
        ]))

        # Actually draw the left stripe using LINEBEFORE on the content col
        outer.setStyle(TableStyle([
            ('LINEBEFORE',    (0,0),(0,-1), 4, color),
            ('BOX',           (0,0),(-1,-1), 0.5, C_BORDER),
            ('BACKGROUND',    (0,0),(-1,-1), C_WHITE),
            ('LEFTPADDING',   (0,0),(-1,-1), 0),
            ('RIGHTPADDING',  (0,0),(-1,-1), 0),
            ('TOPPADDING',    (0,0),(-1,-1), 0),
            ('BOTTOMPADDING', (0,0),(-1,-1), 0),
        ]))

        story.append(KeepTogether([outer, Spacer(1, 3*mm)]))

    # ── AI info footer note ────────────────────────────────────────────────────
    story.append(Spacer(1, 4 * mm))
    story.append(HRFlowable(width='100%', thickness=0.5, color=C_BORDER, spaceAfter=3*mm))

    if doc.is_approved:
        notice = Paragraph('✓  Document approved and finalised by physician', styles['watermark_notice'])
    else:
        notice = Paragraph('⚠  DRAFT — This document has not yet been approved by a physician', styles['footer'])

    story.append(notice)
    story.append(Spacer(1, 2*mm))
    story.append(Paragraph(
        f'Generated by DocAI Clinical Transcription System · '
        f'AI Engine: OpenAI Whisper + spaCy · '
        f'Printed: {datetime.now().strftime("%d %b %Y %H:%M")}',
        styles['footer']
    ))

    # ── Page number callback ───────────────────────────────────────────────────
    def add_page_number(canvas, doc_obj):
        canvas.saveState()
        canvas.setFont('Helvetica', 7)
        canvas.setFillColor(C_SLATE)
        w, h = A4
        canvas.drawRightString(w - margin_lr, 8*mm, f'Page {doc_obj.page}')
        canvas.drawString(margin_lr, 8*mm, f'DOCAI-{doc.pk:05d}  ·  CONFIDENTIAL')
        canvas.restoreState()

    pdf.build(story, onFirstPage=add_page_number, onLaterPages=add_page_number)

    buffer.seek(0)
    return buffer.read()


# ══════════════════════════════════════════════════════════════════════════════
#  DOCX GENERATION
# ══════════════════════════════════════════════════════════════════════════════

def _set_cell_bg(cell, hex_color: str):
    """Set background colour of a table cell (python-docx workaround)."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color.lstrip('#'))
    tcPr.append(shd)


def _add_border(cell, sides=('top','bottom','left','right'), color='D0DDE8', size=4):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side in sides:
        border = OxmlElement(f'w:{side}')
        border.set(qn('w:val'),   'single')
        border.set(qn('w:sz'),    str(size))
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), color.lstrip('#'))
        tcBorders.append(border)
    tcPr.append(tcBorders)


def generate_docx(doc) -> bytes:
    """
    Generate a clinical DOCX for a ClinicalDocument instance.
    Returns raw .docx bytes.
    """
    d = DocxDocument()

    # ── Page margins ───────────────────────────────────────────────────────────
    for section in d.sections:
        section.top_margin    = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin   = Cm(2.0)
        section.right_margin  = Cm(2.0)

    # ── Header ─────────────────────────────────────────────────────────────────
    header = d.sections[0].header
    hpara  = header.paragraphs[0]
    hpara.text = 'DocAI Clinical Transcription System'
    hpara.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hrun = hpara.runs[0]
    hrun.font.size  = Pt(8)
    hrun.font.color.rgb = RGBColor(0x8f, 0xa3, 0xb8)

    # ── Title banner (coloured table) ──────────────────────────────────────────
    banner_table = d.add_table(rows=1, cols=1)
    banner_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = banner_table.rows[0].cells[0]
    _set_cell_bg(cell, '#0d1b2a')

    para = cell.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = para.add_run('CLINICAL DOCUMENTATION REPORT')
    run.font.bold   = True
    run.font.size   = Pt(14)
    run.font.color.rgb = RGBColor(0xff, 0xff, 0xff)

    sub = cell.add_paragraph('DocAI — Automated Medical Transcription System')
    sub.alignment = WD_ALIGN_PARAGRAPH.LEFT
    subrun = sub.runs[0]
    subrun.font.size = Pt(9)
    subrun.font.color.rgb = RGBColor(0x8f, 0xa3, 0xb8)

    cell.paragraphs[0].paragraph_format.space_before = Pt(8)
    sub.paragraph_format.space_after = Pt(8)

    d.add_paragraph()  # spacer

    # ── Metadata table ─────────────────────────────────────────────────────────
    doctor_name = (
        doc.transcript.audio.doctor.get_full_name()
        or doc.transcript.audio.doctor.username
    )
    meta_rows = [
        ('Patient',       doc.patient_name or '—',
         'Physician',     doctor_name),
        ('Document ID',   f'DOCAI-{doc.pk:05d}',
         'Status',        'APPROVED' if doc.is_approved else 'DRAFT'),
        ('Date Created',  doc.created_at.strftime('%d %B %Y'),
         'Last Updated',  doc.updated_at.strftime('%d %B %Y %H:%M')),
    ]

    mt = d.add_table(rows=len(meta_rows), cols=4)
    mt.style = 'Table Grid'
    mt.alignment = WD_TABLE_ALIGNMENT.CENTER

    for r_idx, (k1, v1, k2, v2) in enumerate(meta_rows):
        row = mt.rows[r_idx]
        for c_idx, (txt, bold) in enumerate([(k1, True),(v1, False),(k2, True),(v2, False)]):
            cell = row.cells[c_idx]
            para = cell.paragraphs[0]
            para.clear()
            run  = para.add_run(txt)
            run.font.size = Pt(9)
            run.font.bold = bold
            if bold:
                run.font.color.rgb = RGBColor(0x4d, 0x64, 0x78)
            _set_cell_bg(cell, 'f0f4f8' if r_idx % 2 == 0 else 'ffffff')

    d.add_paragraph()

    # ── Clinical sections ──────────────────────────────────────────────────────
    DOCX_SECTION_COLORS = {
        'chief_complaint': RGBColor(0x0e, 0xa5, 0xa0),
        'history':         RGBColor(0x3b, 0x82, 0xf6),
        'examination':     RGBColor(0x8f, 0xa3, 0xb8),
        'diagnosis':       RGBColor(0xe0, 0x5b, 0x5b),
        'prescription':    RGBColor(0xe0, 0xa0, 0x25),
        'treatment_plan':  RGBColor(0x2e, 0xb8, 0x7c),
        'follow_up':       RGBColor(0x8b, 0x5c, 0xf6),
    }

    sections = [
        ('chief_complaint', doc.chief_complaint),
        ('history',         doc.history),
        ('examination',     doc.examination),
        ('diagnosis',       doc.diagnosis),
        ('prescription',    doc.prescription),
        ('treatment_plan',  doc.treatment_plan),
        ('follow_up',       doc.follow_up),
    ]

    for key, content in sections:
        label = SECTION_LABELS[key]
        color = DOCX_SECTION_COLORS[key]
        text  = (content or 'Not recorded.').strip()

        # Section heading
        heading = d.add_paragraph()
        heading.paragraph_format.space_before = Pt(10)
        heading.paragraph_format.space_after  = Pt(2)
        hrun = heading.add_run(label.upper())
        hrun.font.bold  = True
        hrun.font.size  = Pt(8)
        hrun.font.color.rgb = color

        # Coloured underline via a 1-row table
        sec_table = d.add_table(rows=1, cols=1)
        sec_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = sec_table.rows[0].cells[0]

        # Left border = section colour
        tc   = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for side, clr, sz in [
            ('left',   f'{color.red:02x}{color.green:02x}{color.blue:02x}', 18),
            ('top',    'D0DDE8', 4),
            ('bottom', 'D0DDE8', 4),
            ('right',  'D0DDE8', 4),
        ]:
            b = OxmlElement(f'w:{side}')
            b.set(qn('w:val'),   'single')
            b.set(qn('w:sz'),    str(sz))
            b.set(qn('w:space'), '0')
            b.set(qn('w:color'), clr)
            tcBorders.append(b)
        tcPr.append(tcBorders)

        para = cell.paragraphs[0]
        para.paragraph_format.left_indent   = Cm(0.3)
        para.paragraph_format.space_before  = Pt(4)
        para.paragraph_format.space_after   = Pt(4)

        for line in text.split('\n'):
            if line.strip():
                run = para.add_run(line.strip())
                run.font.size = Pt(10)
                para.add_run('\n')

    # ── Footer notice ──────────────────────────────────────────────────────────
    d.add_paragraph()
    footer_para = d.add_paragraph()
    footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    frun = footer_para.add_run(
        f'Generated by DocAI · OpenAI Whisper + spaCy · '
        f'{datetime.now().strftime("%d %b %Y %H:%M")} · '
        f'{"APPROVED" if doc.is_approved else "DRAFT — NOT YET APPROVED"}'
    )
    frun.font.size = Pt(7)
    frun.font.color.rgb = RGBColor(0x8f, 0xa3, 0xb8)
    frun.font.italic = True

    # ── Write to bytes ─────────────────────────────────────────────────────────
    buffer = io.BytesIO()
    d.save(buffer)
    buffer.seek(0)
    return buffer.read()