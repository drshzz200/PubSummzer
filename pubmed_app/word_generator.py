"""Generate Word documents from article summaries matching the Short Announcement template."""

import io
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from summarizer import ArticleSummary

TEMPLATE_PATH = "templates/short_announcement.docx"

# Boehringer color palette
COLOR_DARK_GREEN = RGBColor(0x08, 0x31, 0x2A)
COLOR_TEAL = RGBColor(0x00, 0x7A, 0x73)
COLOR_ORANGE = RGBColor(0xE8, 0x5B, 0x2A)
COLOR_BLACK = RGBColor(0x00, 0x00, 0x00)
COLOR_GRAY = RGBColor(0x59, 0x59, 0x59)
COLOR_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def _set_cell_bg(cell, hex_color: str):
    """Set table cell background color."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _set_para_border_bottom(para, color: str = "007A73", size: int = 4):
    """Add a bottom border to a paragraph."""
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def generate_word_document(summary: ArticleSummary) -> bytes:
    """Generate a Word document for the given article summary."""
    doc = Document(TEMPLATE_PATH)

    # Clear all existing content
    for para in doc.paragraphs:
        p = para._element
        p.getparent().remove(p)
    for table in doc.tables:
        tbl = table._element
        tbl.getparent().remove(tbl)

    # ─── Helper functions ─────────────────────────────────────────────────────

    def add_title(text: str):
        p = doc.add_paragraph(style="Title")
        run = p.add_run(text)
        run.font.color.rgb = COLOR_DARK_GREEN
        run.font.size = Pt(24)
        run.font.bold = False

    def add_heading(text: str, color: RGBColor = None):
        p = doc.add_paragraph(style="Heading 2")
        run = p.add_run(text)
        run.font.color.rgb = color or COLOR_TEAL
        run.font.size = Pt(12)
        run.font.bold = True
        _set_para_border_bottom(p, color="007A73", size=6)
        return p

    def add_body(text: str, bold_prefix: str = "", prefix_color: RGBColor = None):
        p = doc.add_paragraph(style="Normal")
        if bold_prefix:
            run_bold = p.add_run(bold_prefix + ": ")
            run_bold.font.bold = True
            run_bold.font.size = Pt(10)
            run_bold.font.color.rgb = prefix_color or COLOR_DARK_GREEN
        run = p.add_run(text)
        run.font.size = Pt(10)
        run.font.color.rgb = COLOR_BLACK
        return p

    def add_bullet(text: str, bold_prefix: str = "", prefix_color: RGBColor = None):
        p = doc.add_paragraph(style="List Bullet")
        if bold_prefix:
            rb = p.add_run(bold_prefix + ": ")
            rb.font.bold = True
            rb.font.size = Pt(10)
            rb.font.color.rgb = prefix_color or COLOR_TEAL
        run = p.add_run(text)
        run.font.size = Pt(10)
        return p

    def add_table_2col(rows_data: list[tuple[str, str]],
                       header_bg: str = "08312A",
                       header_fg: RGBColor = None) -> None:
        """Add a 2-column label/value table."""
        table = doc.add_table(rows=len(rows_data), cols=2)
        table.style = "Table Grid"
        for i, (label, value) in enumerate(rows_data):
            row = table.rows[i]
            row.cells[0].width = Cm(5)
            row.cells[1].width = Cm(11)
            _set_cell_bg(row.cells[0], header_bg)
            p_l = row.cells[0].paragraphs[0]
            rl = p_l.add_run(label)
            rl.font.bold = True
            rl.font.color.rgb = header_fg or COLOR_WHITE
            rl.font.size = Pt(10)
            p_v = row.cells[1].paragraphs[0]
            rv = p_v.add_run(str(value))
            rv.font.size = Pt(10)

    # ─── TITLE ────────────────────────────────────────────────────────────────
    add_title(summary.title)

    p_cit = doc.add_paragraph(style="Normal")
    r_cit = p_cit.add_run(summary.authors_citation)
    r_cit.font.size = Pt(9)
    r_cit.font.color.rgb = COLOR_GRAY
    r_cit.font.italic = True
    p_cit.paragraph_format.space_after = Pt(6)

    p_url = doc.add_paragraph(style="Normal")
    r_url = p_url.add_run(f"PubMed: https://pubmed.ncbi.nlm.nih.gov/{summary.pmid}/")
    r_url.font.size = Pt(9)
    r_url.font.color.rgb = COLOR_TEAL
    r_url.font.underline = True
    p_url.paragraph_format.space_after = Pt(14)

    # ─── EXECUTIVE SUMMARY ────────────────────────────────────────────────────
    add_heading("Executive Summary")
    es = summary.executive_summary

    # Highlighted headline box (shaded paragraph)
    p_hl = doc.add_paragraph(style="Normal")
    pPr = p_hl._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "E8F5F4")
    pPr.append(shd)
    r_hl = p_hl.add_run(es.get("headline", ""))
    r_hl.font.bold = True
    r_hl.font.size = Pt(11)
    r_hl.font.color.rgb = COLOR_DARK_GREEN
    p_hl.paragraph_format.space_before = Pt(4)
    p_hl.paragraph_format.space_after = Pt(6)

    add_body(es.get("key_differentiator", ""), bold_prefix="Key Differentiator", prefix_color=COLOR_TEAL)
    add_body(es.get("clinical_meaning", ""), bold_prefix="Clinical Meaning", prefix_color=COLOR_TEAL)
    doc.add_paragraph()

    # ─── 1. STUDY SNAPSHOT ────────────────────────────────────────────────────
    add_heading("1. Study Snapshot")
    snap = summary.study_snapshot

    # Secondary endpoints as joined string
    sec_eps = snap.get("secondary_endpoints", [])
    sec_ep_str = "\n".join(f"  • {ep}" for ep in sec_eps) if sec_eps else "Not specified"

    snapshot_rows = [
        ("Study Design", snap.get("design", "")),
        ("Primary Endpoint", snap.get("primary_endpoint", "")),
        ("Secondary Endpoints\n(Top 3)", sec_ep_str),
        ("Population", snap.get("population", "")),
        ("Inclusion Criteria", snap.get("inclusion_criteria", "")),
        ("Exclusion Criteria", snap.get("exclusion_criteria", "")),
        ("Study Duration", snap.get("study_duration", "")),
        ("Treatment Arms", snap.get("comparator", "")),
    ]
    add_table_2col(snapshot_rows, header_bg="08312A")
    doc.add_paragraph()

    # ─── 2. KEY RESULTS ───────────────────────────────────────────────────────
    add_heading("2. Key Results")
    results = summary.key_results

    sec_results = results.get("secondary_endpoint_results", [])
    sec_results_str = "\n".join(f"  • {r}" for r in sec_results) if sec_results else "Not reported"

    result_rows = [
        ("Primary Endpoint\nResult", results.get("primary_endpoint_result", "N/A")),
        ("Secondary Endpoint\nResults", sec_results_str),
        ("Adverse Events (AE)\n& Safety", results.get("ae", "N/A")),
        ("Subgroup Findings", results.get("subgroup", "N/A")),
    ]
    add_table_2col(result_rows, header_bg="007A73")
    doc.add_paragraph()

    # ─── 3. CLINICAL RELEVANCE ────────────────────────────────────────────────
    add_heading("3. Clinical Relevance")
    p_cr = doc.add_paragraph(style="Normal")
    r_cr = p_cr.add_run(summary.clinical_relevance)
    r_cr.font.size = Pt(10)
    r_cr.font.color.rgb = COLOR_BLACK
    r_cr.font.bold = False
    p_cr.paragraph_format.space_after = Pt(8)
    doc.add_paragraph()

    # ─── 4. PATIENT SEGMENT RELEVANCE ─────────────────────────────────────────
    add_heading("4. Patient Segment Relevance")
    add_body(summary.patient_segment)
    doc.add_paragraph()

    # ─── 5. EVIDENCE WEIGHT ───────────────────────────────────────────────────
    add_heading("5. Evidence Weight")
    add_body(summary.evidence_weight)
    doc.add_paragraph()

    # ─── 6. KOREA RELEVANCE ───────────────────────────────────────────────────
    add_heading("6. Korea Relevance")
    add_body(summary.korea_relevance)
    doc.add_paragraph()

    # ─── 7. MSL TALKING POINTS ────────────────────────────────────────────────
    add_heading("7. MSL Talking Points")
    point_labels = ["Efficacy", "Safety / Tolerability", "Patient Selection"]
    for idx, (label, point) in enumerate(zip(point_labels, summary.msl_talking_points[:3]), 1):
        add_bullet(point, bold_prefix=f"Point {idx} — {label}")
    doc.add_paragraph()

    # ─── 8. ANTICIPATED Q&A ───────────────────────────────────────────────────
    add_heading("8. Anticipated Q&A")
    for i, qa in enumerate(summary.anticipated_qa[:5], 1):
        q_text = qa.get("question", "")
        a_text = qa.get("answer", "")
        # Question
        p_q = doc.add_paragraph(style="Normal")
        rq_num = p_q.add_run(f"Q{i}: ")
        rq_num.font.bold = True
        rq_num.font.size = Pt(10)
        rq_num.font.color.rgb = COLOR_DARK_GREEN
        rq_text = p_q.add_run(q_text)
        rq_text.font.size = Pt(10)
        rq_text.font.bold = True
        rq_text.font.color.rgb = COLOR_BLACK
        # Answer
        p_a = doc.add_paragraph(style="Normal")
        ra_label = p_a.add_run("  → ")
        ra_label.font.bold = True
        ra_label.font.size = Pt(10)
        ra_label.font.color.rgb = COLOR_TEAL
        ra_text = p_a.add_run(a_text)
        ra_text.font.size = Pt(10)
        ra_text.font.color.rgb = COLOR_BLACK
        p_a.paragraph_format.space_after = Pt(6)
    doc.add_paragraph()

    # ─── FOOTER DISCLAIMER ────────────────────────────────────────────────────
    p_disc = doc.add_paragraph(style="Normal")
    r_disc = p_disc.add_run(
        "For internal MSL use only. Based on published literature; not for promotional use. "
        "Always refer to the latest approved prescribing information."
    )
    r_disc.font.size = Pt(8)
    r_disc.font.color.rgb = COLOR_GRAY
    r_disc.font.italic = True

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
