"""Generate PowerPoint presentations from article summaries using Boehringer template — v2."""

import io
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from lxml import etree
from summarizer import ArticleSummary

TEMPLATE_PATH = "templates/boehringer_template.pptx"

# Boehringer colors
C_DARK_GREEN = RGBColor(0x08, 0x31, 0x2A)
C_TEAL = RGBColor(0x00, 0x7A, 0x73)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT_GRAY = RGBColor(0xF2, 0xF2, 0xF2)
C_MID_GRAY = RGBColor(0x59, 0x59, 0x59)
C_ORANGE = RGBColor(0xE8, 0x5B, 0x2A)
C_BODY = RGBColor(0x1A, 0x1A, 0x1A)

# Layout indices in the Boehringer template
LAYOUT_TITLE_BRIGHT = 0
LAYOUT_ONE_CONTENT = 11
LAYOUT_TWO_CONTENTS = 17
LAYOUT_THREE_CONTENTS = 18


def _clear_all_slides(prs: Presentation):
    """Remove all slides from the presentation."""
    slide_id_lst = prs.slides._sldIdLst
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for sld_id in list(slide_id_lst):
        rId = sld_id.get(f"{{{ns}}}id")
        if rId:
            try:
                prs.part.drop_rel(rId)
            except Exception:
                pass
    for child in list(slide_id_lst):
        slide_id_lst.remove(child)


def _add_slide(prs: Presentation, layout_idx: int):
    return prs.slides.add_slide(prs.slide_layouts[layout_idx])


def _get_ph(slide, idx: int):
    for shape in slide.placeholders:
        if shape.placeholder_format.idx == idx:
            return shape
    return None


def _set_text(ph, text: str, font_size: int = None, bold: bool = None,
              color: RGBColor = None, alignment=None):
    tf = ph.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    if alignment:
        p.alignment = alignment
    run = p.add_run()
    run.text = text
    if font_size:
        run.font.size = Pt(font_size)
    if bold is not None:
        run.font.bold = bold
    if color:
        run.font.color.rgb = color


def _fill_tf(tf, lines: list[dict], clear: bool = True):
    """
    Fill text frame with structured lines.
    Each dict: {text, bold, size, color, indent}
    Empty text entries create spacer paragraphs.
    """
    if clear:
        tf.clear()
    tf.word_wrap = True
    first = True
    for line in lines:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        level = line.get("indent", 0)
        p.level = level
        if line.get("alignment"):
            p.alignment = line["alignment"]
        text = line.get("text", "")
        if not text:
            continue
        run = p.add_run()
        run.text = text
        if line.get("bold") is not None:
            run.font.bold = line["bold"]
        if line.get("size"):
            run.font.size = Pt(line["size"])
        if line.get("color"):
            run.font.color.rgb = line["color"]


def _footer(slide, layout_idx: int, text: str = "For Internal MSL Use Only"):
    """Set footer text. Try common footer placeholder indices."""
    for idx in [19, 21, 10]:
        ph = _get_ph(slide, idx)
        if ph:
            _set_text(ph, text, font_size=8)
            return


def _bullet_lines(content: str, heading: str, heading_color: RGBColor,
                  size: int = 12, spacer: bool = True) -> list[dict]:
    """Convert a paragraph of text into bullet line dicts."""
    lines = []
    if heading:
        lines.append({"text": heading, "bold": True, "size": 14, "color": heading_color})
        if spacer:
            lines.append({"text": "", "size": 5})
    for sent in content.replace("\n", " ").split(". "):
        sent = sent.strip()
        if sent:
            lines.append({
                "text": "• " + sent + ("." if not sent.endswith(".") else ""),
                "bold": False, "size": size, "color": C_BODY,
            })
    return lines


# ─── SLIDE 1: TITLE ────────────────────────────────────────────────────────────

def _slide1_title(prs, summary: ArticleSummary, keyword: str):
    slide = _add_slide(prs, LAYOUT_TITLE_BRIGHT)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        tf = title_ph.text_frame
        tf.clear()
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        t = summary.title
        run.text = t[:157] + "..." if len(t) > 160 else t
        run.font.size = Pt(20)
        run.font.bold = False
        run.font.color.rgb = C_DARK_GREEN

    sub_ph = _get_ph(slide, 1)
    if sub_ph:
        es = summary.executive_summary
        headline = es.get("headline", "")
        sub_text = f"Keyword: {keyword}"
        if headline:
            sub_text += f"  |  {headline[:120]}"
        _set_text(sub_ph, sub_text, font_size=10, color=C_MID_GRAY)

    _footer(slide, LAYOUT_TITLE_BRIGHT, "For Internal MSL Use Only  |  CONFIDENTIAL")


# ─── SLIDE 2: EXECUTIVE SUMMARY + STUDY DESIGN ─────────────────────────────────

def _slide2_exec_design(prs, summary: ArticleSummary):
    slide = _add_slide(prs, LAYOUT_TWO_CONTENTS)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        _set_text(title_ph, "Executive Summary & Study Design",
                  font_size=16, bold=True, color=C_DARK_GREEN)

    # Left: Executive Summary
    left = _get_ph(slide, 1)
    if left:
        es = summary.executive_summary
        snap = summary.study_snapshot
        sec_eps = snap.get("secondary_endpoints", [])

        lines = [
            {"text": "Executive Summary", "bold": True, "size": 15, "color": C_DARK_GREEN},
            {"text": "", "size": 5},
            {"text": es.get("headline", ""), "bold": True, "size": 13, "color": C_BODY},
            {"text": "", "size": 4},
            {"text": "Key Differentiator", "bold": True, "size": 12, "color": C_TEAL},
            {"text": es.get("key_differentiator", ""), "bold": False, "size": 11, "color": C_BODY},
            {"text": "", "size": 4},
            {"text": "Clinical Meaning", "bold": True, "size": 12, "color": C_TEAL},
            {"text": es.get("clinical_meaning", ""), "bold": False, "size": 11, "color": C_BODY},
        ]
        _fill_tf(left.text_frame, lines)

    # Right: Study Design + Endpoints
    right = _get_ph(slide, 16)
    if right:
        snap = summary.study_snapshot
        sec_eps = snap.get("secondary_endpoints", [])
        lines = [
            {"text": "Study Design & Endpoints", "bold": True, "size": 15, "color": C_DARK_GREEN},
            {"text": "", "size": 5},
            {"text": "Design", "bold": True, "size": 12, "color": C_TEAL},
            {"text": snap.get("design", ""), "bold": False, "size": 11, "color": C_BODY},
            {"text": "", "size": 4},
            {"text": "Primary Endpoint", "bold": True, "size": 12, "color": C_TEAL},
            {"text": snap.get("primary_endpoint", ""), "bold": False, "size": 11, "color": C_BODY},
            {"text": "", "size": 4},
            {"text": "Key Secondary Endpoints", "bold": True, "size": 12, "color": C_TEAL},
        ]
        for ep in sec_eps[:3]:
            lines.append({"text": "• " + ep, "bold": False, "size": 11, "color": C_BODY})
        _fill_tf(right.text_frame, lines)

    _footer(slide, LAYOUT_TWO_CONTENTS)


# ─── SLIDE 3: POPULATION + COMPARATOR ─────────────────────────────────────────

def _slide3_population(prs, summary: ArticleSummary):
    slide = _add_slide(prs, LAYOUT_TWO_CONTENTS)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        _set_text(title_ph, "1. Study Snapshot — Population & Treatment Arms",
                  font_size=15, bold=True, color=C_DARK_GREEN)

    snap = summary.study_snapshot

    # Left: Population details
    left = _get_ph(slide, 1)
    if left:
        inc = snap.get("inclusion_criteria", "").split(" / ")
        exc = snap.get("exclusion_criteria", "").split(" / ")
        lines = [
            {"text": "Population", "bold": True, "size": 14, "color": C_TEAL},
            {"text": snap.get("population", ""), "bold": False, "size": 12, "color": C_BODY},
            {"text": "", "size": 4},
            {"text": "Inclusion Criteria", "bold": True, "size": 12, "color": C_DARK_GREEN},
        ]
        for c in inc:
            c = c.strip()
            if c:
                lines.append({"text": "• " + c, "bold": False, "size": 11, "color": C_BODY})
        lines.append({"text": "", "size": 4})
        lines.append({"text": "Exclusion Criteria", "bold": True, "size": 12, "color": C_ORANGE})
        for c in exc:
            c = c.strip()
            if c:
                lines.append({"text": "• " + c, "bold": False, "size": 11, "color": C_BODY})
        _fill_tf(left.text_frame, lines)

    # Right: Treatment arms + Study duration
    right = _get_ph(slide, 16)
    if right:
        lines = [
            {"text": "Treatment Arms", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 5},
        ]
        for arm in snap.get("comparator", "").split("; "):
            arm = arm.strip()
            if arm:
                lines.append({"text": "• " + arm, "bold": False, "size": 12, "color": C_BODY})
        lines += [
            {"text": "", "size": 6},
            {"text": "Study Duration / Follow-up", "bold": True, "size": 12, "color": C_DARK_GREEN},
            {"text": snap.get("study_duration", ""), "bold": False, "size": 12, "color": C_BODY},
        ]
        _fill_tf(right.text_frame, lines)

    _footer(slide, LAYOUT_TWO_CONTENTS)


# ─── SLIDE 4: KEY RESULTS ──────────────────────────────────────────────────────

def _slide4_key_results(prs, summary: ArticleSummary):
    slide = _add_slide(prs, LAYOUT_TWO_CONTENTS)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        _set_text(title_ph, "2. Key Results", font_size=18, bold=True, color=C_DARK_GREEN)

    results = summary.key_results
    sec_results = results.get("secondary_endpoint_results", [])

    # Left: Primary + Secondary endpoint results
    left = _get_ph(slide, 1)
    if left:
        lines = [
            {"text": "Primary Endpoint Result", "bold": True, "size": 14, "color": C_DARK_GREEN},
            {"text": "", "size": 4},
            {"text": results.get("primary_endpoint_result", "N/A"),
             "bold": False, "size": 12, "color": C_BODY},
            {"text": "", "size": 6},
            {"text": "Secondary Endpoint Results", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 4},
        ]
        for r in sec_results[:3]:
            lines.append({"text": "• " + r, "bold": False, "size": 11, "color": C_BODY})
        _fill_tf(left.text_frame, lines)

    # Right: Safety + Subgroup
    right = _get_ph(slide, 16)
    if right:
        lines = [
            {"text": "Safety & Adverse Events", "bold": True, "size": 14, "color": C_ORANGE},
            {"text": "", "size": 4},
            {"text": results.get("ae", "N/A"), "bold": False, "size": 12, "color": C_BODY},
            {"text": "", "size": 6},
            {"text": "Subgroup Findings", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 4},
            {"text": results.get("subgroup", "Not reported"),
             "bold": False, "size": 11, "color": C_BODY},
        ]
        _fill_tf(right.text_frame, lines)

    _footer(slide, LAYOUT_TWO_CONTENTS)


# ─── SLIDE 5: CLINICAL RELEVANCE + EVIDENCE WEIGHT ────────────────────────────

def _slide5_clinical_evidence(prs, summary: ArticleSummary):
    slide = _add_slide(prs, LAYOUT_TWO_CONTENTS)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        _set_text(title_ph, "3–5. Clinical Relevance, Patient Segment & Evidence Weight",
                  font_size=14, bold=True, color=C_DARK_GREEN)

    left = _get_ph(slide, 1)
    if left:
        lines = [
            {"text": "3. Clinical Relevance", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 4},
            {"text": summary.clinical_relevance, "bold": False, "size": 12, "color": C_BODY},
            {"text": "", "size": 6},
            {"text": "4. Patient Segment", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 4},
        ]
        for sent in summary.patient_segment.replace("\n", " ").split(". "):
            sent = sent.strip()
            if sent:
                lines.append({"text": "• " + sent + ("." if not sent.endswith(".") else ""),
                              "bold": False, "size": 11, "color": C_BODY})
        _fill_tf(left.text_frame, lines)

    right = _get_ph(slide, 16)
    if right:
        lines = _bullet_lines(summary.evidence_weight, "5. Evidence Weight", C_TEAL, size=12)
        lines += [{"text": "", "size": 6}]
        lines += _bullet_lines(summary.korea_relevance, "6. Korea Relevance", C_ORANGE, size=11)
        _fill_tf(right.text_frame, lines)

    _footer(slide, LAYOUT_TWO_CONTENTS)


# ─── SLIDE 6: MSL TALKING POINTS ──────────────────────────────────────────────

def _slide6_msl(prs, summary: ArticleSummary):
    slide = _add_slide(prs, LAYOUT_ONE_CONTENT)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        _set_text(title_ph, "7. MSL Talking Points", font_size=18, bold=True, color=C_DARK_GREEN)

    content_ph = _get_ph(slide, 1)
    if content_ph:
        labels = ["Point 1 — Efficacy", "Point 2 — Safety / Tolerability", "Point 3 — Patient Selection"]
        lines = [
            {"text": "Ready-to-use at HCP interactions:", "bold": True, "size": 13, "color": C_MID_GRAY},
            {"text": "", "size": 6},
        ]
        for i, (label, point) in enumerate(zip(labels, summary.msl_talking_points[:3])):
            lines.append({"text": label, "bold": True, "size": 14, "color": C_TEAL})
            lines.append({"text": "\u201c" + point + "\u201d",
                          "bold": False, "size": 12, "color": C_BODY})
            if i < 2:
                lines.append({"text": "", "size": 6})
        _fill_tf(content_ph.text_frame, lines)

    _footer(slide, LAYOUT_ONE_CONTENT)


# ─── SLIDE 7: ANTICIPATED Q&A + REFERENCE ─────────────────────────────────────

def _slide7_qa_ref(prs, summary: ArticleSummary):
    slide = _add_slide(prs, LAYOUT_TWO_CONTENTS)
    title_ph = _get_ph(slide, 0)
    if title_ph:
        _set_text(title_ph, "8. Anticipated Q&A  |  Reference",
                  font_size=16, bold=True, color=C_DARK_GREEN)

    # Left: Q&A (first 3)
    left = _get_ph(slide, 1)
    if left:
        lines = [
            {"text": "Top Anticipated Questions", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 4},
        ]
        for i, qa in enumerate(summary.anticipated_qa[:3], 1):
            q = qa.get("question", "")
            a = qa.get("answer", "")
            lines.append({"text": f"Q{i}: {q}", "bold": True, "size": 12, "color": C_DARK_GREEN})
            lines.append({"text": "→ " + a, "bold": False, "size": 11, "color": C_BODY})
            lines.append({"text": "", "size": 4})
        _fill_tf(left.text_frame, lines)

    # Right: Q&A 4-5 + Reference
    right = _get_ph(slide, 16)
    if right:
        lines = [
            {"text": "Additional Questions", "bold": True, "size": 14, "color": C_TEAL},
            {"text": "", "size": 4},
        ]
        for i, qa in enumerate(summary.anticipated_qa[3:5], 4):
            q = qa.get("question", "")
            a = qa.get("answer", "")
            lines.append({"text": f"Q{i}: {q}", "bold": True, "size": 12, "color": C_DARK_GREEN})
            lines.append({"text": "→ " + a, "bold": False, "size": 11, "color": C_BODY})
            lines.append({"text": "", "size": 4})
        lines += [
            {"text": "", "size": 6},
            {"text": "Reference", "bold": True, "size": 13, "color": C_DARK_GREEN},
            {"text": "", "size": 3},
            {"text": summary.authors_citation, "bold": False, "size": 10, "color": C_MID_GRAY},
            {"text": f"PMID: {summary.pmid}  |  pubmed.ncbi.nlm.nih.gov/{summary.pmid}/",
             "bold": False, "size": 10, "color": C_TEAL},
            {"text": "", "size": 4},
            {"text": "For internal MSL use only. Not for promotional use.",
             "bold": False, "size": 9, "color": C_MID_GRAY},
        ]
        _fill_tf(right.text_frame, lines)

    _footer(slide, LAYOUT_TWO_CONTENTS, "For Internal MSL Use Only  |  CONFIDENTIAL")


# ─── MAIN ──────────────────────────────────────────────────────────────────────

def generate_ppt(summary: ArticleSummary, keyword: str) -> bytes:
    """Generate a 7-slide Boehringer-branded PowerPoint."""
    prs = Presentation(TEMPLATE_PATH)
    _clear_all_slides(prs)

    _slide1_title(prs, summary, keyword)
    _slide2_exec_design(prs, summary)
    _slide3_population(prs, summary)
    _slide4_key_results(prs, summary)
    _slide5_clinical_evidence(prs, summary)
    _slide6_msl(prs, summary)
    _slide7_qa_ref(prs, summary)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
