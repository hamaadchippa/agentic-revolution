import os
import tempfile
from datetime import date
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

# ── Color palette ────────────────────────────────────────────────────────────
C_DARK   = RGBColor(0x0D, 0x1F, 0x35)
C_BLUE   = RGBColor(0x00, 0x38, 0x65)
C_GREEN  = RGBColor(0x00, 0xC8, 0x05)
C_GREEN2 = RGBColor(0x00, 0x96, 0x04)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT  = RGBColor(0xF0, 0xF2, 0xF5)
C_GRAY   = RGBColor(0x6B, 0x77, 0x85)
C_TEXT   = RGBColor(0x1B, 0x1C, 0x1D)
C_MUTED  = RGBColor(0xAA, 0xBB, 0xCC)
C_TEAL   = RGBColor(0x00, 0xB4, 0xD8)
C_ORANGE = RGBColor(0xF7, 0x85, 0x1E)
C_PURPLE = RGBColor(0x7C, 0x3A, 0xED)
C_RED    = RGBColor(0xE5, 0x39, 0x35)
C_LBLUE  = RGBColor(0x1E, 0x88, 0xE5)

BADGE_COLORS = [C_TEAL, C_ORANGE, C_PURPLE, C_GREEN2, C_RED, C_LBLUE]

# Slide dimensions: 16:9 widescreen
W = Inches(13.33)
H = Inches(7.5)

FOOTER_H  = Inches(0.32)
FOOTER_TOP = H - FOOTER_H


# ── Helpers ──────────────────────────────────────────────────────────────────

def _set_bg(slide, color: RGBColor):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(1, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    return shape


def _add_text(slide, text, left, top, width, height, font_size,
              bold=False, color=C_TEXT, align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txBox


def _add_bullets(slide, items, left, top, width, height,
                 font_size=10.5, color=C_TEXT, bullet_char="▸", spacing_pt=6):
    """Render a list of strings as bullet points in a textbox."""
    if isinstance(items, str):
        items = [items]
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(spacing_pt if i > 0 else 0)
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = f"{bullet_char}  {item}"
        run.font.size = Pt(font_size)
        run.font.color.rgb = color
        run.font.name = "Calibri"
    return txBox


def _section_label(slide, text, left, top, width, bg_color):
    h = Inches(0.28)
    _add_rect(slide, left, top, width, h, bg_color)
    _add_text(slide, text.upper(), left + Inches(0.12), top + Inches(0.02),
              width - Inches(0.15), h, font_size=7, bold=True, color=C_WHITE)


def _footer(slide, text):
    _add_rect(slide, 0, FOOTER_TOP, W, FOOTER_H, C_BLUE)
    _add_text(slide, text, Inches(0.4), FOOTER_TOP + Inches(0.04),
              W - Inches(0.8), FOOTER_H, font_size=7.5, color=C_MUTED, align=PP_ALIGN.CENTER)


# ── Slide 1: Title ───────────────────────────────────────────────────────────

def _slide_title(prs, blank, data):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, C_DARK)

    _add_rect(slide, 0, 0, Inches(0.18), H, C_GREEN)
    _add_text(slide, "ServiceNow", W - Inches(2.5), Inches(0.28),
              Inches(2.3), Inches(0.4), 11, bold=True, color=C_GREEN, align=PP_ALIGN.RIGHT)

    _add_text(slide, "AI Opportunity\nAssessment",
              Inches(0.5), Inches(1.5), Inches(8), Inches(2.4),
              54, bold=True, color=C_WHITE)

    _add_text(slide, data["company_name"],
              Inches(0.5), Inches(3.95), Inches(9), Inches(0.9),
              36, color=C_GREEN)

    _add_rect(slide, Inches(0.5), Inches(4.9), Inches(5), Inches(0.04), C_GRAY)

    _add_text(slide, "Strategic AI Use Cases Aligned to the ServiceNow Platform",
              Inches(0.5), Inches(5.05), Inches(9), Inches(0.5),
              14, color=RGBColor(0xC8, 0xD8, 0xE8))

    _add_text(slide, date.today().strftime("%B %Y"),
              Inches(0.5), Inches(5.65), Inches(4), Inches(0.4),
              11, color=C_GRAY)


# ── Slide 2: Company Overview ─────────────────────────────────────────────────

def _slide_overview(prs, blank, data):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, C_WHITE)

    # Header
    _add_rect(slide, 0, 0, W, Inches(1.25), C_BLUE)
    _add_text(slide, "Company Overview", Inches(0.45), Inches(0.1),
              Inches(9), Inches(0.6), 28, bold=True, color=C_WHITE)
    _add_text(slide, data["company_name"].upper(), Inches(0.45), Inches(0.72),
              Inches(9), Inches(0.35), 10, bold=True, color=C_GREEN)

    # Overview paragraph
    overview_top = Inches(1.42)
    _add_rect(slide, Inches(0.4), overview_top, Inches(12.5), Inches(1.55), C_LIGHT)
    _add_text(slide, data.get("company_overview", ""),
              Inches(0.6), overview_top + Inches(0.12), Inches(12.1), Inches(1.3),
              13, color=C_TEXT)

    # Key facts
    facts_label_top = Inches(3.15)
    _add_text(slide, "KEY FACTS", Inches(0.4), facts_label_top,
              Inches(3), Inches(0.3), 9, bold=True, color=C_BLUE)

    facts = data.get("key_facts", [])
    col_w = Inches(3.0)
    gap   = Inches(0.2)
    start = Inches(0.4)
    box_h = Inches(2.7)
    box_top = Inches(3.3)

    for idx, fact in enumerate(facts[:4]):
        left = start + idx * (col_w + gap)
        _add_rect(slide, left, box_top, col_w, box_h, C_DARK)
        _add_rect(slide, left, box_top, col_w, Inches(0.06), C_GREEN)
        _add_text(slide, fact,
                  left + Inches(0.15), box_top + Inches(0.18),
                  col_w - Inches(0.3), box_h - Inches(0.25),
                  11.5, color=C_WHITE)

    _footer(slide, "CONFIDENTIAL  |  ServiceNow AI Opportunity Assessment")


# ── Slide 3: Executive Summary ───────────────────────────────────────────────

def _slide_exec_summary(prs, blank, data):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, C_WHITE)

    es = data.get("executive_summary", {})

    # Header
    _add_rect(slide, 0, 0, W, Inches(1.25), C_DARK)
    _add_text(slide, "Executive Summary", Inches(0.45), Inches(0.1),
              Inches(9), Inches(0.6), 28, bold=True, color=C_WHITE)
    _add_text(slide, data["company_name"].upper(), Inches(0.45), Inches(0.72),
              Inches(9), Inches(0.35), 10, bold=True, color=C_GREEN)

    body_top = Inches(1.38)

    # ── Left column: Strategic Context ───────────────────────────────────────
    left_l  = Inches(0.32)
    col_w_l = Inches(6.1)
    right_l = Inches(6.58)
    col_w_r = W - right_l - Inches(0.32)

    # Strategic context narrative box
    _section_label(slide, "Strategic Context", left_l, body_top, col_w_l, C_BLUE)
    ctx_box_h = Inches(1.4)
    _add_rect(slide, left_l, body_top + Inches(0.28), col_w_l, ctx_box_h, C_LIGHT)
    _add_text(slide, es.get("strategic_context", ""),
              left_l + Inches(0.15), body_top + Inches(0.38),
              col_w_l - Inches(0.3), ctx_box_h - Inches(0.15),
              11.5, color=C_TEXT)

    # Top priorities
    pri_top = body_top + ctx_box_h + Inches(0.55)
    _section_label(slide, "Top AI Priorities", left_l, pri_top, col_w_l, C_BLUE)
    priorities = es.get("top_priorities", [])
    for idx, pri in enumerate(priorities[:3]):
        t = pri_top + Inches(0.34) + idx * Inches(1.1)
        _add_rect(slide, left_l, t, col_w_l, Inches(0.96), C_LIGHT)
        _add_rect(slide, left_l, t, Inches(0.06), Inches(0.96), BADGE_COLORS[idx % len(BADGE_COLORS)])
        _add_text(slide, pri,
                  left_l + Inches(0.2), t + Inches(0.12),
                  col_w_l - Inches(0.3), Inches(0.72),
                  11, color=C_TEXT)

    # ── Right column: Why ServiceNow + Use Case Grid ──────────────────────────

    # Why ServiceNow box
    _section_label(slide, "Why ServiceNow", right_l, body_top, col_w_r, C_GREEN2)
    why_h = Inches(1.4)
    _add_rect(slide, right_l, body_top + Inches(0.28), col_w_r, why_h, C_DARK)
    _add_rect(slide, right_l, body_top + Inches(0.28), col_w_r, Inches(0.06), C_GREEN)
    _add_text(slide, es.get("why_servicenow", ""),
              right_l + Inches(0.15), body_top + Inches(0.42),
              col_w_r - Inches(0.3), why_h - Inches(0.2),
              11.5, color=C_WHITE)

    # Use case summary mini-grid
    uc_label_top = body_top + why_h + Inches(0.55)
    _section_label(slide, "Use Cases in This Assessment", right_l, uc_label_top, col_w_r, C_GRAY)

    use_cases = data.get("use_cases", [])
    cell_w = (col_w_r - Inches(0.1)) / 2
    cell_h = Inches(0.78)
    cell_gap = Inches(0.08)

    for idx, uc in enumerate(use_cases[:6]):
        row = idx // 2
        col = idx % 2
        t = uc_label_top + Inches(0.34) + row * (cell_h + cell_gap)
        l = right_l + col * (cell_w + cell_gap)
        badge = BADGE_COLORS[idx % len(BADGE_COLORS)]
        _add_rect(slide, l, t, cell_w, cell_h, C_LIGHT)
        _add_rect(slide, l, t, cell_w, Inches(0.05), badge)
        # Number
        _add_text(slide, str(idx + 1), l + Inches(0.08), t + Inches(0.12),
                  Inches(0.25), Inches(0.3), 9, bold=True, color=badge)
        _add_text(slide, uc.get("title", ""),
                  l + Inches(0.3), t + Inches(0.1),
                  cell_w - Inches(0.38), cell_h - Inches(0.18),
                  9, color=C_TEXT)

    _footer(slide, "CONFIDENTIAL  |  ServiceNow AI Opportunity Assessment")


# ── Slides 4–N: Use Cases ─────────────────────────────────────────────────────

def _slide_use_case(prs, blank, uc, num, total):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, C_WHITE)

    badge = BADGE_COLORS[(num - 1) % len(BADGE_COLORS)]

    # ── Header bar ──────────────────────────────────────────────────────────
    hdr_h = Inches(1.2)
    _add_rect(slide, 0, 0, W, hdr_h, C_DARK)

    # Number badge
    _add_rect(slide, Inches(0.32), Inches(0.22), Inches(0.6), Inches(0.6), badge)
    _add_text(slide, str(num), Inches(0.32), Inches(0.22), Inches(0.6), Inches(0.6),
              20, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

    # Title
    _add_text(slide, uc.get("title", ""),
              Inches(1.1), Inches(0.1), Inches(10.8), Inches(0.8),
              24, bold=True, color=C_WHITE)

    # AI capability pill
    ai_cap = uc.get("ai_capability", "")
    _add_rect(slide, Inches(1.1), Inches(0.88), Inches(5.0), Inches(0.24), badge)
    _add_text(slide, ai_cap.upper(), Inches(1.2), Inches(0.89), Inches(4.8), Inches(0.22),
              7.5, bold=True, color=C_WHITE)

    # ── Layout constants ─────────────────────────────────────────────────────
    body_top  = hdr_h + Inches(0.18)
    body_bot  = FOOTER_TOP - Inches(0.12)
    body_h    = body_bot - body_top          # ~5.68"
    row_h     = body_h / 2 - Inches(0.08)   # ~2.76"
    gap       = Inches(0.16)

    left_l  = Inches(0.32)
    col_w_l = Inches(6.1)
    right_l = left_l + col_w_l + gap
    col_w_r = W - right_l - Inches(0.32)

    label_h   = Inches(0.28)
    box_pad   = Inches(0.14)
    content_h = row_h - label_h - Inches(0.06)

    # Row tops
    row1_top = body_top
    row2_top = body_top + row_h + gap

    # ── Left col – row 1: Business Challenge ────────────────────────────────
    _section_label(slide, "Business Challenge", left_l, row1_top, col_w_l, C_BLUE)
    _add_rect(slide, left_l, row1_top + label_h, col_w_l, content_h, C_LIGHT)
    _add_bullets(slide, uc.get("business_challenge", []),
                 left_l + box_pad, row1_top + label_h + box_pad,
                 col_w_l - box_pad * 2, content_h - box_pad * 2,
                 font_size=11, color=C_TEXT)

    # ── Left col – row 2: Competitor Context ────────────────────────────────
    _section_label(slide, "Current Landscape / Competitors", left_l, row2_top, col_w_l, C_GRAY)
    _add_rect(slide, left_l, row2_top + label_h, col_w_l, content_h, C_LIGHT)
    _add_bullets(slide, uc.get("competitor_context", []),
                 left_l + box_pad, row2_top + label_h + box_pad,
                 col_w_l - box_pad * 2, content_h - box_pad * 2,
                 font_size=11, color=C_TEXT)

    # ── Right col – row 1: ServiceNow Solution ──────────────────────────────
    _section_label(slide, "ServiceNow Solution", right_l, row1_top, col_w_r, C_GREEN2)
    _add_rect(slide, right_l, row1_top + label_h, col_w_r, content_h, C_LIGHT)
    _add_bullets(slide, uc.get("servicenow_solution", []),
                 right_l + box_pad, row1_top + label_h + box_pad,
                 col_w_r - box_pad * 2, content_h - box_pad * 2,
                 font_size=11, color=C_TEXT)

    # ── Right col – row 2: Business Value (dark bg) ─────────────────────────
    _add_rect(slide, right_l, row2_top, col_w_r, content_h + label_h, C_DARK)
    _add_rect(slide, right_l, row2_top, col_w_r, Inches(0.06), badge)
    _add_text(slide, "BUSINESS VALUE",
              right_l + box_pad, row2_top + Inches(0.1),
              col_w_r - box_pad * 2, Inches(0.22),
              7.5, bold=True, color=badge)
    _add_bullets(slide, uc.get("business_value", []),
                 right_l + box_pad, row2_top + Inches(0.36),
                 col_w_r - box_pad * 2, content_h - Inches(0.1),
                 font_size=11, color=C_WHITE)

    _footer(slide, f"Use Case {num} of {total}  |  CONFIDENTIAL  |  ServiceNow AI Opportunity Assessment")


# ── Final Slide: Next Steps ───────────────────────────────────────────────────

def _slide_next_steps(prs, blank, data):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, C_DARK)

    _add_rect(slide, 0, 0, Inches(0.18), H, C_GREEN)
    _add_text(slide, "ServiceNow", W - Inches(2.5), Inches(0.28),
              Inches(2.3), Inches(0.4), 11, bold=True, color=C_GREEN, align=PP_ALIGN.RIGHT)

    _add_text(slide, "Ready to Explore?",
              Inches(0.5), Inches(1.4), Inches(10), Inches(1.2),
              48, bold=True, color=C_WHITE)

    _add_text(slide, data["company_name"],
              Inches(0.5), Inches(2.65), Inches(9), Inches(0.7),
              28, color=C_GREEN)

    _add_rect(slide, Inches(0.5), Inches(3.45), Inches(5), Inches(0.04), C_GRAY)

    steps = [
        "Schedule a discovery call to validate priorities",
        "Demo NowAssist and AI Agents in your environment",
        "Build a tailored ROI model for top 3 use cases",
    ]
    for i, step in enumerate(steps):
        top = Inches(3.65) + i * Inches(0.75)
        _add_rect(slide, Inches(0.5), top + Inches(0.06), Inches(0.38), Inches(0.38), C_GREEN)
        _add_text(slide, str(i + 1), Inches(0.5), top + Inches(0.06), Inches(0.38), Inches(0.38),
                  14, bold=True, color=C_DARK, align=PP_ALIGN.CENTER)
        _add_text(slide, step, Inches(1.05), top, Inches(9), Inches(0.5),
                  16, color=RGBColor(0xC8, 0xD8, 0xE8))


# ── Entry point ───────────────────────────────────────────────────────────────

def build_presentation(data: dict) -> str:
    prs = Presentation()
    prs.slide_width = W
    prs.slide_height = H

    blank = prs.slide_layouts[6]

    _slide_title(prs, blank, data)
    _slide_overview(prs, blank, data)
    _slide_exec_summary(prs, blank, data)
    for i, uc in enumerate(data["use_cases"]):
        _slide_use_case(prs, blank, uc, i + 1, len(data["use_cases"]))
    _slide_next_steps(prs, blank, data)

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pptx")
    prs.save(tmp.name)
    return tmp.name
