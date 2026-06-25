"""
Slide archetype renderers.
Each build_* function receives:
  slide   – a python-pptx Slide object (already added to the presentation)
  pal     – the chosen palette dict (keys: primary, secondary, accent, background, text)
  content – the slide's dict from the JSON payload
"""

from pptx.util import Inches, Pt, Cm, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt, Cm
from pptx.chart.data import ChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx import presentation as _prs_mod
import pptx.oxml.ns as _ns
from lxml import etree
import math

# ── slide dimensions (widescreen 16:9) ──────────────────────────────────────
W = Cm(25.4)
H = Cm(14.29)
MARGIN = Cm(1.2)


# ── colour helpers ───────────────────────────────────────────────────────────

def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _fill(shape, hex_str: str):
    shape.fill.solid()
    shape.fill.fore_color.rgb = _rgb(hex_str)


def _no_border(shape):
    shape.line.fill.background()


def _text(tf, text, size, bold=False, color="FFFFFF", align=PP_ALIGN.LEFT, italic=False):
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color)


def _add_textbox(slide, x, y, w, h, text, size, bold=False, color="000000",
                  align=PP_ALIGN.LEFT, italic=False, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color)
    return tb


def _add_bullet_textbox(slide, x, y, w, h, items, size, color="000000"):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = f"• {item}"
        run.font.size = Pt(size)
        run.font.color.rgb = _rgb(color)


def _bg(slide, hex_str: str):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = _rgb(hex_str)


def _add_rounded_rect(slide, x, y, w, h, fill_hex, radius=Cm(0.3)):
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h
    )
    _fill(shape, fill_hex)
    _no_border(shape)
    shape.adjustments[0] = 0.05
    return shape


def _add_oval(slide, x, y, w, h, fill_hex):
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, w, h)
    _fill(shape, fill_hex)
    _no_border(shape)
    return shape


def _add_hexagon(slide, x, y, w, h, fill_hex):
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, x, y, w, h)
    _fill(shape, fill_hex)
    _no_border(shape)
    return shape


def _add_rect(slide, x, y, w, h, fill_hex):
    from pptx.enum.shapes import MSO_SHAPE
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    _fill(shape, fill_hex)
    _no_border(shape)
    return shape


def _add_freeform_triangle(slide, points, fill_hex):
    """Add a freeform polygon (triangle/diagonal) from a list of (x,y) Emu tuples."""
    builder = slide.shapes.build_freeform(*points[0])
    for pt in points[1:]:
        builder.add_line_segment(*pt)
    shape = builder.convert_to_shape()
    _fill(shape, fill_hex)
    _no_border(shape)
    return shape


def _safe_title(content: dict) -> str:
    return content.get("title") or ""


def _safe(content: dict, key: str, default="") -> str:
    v = content.get(key)
    return v if v is not None else default


# ── Archetype A — COVER ──────────────────────────────────────────────────────

def build_A(slide, pal, content):
    _bg(slide, pal["background"])

    # Full-width primary bar (top third)
    bar_h = int(H * 0.45)
    bar = _add_rect(slide, 0, 0, W, bar_h, pal["primary"])

    # Decorative hexagon — top-right corner
    hex_size = Cm(5)
    _add_hexagon(slide, W - hex_size - Cm(0.5), -Cm(1),
                 hex_size, hex_size, pal["secondary"])

    # Decorative oval — bottom-left
    _add_oval(slide, -Cm(1.5), H - Cm(4),
              Cm(5), Cm(5), pal["accent"])

    # Accent strip (diagonal feel via narrow rect at bottom of bar)
    strip_h = Cm(0.35)
    _add_rect(slide, 0, bar_h - strip_h, W, strip_h, pal["accent"])

    # Title text
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(1.8), W - MARGIN * 2, Cm(5),
                 title, 36, bold=True, color="FFFFFF", align=PP_ALIGN.LEFT)

    # Subtitle
    subtitle = _safe(content, "subtitle")
    if subtitle:
        _add_textbox(slide, MARGIN, Cm(5.5), W - MARGIN * 2, Cm(2.5),
                     subtitle, 18, color="FFFFFF", align=PP_ALIGN.LEFT)

    # Body / presenter info below the bar
    body = _safe(content, "body")
    if body:
        _add_textbox(slide, MARGIN, Cm(9.5), W - MARGIN * 2, Cm(3),
                     body, 14, color=pal["text"], align=PP_ALIGN.LEFT)


# ── Archetype B — STATEMENT ───────────────────────────────────────────────────

def build_B(slide, pal, content):
    _bg(slide, pal["background"])

    # Diagonal accent strip (freeform triangle lower-right)
    try:
        pts = [
            (int(W * 0.6), int(H)),
            (int(W), int(H * 0.3)),
            (int(W), int(H)),
        ]
        _add_freeform_triangle(slide, pts, pal["accent"])
    except Exception:
        _add_rect(slide, int(W * 0.7), 0, int(W * 0.3), H, pal["accent"])

    # Left vertical accent bar
    _add_rect(slide, 0, 0, Cm(0.6), H, pal["primary"])

    # Title
    title = _safe_title(content)
    _add_textbox(slide, Cm(1.5), MARGIN, W * 0.65, Cm(2.5),
                 title, 24, bold=True, color=pal["primary"])

    # Stat big number in rounded rectangle
    stat = content.get("stat") or {}
    val = stat.get("value", "")
    lbl = stat.get("label", "")
    if val:
        box = _add_rounded_rect(slide, Cm(1.5), Cm(3.5), Cm(11), Cm(5),
                                 pal["primary"])
        box.text_frame.word_wrap = True
        # value
        _add_textbox(slide, Cm(2), Cm(3.8), Cm(10), Cm(3),
                     val, 56, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER)
        # label
        _add_textbox(slide, Cm(2), Cm(7.2), Cm(10), Cm(1.2),
                     lbl, 14, color=pal["accent"], align=PP_ALIGN.CENTER)

    # Body text
    body = _safe(content, "body")
    if body:
        _add_textbox(slide, Cm(1.5), Cm(9.5), W - Cm(6), Cm(3.5),
                     body, 14, color=pal["text"])


# ── Archetype C — THREE_COLUMN ────────────────────────────────────────────────

def build_C(slide, pal, content):
    _bg(slide, pal["background"])

    # Top accent bar
    _add_rect(slide, 0, 0, W, Cm(0.4), pal["primary"])

    # Title
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(0.7), W - MARGIN * 2, Cm(1.8),
                 title, 26, bold=True, color=pal["primary"])

    # Divider line
    _add_rect(slide, MARGIN, Cm(2.7), W - MARGIN * 2, Cm(0.06), pal["accent"])

    columns = content.get("columns") or []
    n = min(len(columns), 3)
    if n == 0:
        return

    col_w = (W - MARGIN * 2 - Cm(0.5) * (n - 1)) / n
    col_y = Cm(3.2)
    col_h = H - col_y - MARGIN

    for i, col in enumerate(columns[:3]):
        x = MARGIN + i * (col_w + Cm(0.5))

        # Column card (rounded rect)
        card = _add_rounded_rect(slide, x, col_y, col_w, col_h, pal["secondary"])

        # Header oval decoration
        _add_oval(slide, x + col_w / 2 - Cm(1), col_y - Cm(0.8),
                  Cm(2), Cm(1.6), pal["primary"])
        _add_textbox(slide, x + col_w / 2 - Cm(0.9), col_y - Cm(0.65),
                     Cm(1.8), Cm(1.2), str(i + 1), 18, bold=True,
                     color="FFFFFF", align=PP_ALIGN.CENTER)

        heading = col.get("heading", "")
        body_text = col.get("body", "")
        _add_textbox(slide, x + Cm(0.3), col_y + Cm(0.4), col_w - Cm(0.6), Cm(1.5),
                     heading, 16, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER)
        _add_textbox(slide, x + Cm(0.3), col_y + Cm(2.0), col_w - Cm(0.6),
                     col_h - Cm(2.4), body_text, 13, color="FFFFFF")


# ── Archetype D — CHART ───────────────────────────────────────────────────────

def build_D(slide, pal, content):
    _bg(slide, pal["background"])

    # Top bar
    _add_rect(slide, 0, 0, W, Cm(2.5), pal["primary"])
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(0.4), W - MARGIN * 2, Cm(1.8),
                 title, 24, bold=True, color="FFFFFF")

    chart_data_def = content.get("chart") or {}
    labels = chart_data_def.get("labels") or ["A", "B", "C"]
    values = chart_data_def.get("values") or [1.0, 2.0, 3.0]
    chart_title = chart_data_def.get("title", "")
    chart_type_str = (chart_data_def.get("type") or "bar").lower()

    cd = ChartData()
    cd.categories = labels
    cd.add_series("Data", values)

    if chart_type_str == "pie":
        chart_type = XL_CHART_TYPE.PIE
    elif chart_type_str == "line":
        chart_type = XL_CHART_TYPE.LINE
    else:
        chart_type = XL_CHART_TYPE.COLUMN_CLUSTERED

    chart_x = MARGIN
    chart_y = Cm(3.0)
    chart_w = W - MARGIN * 2
    chart_h = H - chart_y - MARGIN

    graphic_frame = slide.shapes.add_chart(
        chart_type, chart_x, chart_y, chart_w, chart_h, cd
    )
    chart = graphic_frame.chart
    chart.has_legend = chart_type_str == "pie"
    if chart.has_title:
        chart.chart_title.text_frame.text = chart_title

    # Style chart via XML (series colour)
    try:
        ser_elem = chart._element.findall(
            ".//{http://schemas.openxmlformats.org/drawingml/2006/chart}ser"
        )
        for ser in ser_elem:
            spPr = etree.SubElement(
                ser,
                "{http://schemas.openxmlformats.org/drawingml/2006/chart}spPr"
            )
            solidFill = etree.SubElement(
                spPr,
                "{http://schemas.openxmlformats.org/drawingml/2006/main}solidFill"
            )
            srgbClr = etree.SubElement(
                solidFill,
                "{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr"
            )
            srgbClr.set("val", pal["primary"])
    except Exception:
        pass


# ── Archetype E — TIMELINE ────────────────────────────────────────────────────

def build_E(slide, pal, content):
    _bg(slide, pal["background"])

    # Top bar
    _add_rect(slide, 0, 0, W, Cm(0.4), pal["primary"])
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(0.7), W - MARGIN * 2, Cm(1.8),
                 title, 26, bold=True, color=pal["primary"])

    timeline = content.get("timeline") or []
    n = len(timeline)
    if n == 0:
        return

    # Horizontal spine
    spine_y = Cm(7.0)
    spine_x1 = MARGIN + Cm(1)
    spine_x2 = W - MARGIN - Cm(1)
    spine_len = spine_x2 - spine_x1
    _add_rect(slide, spine_x1, spine_y - Cm(0.08), spine_len, Cm(0.16), pal["secondary"])

    step_w = spine_len / n
    for i, step in enumerate(timeline):
        cx = spine_x1 + step_w * i + step_w / 2
        ov_r = Cm(0.85)
        # oval node
        _add_oval(slide, cx - ov_r, spine_y - ov_r, ov_r * 2, ov_r * 2, pal["primary"])
        # index number in oval
        _add_textbox(slide, cx - ov_r, spine_y - ov_r, ov_r * 2, ov_r * 2,
                     str(i + 1), 14, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER)
        # label above
        lbl = step.get("label", "")
        _add_textbox(slide, cx - step_w / 2 + Cm(0.1), spine_y - Cm(3.5),
                     step_w - Cm(0.2), Cm(2.5),
                     lbl, 13, bold=True, color=pal["primary"], align=PP_ALIGN.CENTER)
        # description below
        desc = step.get("description", "")
        _add_textbox(slide, cx - step_w / 2 + Cm(0.1), spine_y + Cm(1.2),
                     step_w - Cm(0.2), Cm(4),
                     desc, 11, color=pal["text"], align=PP_ALIGN.CENTER)


# ── Archetype F — QUOTE ───────────────────────────────────────────────────────

def build_F(slide, pal, content):
    _bg(slide, pal["primary"])

    # Large decorative hexagon background (top-right, mostly off-slide)
    _add_hexagon(slide, W - Cm(8), -Cm(1.5), Cm(10), Cm(10), pal["secondary"])

    # Accent oval (lower-left, partially off-slide)
    _add_oval(slide, -Cm(1.5), H - Cm(4), Cm(6), Cm(6), pal["secondary"])

    quote = content.get("quote") or {}
    quote_text = quote.get("text", _safe(content, "body", ""))
    attribution = quote.get("attribution", "")
    title = _safe_title(content)

    # Slide label / title (small, above quote)
    if title:
        _add_textbox(slide, MARGIN, Cm(0.5), W - MARGIN * 2, Cm(1.2),
                     title.upper(), 11, bold=True, color=pal["accent"],
                     align=PP_ALIGN.LEFT)

    # Opening quote mark
    _add_textbox(slide, MARGIN, Cm(1.5), Cm(3), Cm(2.8),
                 "“", 80, bold=True, color=pal["accent"], align=PP_ALIGN.LEFT)

    # Quote text
    _add_textbox(slide, MARGIN + Cm(2), Cm(2.8), W - MARGIN * 2 - Cm(2), Cm(5.5),
                 quote_text, 22, italic=True, color="FFFFFF", align=PP_ALIGN.LEFT)

    # Closing quote mark
    _add_textbox(slide, W - Cm(4), Cm(6.5), Cm(3), Cm(2.5),
                 "”", 60, bold=True, color=pal["accent"], align=PP_ALIGN.RIGHT)

    # Attribution in accent pill
    if attribution:
        _add_oval(slide, MARGIN, Cm(9.5), Cm(14), Cm(1.5), pal["accent"])
        _add_textbox(slide, MARGIN + Cm(0.5), Cm(9.6), Cm(13), Cm(1.2),
                     f"— {attribution}", 12, bold=True, color=pal["primary"])


# ── Archetype G — COMPARISON ─────────────────────────────────────────────────

def build_G(slide, pal, content):
    _bg(slide, pal["background"])

    # Title bar
    _add_rect(slide, 0, 0, W, Cm(2.2), pal["primary"])
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(0.35), W - MARGIN * 2, Cm(1.6),
                 title, 22, bold=True, color="FFFFFF")

    panel_y = Cm(2.5)
    panel_h = H - panel_y - MARGIN
    half = (W - MARGIN * 2 - Cm(0.4)) / 2

    left_d = content.get("left") or {}
    right_d = content.get("right") or {}

    # Left panel
    _add_rounded_rect(slide, MARGIN, panel_y, half, panel_h, pal["primary"])
    # VS badge centred on the boundary between the two panels
    vs_cx = MARGIN + half  # boundary x
    _add_oval(slide, vs_cx - Cm(1.2), panel_y - Cm(0.9),
              Cm(2.4), Cm(1.8), pal["accent"])
    _add_textbox(slide, vs_cx - Cm(1.1), panel_y - Cm(0.8),
                 Cm(2.2), Cm(1.6), "VS", 12, bold=True,
                 color=pal["primary"], align=PP_ALIGN.CENTER)

    lh = left_d.get("heading", "")
    _add_textbox(slide, MARGIN + Cm(0.4), panel_y + Cm(0.3), half - Cm(0.8), Cm(1.5),
                 lh, 16, bold=True, color=pal["accent"], align=PP_ALIGN.CENTER)
    for j, b in enumerate((left_d.get("bullets") or [])[:4]):
        _add_textbox(slide, MARGIN + Cm(0.4), panel_y + Cm(1.8) + j * Cm(1.6),
                     half - Cm(0.8), Cm(1.4), f"• {b}", 12, color="FFFFFF")

    # Right panel
    rx = MARGIN + half + Cm(0.4)
    _add_rounded_rect(slide, rx, panel_y, half, panel_h, pal["secondary"])
    rh = right_d.get("heading", "")
    _add_textbox(slide, rx + Cm(0.4), panel_y + Cm(0.3), half - Cm(0.8), Cm(1.5),
                 rh, 16, bold=True, color=pal["accent"], align=PP_ALIGN.CENTER)
    for j, b in enumerate((right_d.get("bullets") or [])[:4]):
        _add_textbox(slide, rx + Cm(0.4), panel_y + Cm(1.8) + j * Cm(1.6),
                     half - Cm(0.8), Cm(1.4), f"• {b}", 12, color="FFFFFF")


# ── Archetype H — PROCESS ────────────────────────────────────────────────────

def build_H(slide, pal, content):
    _bg(slide, pal["background"])

    _add_rect(slide, 0, 0, W, Cm(0.4), pal["accent"])
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(0.7), W - MARGIN * 2, Cm(1.8),
                 title, 26, bold=True, color=pal["primary"])

    steps = content.get("steps") or []
    n = len(steps)
    if n == 0:
        return

    step_w = (W - MARGIN * 2 - Cm(0.3) * (n - 1)) / n
    step_y = Cm(3.5)
    step_h = H - step_y - MARGIN

    for i, step in enumerate(steps):
        x = MARGIN + i * (step_w + Cm(0.3))
        _add_rounded_rect(slide, x, step_y, step_w, step_h, pal["primary"])

        # Step number in oval
        _add_oval(slide, x + step_w / 2 - Cm(0.9), step_y - Cm(0.9),
                  Cm(1.8), Cm(1.8), pal["accent"])
        _add_textbox(slide, x + step_w / 2 - Cm(0.8), step_y - Cm(0.8),
                     Cm(1.6), Cm(1.6), str(i + 1), 16, bold=True,
                     color=pal["primary"], align=PP_ALIGN.CENTER)

        lbl = step.get("label", "")
        desc = step.get("description", "")
        _add_textbox(slide, x + Cm(0.3), step_y + Cm(0.4), step_w - Cm(0.6), Cm(1.8),
                     lbl, 14, bold=True, color=pal["accent"], align=PP_ALIGN.CENTER)
        _add_textbox(slide, x + Cm(0.3), step_y + Cm(2.0), step_w - Cm(0.6),
                     step_h - Cm(2.4), desc, 11, color="FFFFFF")

        # Arrow connector (right side, except last)
        if i < n - 1:
            arr_x = x + step_w + Cm(0.02)
            arr_y = step_y + step_h / 2 - Cm(0.2)
            _add_textbox(slide, arr_x, arr_y, Cm(0.3), Cm(0.4),
                         "▶", 10, color=pal["secondary"], align=PP_ALIGN.CENTER)


# ── Archetype I — DATA_MOSAIC ─────────────────────────────────────────────────

def build_I(slide, pal, content):
    _bg(slide, pal["background"])

    # Diagonal freeform accent (top-right)
    try:
        pts = [
            (int(W * 0.55), 0),
            (int(W), 0),
            (int(W), int(H * 0.6)),
        ]
        _add_freeform_triangle(slide, pts, pal["accent"])
    except Exception:
        _add_rect(slide, int(W * 0.7), 0, int(W * 0.3), int(H * 0.5), pal["accent"])

    # Title
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, MARGIN, W * 0.55, Cm(2.0),
                 title, 24, bold=True, color=pal["primary"])

    kpis = content.get("kpis") or []
    n = min(len(kpis), 3)
    if n == 0:
        kpis = [{"value": "—", "label": "Data pending"}]
        n = 1

    start_y = Cm(3.5)
    gap = Cm(0.4)
    safe_h = H - MARGIN - start_y
    # Ensure tiles + gaps fit within slide
    max_tile = (safe_h - gap * (n - 1)) / n
    hex_size = min(Cm(3.5), max_tile)
    start_x = MARGIN

    for i, kpi in enumerate(kpis[:3]):
        ky = start_y + i * (hex_size + gap)
        _add_hexagon(slide, start_x, ky, hex_size * 1.3, hex_size, pal["primary"])
        _add_textbox(slide, start_x, ky, hex_size * 1.3, hex_size * 0.55,
                     kpi.get("value", ""), 22, bold=True,
                     color="FFFFFF", align=PP_ALIGN.CENTER)
        _add_textbox(slide, start_x, ky + hex_size * 0.5, hex_size * 1.3, hex_size * 0.5,
                     kpi.get("label", ""), 10, color=pal["accent"], align=PP_ALIGN.CENTER)

    # Right-side body text
    body = _safe(content, "body")
    if not body:
        bullets = content.get("bullets") or []
        body = "\n".join(f"• {b}" for b in bullets)
    if body:
        _add_textbox(slide, Cm(7.5), Cm(3.0), W - Cm(7.5) - MARGIN, H - Cm(3.0) - MARGIN,
                     body, 13, color=pal["text"])


# ── Archetype J — CALLOUT ────────────────────────────────────────────────────

def build_J(slide, pal, content):
    _bg(slide, pal["background"])

    # Large centred hexagon
    hex_size = Cm(6)
    hx = W / 2 - hex_size / 2
    hy = H / 2 - hex_size / 2
    _add_hexagon(slide, hx, hy, hex_size, hex_size, pal["primary"])

    title = _safe_title(content)
    _add_textbox(slide, hx - Cm(0.5), hy + Cm(1.2), hex_size + Cm(1), Cm(2.5),
                 title, 20, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER)

    # Accent ring (oval behind hexagon for depth)
    _add_oval(slide, hx - Cm(0.6), hy - Cm(0.6),
              hex_size + Cm(1.2), hex_size + Cm(1.2), pal["accent"])
    # Bring hexagon on top by re-adding
    _add_hexagon(slide, hx, hy, hex_size, hex_size, pal["primary"])
    _add_textbox(slide, hx - Cm(0.5), hy + Cm(1.2), hex_size + Cm(1), Cm(2.5),
                 title, 20, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER)

    # Subtitle above
    subtitle = _safe(content, "subtitle")
    if subtitle:
        _add_textbox(slide, MARGIN, Cm(0.8), W - MARGIN * 2, Cm(1.8),
                     subtitle, 14, color=pal["secondary"], align=PP_ALIGN.CENTER)

    # Bullets left and right
    bullets = content.get("bullets") or []
    left_b = bullets[: len(bullets) // 2]
    right_b = bullets[len(bullets) // 2 :]

    if left_b:
        _add_bullet_textbox(slide, MARGIN, Cm(4), hx - MARGIN - Cm(0.4), H - Cm(5),
                            left_b, 12, color=pal["text"])
    if right_b:
        rx = hx + hex_size + Cm(0.4)
        _add_bullet_textbox(slide, rx, Cm(4), W - rx - MARGIN, H - Cm(5),
                            right_b, 12, color=pal["text"])


# ── Archetype K — CLOSING ────────────────────────────────────────────────────

def build_K(slide, pal, content):
    _bg(slide, pal["primary"])

    # Decorative ovals
    _add_oval(slide, W - Cm(6), -Cm(2), Cm(9), Cm(9), pal["secondary"])
    _add_oval(slide, -Cm(2), H - Cm(6), Cm(8), Cm(8), pal["secondary"])
    # Small accent oval
    _add_oval(slide, W / 2 - Cm(1), Cm(0.5), Cm(2), Cm(2), pal["accent"])

    # Thank you / header
    title = _safe_title(content)
    _add_textbox(slide, MARGIN, Cm(1.5), W - MARGIN * 2, Cm(2.5),
                 title, 36, bold=True, color="FFFFFF", align=PP_ALIGN.CENTER)

    # CTA in rounded rect
    cta = _safe(content, "cta")
    if cta:
        cta_box = _add_rounded_rect(slide, MARGIN + Cm(2), Cm(5.5),
                                     W - MARGIN * 2 - Cm(4), Cm(3.0), pal["accent"])
        _add_textbox(slide, MARGIN + Cm(2.3), Cm(5.9),
                     W - MARGIN * 2 - Cm(4.6), Cm(2.2),
                     cta, 18, bold=True, color=pal["primary"], align=PP_ALIGN.CENTER)

    # Body / contact
    body = _safe(content, "body")
    if body:
        _add_textbox(slide, MARGIN, Cm(9.5), W - MARGIN * 2, Cm(3),
                     body, 13, color=pal["accent"], align=PP_ALIGN.CENTER)


# ── Dispatcher ───────────────────────────────────────────────────────────────

BUILDERS = {
    "A": build_A,
    "B": build_B,
    "C": build_C,
    "D": build_D,
    "E": build_E,
    "F": build_F,
    "G": build_G,
    "H": build_H,
    "I": build_I,
    "J": build_J,
    "K": build_K,
}


def build_slide(slide, pal, content):
    archetype = content.get("archetype", "A").upper()
    builder = BUILDERS.get(archetype, build_A)
    builder(slide, pal, content)
