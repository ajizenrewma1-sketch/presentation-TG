"""PowerPoint generator for MLPR Monthly Report (matches MLPR_Sample_Presentation.pptx style)."""
from __future__ import annotations

import calendar
import io
from typing import Any, Dict, List, Optional, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
import numpy as np
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from data_loader import CATS_11, PERM_TEAMS, ym_to_thai_label

# Palette — Soft Corporate Modern (matches MLPR_Sample_Presentation.pptx)
NAVY = RGBColor(0x0F, 0x29, 0x42)
TEAL = RGBColor(0x14, 0xB8, 0xA6)
TEAL_DARK = RGBColor(0x0D, 0x94, 0x88)
TEAL_SIDE = RGBColor(0x28, 0x7D, 0x88)
SKY = RGBColor(0x3B, 0x82, 0xF6)
BLUE_PILL = RGBColor(0x1D, 0x4E, 0xD8)
CORAL = RGBColor(0xE0, 0x5A, 0x47)
AMBER = RGBColor(0xD9, 0x77, 0x06)
MUTED = RGBColor(0x64, 0x74, 0x8B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ICE_BLUE = RGBColor(0xF0, 0xF9, 0xFF)
ICE_BLUE_HDR = RGBColor(0xDB, 0xEA, 0xFE)
ICE_TEAL = RGBColor(0xEC, 0xFD, 0xF5)
ICE_TEAL_HDR = RGBColor(0xCC, 0xFB, 0xF1)
ICE_CORAL = RGBColor(0xFE, 0xF2, 0xF2)
ICE_AMBER = RGBColor(0xFF, 0xFB, 0xEB)
LINE_GRAY = RGBColor(0xE2, 0xE8, 0xF0)

HEX_NAVY = "#0F2942"
HEX_TEAL = "#14B8A6"
HEX_TEAL_DARK = "#0D9488"
HEX_SKY = "#3B82F6"
HEX_CORAL = "#E05A47"
HEX_AMBER = "#F59E0B"
HEX_ROSE = "#E11D48"
HEX_MUTED = "#64748B"
DONUT_COLORS = ["#3B82F6", "#14B8A6", "#60A5FA", "#6EE7B7", "#F2A68D", "#A78BFA"]

# Font selection (Prompt in PowerPoint; fallback gracefully for matplotlib)
PPT_FONT = "Prompt"


def _pick_mpl_fonts() -> List[str]:
    available = {f.name for f in font_manager.fontManager.ttflist}
    thai_cands = ("Prompt", "Sarabun", "Tahoma", "Leelawadee UI", "Noto Sans Thai", "Noto Looped Thai", "Loma", "Garuda")
    latin_cands = ("Noto Sans", "DejaVu Sans")
    chosen: List[str] = []
    for cand in thai_cands + latin_cands:
        if cand in available and cand not in chosen:
            chosen.append(cand)
    return chosen or ["DejaVu Sans"]


MPL_FONTS = _pick_mpl_fonts()
MPL_FONT = MPL_FONTS[0]
# Assigning a list directly to font.family enables per-glyph fallback (Thai + ASCII/digits) in Matplotlib
plt.rcParams["font.family"] = MPL_FONTS
plt.rcParams["axes.unicode_minus"] = False

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def _new_blank(prs: Presentation):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = WHITE
    return slide


def _strip_shadow(sh):
    try:
        sh.shadow.inherit = False
        A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        spPr = sh._element.spPr
        from pptx.oxml import parse_xml
        for tag in ("effectLst", "effectDag"):
            for el in spPr.findall(f"{A_NS}{tag}"):
                spPr.remove(el)
        spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))
        # LibreOffice/PowerPoint also read p:style/a:effectRef idx="2"! Zero it out.
        style_el = sh._element.find(f"{P_NS}style")
        if style_el is not None:
            eff_ref = style_el.find(f"{A_NS}effectRef")
            if eff_ref is not None:
                eff_ref.set("idx", "0")
    except Exception:
        pass


def _rect(slide, x, y, w, h, fill=WHITE, line=None, line_pt=0.75, rounded=False):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        try:
            sh.adjustments[0] = 0.06
        except Exception:
            pass
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    # Completely disable PowerPoint & LibreOffice default theme drop shadows
    _strip_shadow(sh)
    return sh


def _text(slide, x, y, w, h, txt: str, size=12, bold=False, color=NAVY, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, font_name=PPT_FONT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = str(txt)
    r.font.name = font_name
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    return tb


def _make_v2_ribbon_bg() -> io.BytesIO:
    """Right-side diagonal pastel ribbons matching Audit_Present_Soft_Corporate_V2_Prompt(2).pptx."""
    from matplotlib.patches import Polygon, FancyBboxPatch
    fig, ax = plt.subplots(figsize=(6.4, 6.4))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")
    # Soft ice-blue rounded backdrop starting at x=1.0
    ax.add_patch(FancyBboxPatch((0.9, 0.2), 8.9, 9.6, boxstyle="round,pad=0.0,rounding_size=0.35",
                                facecolor="#F2F8FE", edgecolor="none", zorder=0))
    # 3 sweeping diagonal translucent pastel ribbons (bottom-left -> top-right)
    r1 = Polygon([[0.0, 1.0], [0.0, 4.4], [5.8, 10.0], [8.5, 10.0]], closed=True, facecolor="#DCEFFB", edgecolor="none", zorder=1)
    r2 = Polygon([[0.2, 0.0], [2.8, 0.0], [9.8, 7.2], [9.8, 9.8], [9.0, 9.8]], closed=True, facecolor="#D2F4EA", edgecolor="none", zorder=2)
    r3 = Polygon([[2.9, 0.0], [5.9, 0.0], [9.8, 4.0], [9.8, 7.6]], closed=True, facecolor="#A8D8F7", alpha=0.68, edgecolor="none", zorder=3)
    for r in (r1, r2, r3):
        ax.add_patch(r)
    return _img_buf(fig, dpi=220)


def _add_slash_mark(slide, x, y, w=0.22, h=0.40, c1=None, c2=None, gap=0.08):
    """Draw the signature slanted double // logo mark from Audit V2."""
    c1 = c1 or RGBColor(0x5B, 0xAE, 0xE8)
    c2 = c2 or RGBColor(0x22, 0xB8, 0xA8)
    for idx, col in enumerate((c1, c2)):
        sh = slide.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(x + idx * (w + gap)), Inches(y), Inches(w), Inches(h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = col
        sh.line.fill.background()
        try:
            sh.adjustments[0] = 0.42
        except Exception:
            pass
        _strip_shadow(sh)


def _header(slide, title: str, subtitle: str, badge: str = ""):
    # Top-left signature double // mark + thin vertical divider
    _add_slash_mark(slide, 0.42, 0.30, w=0.20, h=0.38, gap=0.07)
    _rect(slide, 1.00, 0.28, 0.015, 0.44, fill=RGBColor(0xCB, 0xD5, 0xE1))
    _text(slide, 1.12, 0.20, 9.2, 0.46, title, size=21, bold=True, color=NAVY)
    _rect(slide, 1.12, 0.68, 1.08, 0.07, fill=TEAL, rounded=True)
    if subtitle:
        _text(slide, 2.30, 0.61, 8.2, 0.26, subtitle, size=10, color=MUTED)
    # Top-right faint slanted ribbon accent matching Audit V2
    _add_slash_mark(
        slide, 11.90, 0.14, w=0.42, h=0.68,
        c1=RGBColor(0xD5, 0xEC, 0xFC), c2=RGBColor(0xBE, 0xEC, 0xDF), gap=0.08
    )


def _footer(slide, page_no: int, total_pages: int):
    _rect(slide, 0.42, 7.04, 12.49, 0.012, fill=RGBColor(0xE2, 0xE8, 0xF0))
    _text(slide, 0.42, 7.09, 6.0, 0.26, "MLPR  /  MONTHLY REPORT", size=8.0, bold=True, color=MUTED)
    _text(slide, 11.4, 7.09, 1.51, 0.26, f"{page_no:02d}  /  {total_pages:02d}", size=8.2, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)


def _add_table(slide, x, y, w, h, headers: List[str], rows: List[List[Any]], col_widths: Optional[List[float]] = None, font_size=9.5, hdr_fill=ICE_BLUE_HDR):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    if col_widths:
        total_cw = sum(col_widths)
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = Inches(w * cw / total_cw)
    for ci, h_txt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = hdr_fill
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = str(h_txt)
        run.font.name = PPT_FONT
        run.font.size = Pt(font_size)
        run.font.bold = True
        run.font.color.rgb = NAVY
    for ri, rvals in enumerate(rows, start=1):
        bg = WHITE if ri % 2 == 1 else ICE_BLUE
        for ci, val in enumerate(rvals):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.RIGHT
            run = p.add_run()
            run.text = str(val)
            run.font.name = PPT_FONT
            run.font.size = Pt(font_size - 0.5)
            run.font.color.rgb = NAVY
    return tbl_shape


def _smooth_xy(x_pts, y_pts, n=120):
    """Pure-NumPy smooth Catmull-Rom spline (zero scipy dependency)."""
    x = np.asarray(x_pts, dtype=float)
    y = np.asarray(y_pts, dtype=float)
    if len(x) < 3:
        return x, y
    xs, ys = [], []
    # Pad endpoints
    xp = np.concatenate(([2 * x[0] - x[1]], x, [2 * x[-1] - x[-2]]))
    yp = np.concatenate(([2 * y[0] - y[1]], y, [2 * y[-1] - y[-2]]))
    per = max(8, n // (len(x) - 1))
    for i in range(1, len(xp) - 2):
        t = np.linspace(0, 1, per, endpoint=(i == len(xp) - 3))
        t2, t3 = t * t, t * t * t
        px = 0.5 * ((2 * xp[i]) + (-xp[i - 1] + xp[i + 1]) * t + (2 * xp[i - 1] - 5 * xp[i] + 4 * xp[i + 1] - xp[i + 2]) * t2 + (-xp[i - 1] + 3 * xp[i] - 3 * xp[i + 1] + xp[i + 2]) * t3)
        py = 0.5 * ((2 * yp[i]) + (-yp[i - 1] + yp[i + 1]) * t + (2 * yp[i - 1] - 5 * yp[i] + 4 * yp[i + 1] - yp[i + 2]) * t2 + (-yp[i - 1] + 3 * yp[i] - 3 * yp[i + 1] + yp[i + 2]) * t3)
        xs.append(px)
        ys.append(py)
    return np.concatenate(xs), np.concatenate(ys)


def _img_buf(fig, dpi=220) -> io.BytesIO:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight", facecolor="none", transparent=True, pad_inches=0.04)
    plt.close(fig)
    buf.seek(0)
    return buf


def _grad_bar(ax, x, bottom, width, height, c_bottom: str, c_top: str, zorder=3):
    """Draw a smooth vertical gradient bar matching MLPR_Sample_Presentation.pptx."""
    from matplotlib.colors import LinearSegmentedColormap
    if height <= 0:
        return
    grad = np.linspace(0, 1, 128).reshape(-1, 1)
    cmap = LinearSegmentedColormap.from_list("gb", [c_bottom, c_top])
    ax.imshow(
        grad,
        extent=[x - width / 2, x + width / 2, bottom, bottom + height],
        origin="lower",
        aspect="auto",
        cmap=cmap,
        zorder=zorder,
        interpolation="bilinear",
    )


def _make_hero_illustration() -> io.BytesIO:
    """Create the right-side floating dashboard illustration matching Cover/Closing of the sample deck."""
    from matplotlib.patches import Circle, FancyBboxPatch, Wedge
    from matplotlib.colors import LinearSegmentedColormap

    fig, ax = plt.subplots(figsize=(5.6, 5.6))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")

    # Background pastel circles
    ax.add_patch(Circle((7.5, 7.2), 2.35, facecolor="#D6EFFB", edgecolor="none", zorder=1))
    ax.add_patch(Circle((2.4, 2.3), 1.95, facecolor="#D4F4EC", edgecolor="none", zorder=1))
    ax.add_patch(Circle((7.8, 2.5), 1.15, facecolor="#E0F2FE", edgecolor="none", zorder=1))

    # Subtle 4x4 dot grid
    for gx in np.linspace(1.15, 3.05, 4):
        for gy in np.linspace(6.7, 8.5, 4):
            ax.add_patch(Circle((gx, gy), 0.08, facecolor="#93C5FD", alpha=0.65, edgecolor="none", zorder=2))

    # Main floating dashboard card
    ax.add_patch(FancyBboxPatch((1.35, 2.85), 7.2, 4.4, boxstyle="round,pad=0.12,rounding_size=0.4",
                                facecolor="#FFFFFF", edgecolor="#E2E8F0", linewidth=1.2, zorder=3))
    # Header bars inside card
    ax.add_patch(FancyBboxPatch((1.9, 6.45), 1.95, 0.24, boxstyle="round,pad=0.02,rounding_size=0.1",
                                facecolor="#1E3A5F", edgecolor="none", zorder=4))
    ax.add_patch(FancyBboxPatch((1.9, 6.02), 1.35, 0.16, boxstyle="round,pad=0.02,rounding_size=0.08",
                                facecolor="#CBD5E1", edgecolor="none", zorder=4))
    ax.add_patch(FancyBboxPatch((6.65, 6.22), 1.35, 0.44, boxstyle="round,pad=0.02,rounding_size=0.18",
                                facecolor="#D1FAE5", edgecolor="none", zorder=4))

    # Subtle gridlines inside card
    for gy in (3.45, 4.15, 4.85, 5.55):
        ax.plot([1.85, 8.05], [gy, gy], color="#F1F5F9", linewidth=1.0, zorder=3.5)

    # 7 vertical gradient bars alternating blue & teal
    bx = np.linspace(2.25, 7.65, 7)
    bh = [1.4, 2.0, 1.75, 2.45, 2.15, 2.75, 2.6]
    pal = [
        ("#1D4ED8", "#93C5FD"),
        ("#0F766E", "#5EEAD4"),
        ("#2563EB", "#93C5FD"),
        ("#0D9488", "#5EEAD4"),
        ("#1D4ED8", "#7DD3FC"),
        ("#0F766E", "#6EE7B7"),
        ("#1E40AF", "#93C5FD"),
    ]
    for xi, hi, (cb, ct) in zip(bx, bh, pal):
        _grad_bar(ax, xi, 3.40, 0.50, hi, cb, ct, zorder=4)

    # Smooth teal trend curve with white-centered nodes
    nx = np.array([2.25, 4.95, 7.65])
    ny = np.array([4.65, 5.55, 4.95])
    xs, ys = _smooth_xy(nx, ny, n=120)
    ax.plot(xs, ys, color="#0D9488", linewidth=2.2, zorder=5)
    ax.scatter(nx, ny, s=55, facecolor="white", edgecolor="#0D9488", linewidth=2.0, zorder=6)

    # Floating bottom-right mini donut card
    ax.add_patch(FancyBboxPatch((6.1, 1.35), 2.75, 1.75, boxstyle="round,pad=0.06,rounding_size=0.28",
                                facecolor="#FFFFFF", edgecolor="#CBD5E1", linewidth=1.0, zorder=7))
    cx, cy, r_out, r_in = 6.95, 2.22, 0.58, 0.34
    segs = [(90, 210, "#14B8A6"), (210, 310, "#3B82F6"), (310, 390, "#60A5FA"), (390, 450, "#F2A68D")]
    for a1, a2, col in segs:
        ax.add_patch(Wedge((cx, cy), r_out, a1, a2, width=r_out - r_in, facecolor=col, edgecolor="white", linewidth=1.0, zorder=8))
    ax.add_patch(FancyBboxPatch((7.72, 2.30), 0.85, 0.16, boxstyle="round,pad=0.01,rounding_size=0.07",
                                facecolor="#1E3A5F", edgecolor="none", zorder=8))
    ax.add_patch(FancyBboxPatch((7.72, 1.98), 0.62, 0.13, boxstyle="round,pad=0.01,rounding_size=0.06",
                                facecolor="#CBD5E1", edgecolor="none", zorder=8))

    return _img_buf(fig, dpi=220)


def _make_daily_bar_chart(daily: List[Dict[str, Any]], target_pct: float) -> io.BytesIO:
    days = [d["day"] for d in daily]
    accs = [d["acc"] for d in daily]
    lo_val = min(accs)
    hi_val = max(accs)
    span = max(hi_val - lo_val, 0.5)
    min_y = max(0.0, min(lo_val - max(span * 0.28, 0.8), target_pct - 1.5))
    if target_pct >= 99.0 and lo_val >= 96.0:
        min_y = max(min(lo_val - 0.5, 98.5), 0.0)
    max_y = min(103.0, max(hi_val + max(span * 0.24, 0.45), target_pct + 0.6))
    if max_y > 100.0 and lo_val >= 90.0:
        max_y = 100.0 + max((100.0 - min_y) * 0.16, 0.45)

    fig, ax = plt.subplots(figsize=(7.2, 2.38))
    ax.set_ylim(min_y, max_y)
    ax.set_xlim(0.2, len(days) + 0.8)

    # Gradient bars (soft corporate sky-blue / coral below target)
    for day, acc in zip(days, accs):
        if acc >= target_pct:
            _grad_bar(ax, day, min_y, 0.58, max(acc - min_y, 0.01), "#3B95D6", "#CFEAFB", zorder=2)
        else:
            _grad_bar(ax, day, min_y, 0.58, max(acc - min_y, 0.01), "#E11D48", "#FDA4AF", zorder=2)

    # Target dashed line
    ax.axhline(target_pct, color=HEX_TEAL_DARK, linestyle="--", linewidth=1.25, zorder=3)
    ax.text(len(days) + 0.72, target_pct, f"{target_pct:.1f}%", fontsize=6.0, fontweight="bold",
            color=HEX_TEAL_DARK, va="bottom", ha="right", zorder=6)

    # Accuracy % trend line overlay
    ax.plot(days, accs, color="#0F2942", linewidth=1.65, zorder=4, solid_capstyle="round")
    valid_min = min(accs)
    valid_max = max(accs)
    for i, (day, acc) in enumerate(zip(days, accs)):
        is_min = (acc == valid_min and valid_min != valid_max)
        is_max = (acc == valid_max and valid_min != valid_max)
        dot_c = "#E11D48" if is_min else ("#0D9488" if is_max else ("#0F2942" if acc >= target_pct else "#E11D48"))
        ms = 5.6 if (is_min or is_max) else 3.4
        ax.plot(day, acc, marker="o", markersize=ms, markerfacecolor=dot_c,
                markeredgecolor="#FFFFFF", markeredgewidth=0.9, zorder=5)

    # Clean % labels along the line (every day if <=16, else highlight min/max + odd/last days to avoid overlap)
    show_all = len(days) <= 16
    for i, (day, acc) in enumerate(zip(days, accs)):
        is_min = (acc == valid_min and valid_min != valid_max)
        is_max = (acc == valid_max and valid_min != valid_max)
        if show_all or is_min or is_max or (day == 1) or (day == len(days)) or (i % 2 == 0):
            txt = f"{acc:.2f}%" if (target_pct >= 99.0 or is_min or is_max) else f"{acc:.0f}%"
            if is_min or is_max:
                fg = "#FFFFFF"
                bg = "#E11D48" if is_min else "#0D9488"
                ax.annotate(
                    txt, (day, acc),
                    textcoords="offset points", xytext=(0, 8 if is_max else -12),
                    ha="center", va="center", fontsize=6.0, fontweight="bold", color=fg,
                    bbox=dict(boxstyle="round,pad=0.22", facecolor=bg, edgecolor="none"),
                    zorder=7,
                )
            else:
                dy_pt = 7 if (i % 4 == 0) else 13
                ax.annotate(
                    txt, (day, acc),
                    textcoords="offset points", xytext=(0, dy_pt),
                    ha="center", va="bottom", fontsize=5.3, fontweight="bold",
                    color="#0F2942", zorder=6,
                )

    ax.set_xticks([d for d in days if d == 1 or d % 2 == 1 or d == len(days)])
    ax.tick_params(axis="both", labelsize=7.2, colors=HEX_MUTED)
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:.1f}%" if v <= 100.0 else "")
    ax.grid(axis="y", color="#CBD5E1", linewidth=0.5, zorder=0)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    return _img_buf(fig, dpi=220)


def _make_donut(values: List[float], center_top: str, center_sub: str = "", colors: Optional[List[str]] = None) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(2.4, 2.4))
    total = sum(v for v in values if v > 0)
    if total <= 0:
        ax.pie([1], colors=["#E2E8F0"], wedgeprops=dict(width=0.30, edgecolor="white"))
    else:
        cs = (colors or DONUT_COLORS)[:len(values)]
        ax.pie(values, colors=cs, startangle=90, counterclock=False, wedgeprops=dict(width=0.29, edgecolor="white", linewidth=1.8))
    ax.text(0, 0.08 if center_sub else 0.0, center_top, ha="center", va="center", fontsize=14, fontweight="bold", color=HEX_NAVY)
    if center_sub:
        ax.text(0, -0.20, center_sub, ha="center", va="center", fontsize=7.5, color=HEX_MUTED)
    ax.set_aspect("equal")
    return _img_buf(fig, dpi=220)


def _make_3m_bar(labels: List[str], values: List[float], is_pct: bool = False, target_pct: Optional[float] = None) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(5.3, 2.8))
    x = np.arange(len(labels))
    if is_pct and target_pct is not None:
        lo = max(0.0, min(min(values) - 1.5, target_pct - 2.0))
        hi = min(101.0, max(values) + 1.5)
        ax.set_ylim(lo, hi)
        ax.axhline(target_pct, color=HEX_TEAL_DARK, linestyle="--", linewidth=1.35, zorder=4)
        ax.yaxis.set_major_formatter(lambda v, _: f"{v:.1f}%")
    else:
        lo = 0.0
        hi = max(values) * 1.25 if max(values) > 0 else 10
        ax.set_ylim(lo, hi)
        ax.yaxis.set_major_formatter(lambda v, _: f"{v:,.0f}")
    ax.set_xlim(-0.55, max(len(labels) - 0.45, 0.55))

    for i, v in enumerate(values):
        is_last = (i == len(values) - 1)
        if is_pct:
            cb, ct = ("#0D9488", "#99F6E4") if is_last else ("#1D6FB8", "#BAE6FD")
        else:
            cb, ct = ("#0D9488", "#5EEAD4") if is_last else ("#2A8C82", "#A7F3D0")
        _grad_bar(ax, i, lo, 0.50, v - lo, cb, ct, zorder=3)
        txt = f"{v:.2f}%" if is_pct else f"{v:,.0f}"
        ax.text(i, v + (hi - lo) * 0.025, txt, ha="center", va="bottom", fontsize=9, fontweight="bold", color=HEX_NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9, color=HEX_NAVY)
    ax.tick_params(axis="y", labelsize=8, colors=HEX_MUTED)
    ax.grid(axis="y", color="#CBD5E1", linewidth=0.55, zorder=0)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    return _img_buf(fig, dpi=220)


def _make_cost_trend_chart(labels: List[str], values: List[float], avg_prev: float, line_color: str, bar_color: str) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(9.3, 1.72))
    x = np.arange(len(labels) + 1)
    all_labels = ["2568"] + labels
    ymax = max([avg_prev] + values) if (values or avg_prev) else 100
    ax.set_ylim(0, ymax * 1.32)
    ax.set_xlim(-0.55, max(len(labels) + 0.55, 1.5))

    # Baseline pastel bar for 2568
    ax.bar([0], [avg_prev], color=bar_color, alpha=0.70, width=0.48, zorder=3)
    ax.text(0, avg_prev + ymax * 0.04, f"{avg_prev:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=HEX_NAVY,
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#CBD5E1", lw=0.75))

    # Smooth monthly line + gradient area fill
    if values:
        mx = np.arange(1, len(values) + 1, dtype=float)
        mv = np.array(values, dtype=float)
        if len(mx) >= 3:
            xs, ys = _smooth_xy(mx, mv, n=180)
            ys = np.clip(ys, 0, ymax * 1.25)
        else:
            xs, ys = mx, mv
        ax.plot(xs, ys, color=line_color, linewidth=2.1, zorder=4)
        ax.fill_between(xs, ys, color=line_color, alpha=0.14, zorder=2)
        ax.scatter(mx, mv, s=26, color=line_color, edgecolor="white", linewidth=1.0, zorder=5)
        for xi, yi in zip(mx, mv):
            ax.text(xi, yi + ymax * 0.05, f"{yi:,.0f}", ha="center", va="bottom", fontsize=6.8, fontweight="bold", color=line_color,
                    bbox=dict(boxstyle="round,pad=0.16", fc="white", ec=line_color, lw=0.65))

    ax.set_xticks(x)
    ax.set_xticklabels(all_labels, fontsize=7.5, color=HEX_NAVY)
    ax.tick_params(axis="y", labelsize=6.8, colors=HEX_MUTED)
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:,.0f}")
    ax.grid(axis="y", color="#E2E8F0", linewidth=0.55, zorder=0)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    return _img_buf(fig, dpi=220)


_V2_RIBBON_CACHE: Optional[bytes] = None


def _get_ribbon_bytes() -> bytes:
    global _V2_RIBBON_CACHE
    if _V2_RIBBON_CACHE is None:
        _V2_RIBBON_CACHE = _make_v2_ribbon_bg().getvalue()
    return _V2_RIBBON_CACHE


def _add_divider(prs: Presentation, num: str, title: str, subtitle: str):
    s = _new_blank(prs)
    s.shapes.add_picture(io.BytesIO(_get_ribbon_bytes()), Inches(5.30), Inches(0.28), width=Inches(7.70))
    _text(s, 0.72, 2.65, 5.6, 1.0, title, size=34, bold=True, color=NAVY)
    _rect(s, 0.72, 3.68, 1.55, 0.10, fill=TEAL, rounded=True)
    _text(s, 0.72, 3.96, 5.4, 0.65, subtitle, size=13, color=MUTED)
    _rect(s, 7.65, 2.35, 3.40, 2.65, fill=WHITE, line=None, rounded=True)
    _text(s, 7.65, 2.35, 3.40, 2.65, num, size=82, bold=True, color=RGBColor(0x52, 0xA8, 0xE6), align=PP_ALIGN.CENTER)
    return s


def build_mlpr_pptx(
    data: Dict[str, Any],
    selected_ym: str,
    t7_target: float = 99.5,
    r_target: float = 85.0,
    avg2568: Tuple[float, float, float] = (420000.0, 285000.0, 150000.0),
    min_temp_days: int = 0,
) -> bytes:
    """Build complete MLPR Monthly Report PowerPoint deck from loaded workbook data."""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    months_all = data["months"]
    sel_label = ym_to_thai_label(selected_ym, short=False)
    sel_be = str(int(selected_ym[:4]) + 543) if len(selected_ym) >= 4 else "2569"
    prev_ym = None
    if selected_ym in months_all:
        idx_m = months_all.index(selected_ym)
        if idx_m > 0:
            prev_ym = months_all[idx_m - 1]

    # ── 1. Cover Slide (Audit Soft Corporate V2)
    s_cov = _new_blank(prs)
    s_cov.shapes.add_picture(io.BytesIO(_get_ribbon_bytes()), Inches(5.40), Inches(0.28), width=Inches(7.60))
    _add_slash_mark(s_cov, 0.68, 0.58, w=0.30, h=0.52, gap=0.10)
    _text(s_cov, 1.50, 0.63, 4.0, 0.42, "Monthly Report", size=16, bold=True, color=NAVY)
    _text(s_cov, 0.68, 1.95, 5.5, 1.35, "MLPR", size=72, bold=True, color=NAVY)
    _rect(s_cov, 0.68, 3.30, 1.25, 0.10, fill=TEAL, rounded=True)
    _text(s_cov, 0.68, 4.08, 5.0, 0.55, sel_label, size=24, bold=True, color=TEAL_DARK)
    _rect(s_cov, 0.68, 4.86, 4.90, 0.015, fill=LINE_GRAY)
    _text(s_cov, 0.68, 5.08, 5.5, 0.35, "M-Flow Operations  •  T+7 / R1–R10", size=12.5, bold=True, color=NAVY)
    _text(s_cov, 0.68, 5.45, 5.5, 0.35, "ทีมหลัก  •  Temp  •  ทีม QC", size=11.5, color=MUTED)

    # ── 2. Agenda Slide
    s_ag = _new_blank(prs)
    _header(s_ag, "สารบัญรายงานประจำเดือน", f"ประจำเดือน {sel_label}")
    cards = [
        ("01", "T+7 และ R1–R10", "ความถูกต้องรายวัน ย้อนหลัง 3 เดือน และตัวอย่าง QC", ICE_BLUE, SKY),
        ("02", "ผลงานทีมหลัก (ทีม 1–5)", "สรุปยอดรายคน วันทำงาน Product/Day และสัดส่วน", ICE_TEAL, TEAL_DARK),
        ("03", "ผลงานทีม Temp", "แบ่งกลุ่มตามวันทำงาน (20–31, 10–19, 1–9 วัน)", ICE_BLUE, SKY),
        ("04", "Top Performance & QC", "จัดอันดับผลงานดีเด่นและยอดผิดสูงสุด", ICE_TEAL, TEAL_DARK),
        ("05", "มูลค่าที่ตรวจสอบได้", "เปรียบเทียบ T+7, R1-R7, SLA เทียบปีก่อน", ICE_BLUE, SKY),
        ("06", "ผลงานทีม QC", "สรุป Product/Day และสัดส่วนงานรายบุคคล", ICE_TEAL, TEAL_DARK),
    ]
    for i, (num, t, d, bg, accent) in enumerate(cards):
        col, row = i % 3, i // 3
        cx, cy = 0.55 + col * 4.15, 1.55 + row * 2.45
        _rect(s_ag, cx, cy, 3.92, 2.05, fill=bg, line=LINE_GRAY, line_pt=0.8, rounded=True)
        _text(s_ag, cx + 0.25, cy + 0.22, 0.9, 0.55, num, size=26, bold=True, color=accent)
        _text(s_ag, cx + 1.05, cy + 0.26, 2.7, 0.45, t, size=14, bold=True, color=NAVY)
        _text(s_ag, cx + 0.25, cy + 0.95, 3.45, 0.85, d, size=10.5, color=MUTED, valign=MSO_ANCHOR.TOP)

    # ── SECTION 01: T+7 & R1–R10
    _add_divider(prs, "01", "T+7 และ R1–R10", f"สรุปความถูกต้องรายวัน และแนวโน้มย้อนหลัง 3 เดือน • {sel_label}")
    t7_months = sorted(m for m in data["t7_by_month"].keys() if m <= selected_ym)
    trend_months = t7_months[-3:] if t7_months else [selected_ym]
    sel_t7 = data["t7_by_month"].get(selected_ym, {})

    for cat in CATS_11:
        info = sel_t7.get(cat)
        if not info:
            continue
        tgt = t7_target if cat == "T+7" else r_target
        grp_badge = "กลุ่ม T+7" if cat == "T+7" else f"กลุ่ม {cat}"
        desc = data["t7r_desc"].get(cat, "")

        # 1a. Daily Accuracy slide (with exact Min/Max dates!)
        sd = _new_blank(prs)
        _header(sd, f"{cat}  {sel_label}", f"{desc} • เกณฑ์เป้าหมาย {tgt:.2f}%", badge=grp_badge)
        # Left card
        _rect(sd, 0.45, 1.15, 8.15, 5.65, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
        _rect(sd, 0.45, 1.15, 8.15, 0.50, fill=ICE_BLUE_HDR, rounded=False)
        _text(sd, 0.65, 1.15, 4.0, 0.50, "ข้อมูลปัจจุบัน", size=13, bold=True, color=NAVY)
        # KPI Mini cards
        _rect(sd, 0.65, 1.80, 2.55, 0.95, fill=WHITE, line=LINE_GRAY, line_pt=0.7, rounded=True)
        _text(sd, 0.80, 1.86, 2.3, 0.28, "จำนวนตรวจสอบรวม", size=9.5, color=MUTED)
        _text(sd, 0.80, 2.15, 2.3, 0.48, f"{info['qc']:,.0f}", size=24, bold=True, color=NAVY)

        _rect(sd, 3.35, 1.80, 5.05, 0.95, fill=WHITE, line=LINE_GRAY, line_pt=0.7, rounded=True)
        for ci, (lbl, val, col) in enumerate([
            ("ถูกต้อง", f"{info['correct']:,.0f}", TEAL_DARK),
            ("ผิด (ไม่รวมอนุโลม)", f"{info['err']:,.0f}", CORAL),
            ("อนุโลม", f"{info['allow']:,.0f}", AMBER),
        ]):
            bx = 3.50 + ci * 1.65
            _text(sd, bx, 1.86, 1.55, 0.28, lbl, size=9, color=MUTED)
            _text(sd, bx, 2.15, 1.55, 0.48, val, size=20, bold=True, color=col)

        _text(sd, 0.68, 2.86, 7.6, 0.28, f"ร้อยละความถูกต้องรายวัน ({sel_label})", size=10.5, bold=True, color=NAVY)
        bar_buf = _make_daily_bar_chart(info["daily"], tgt)
        sd.shapes.add_picture(bar_buf, Inches(0.62), Inches(3.12), width=Inches(7.80), height=Inches(2.45))

        # Min/Max strip with exact dates!
        _rect(sd, 0.65, 5.80, 7.75, 0.82, fill=WHITE, line=LINE_GRAY, line_pt=0.7, rounded=True)
        _rect(sd, 0.78, 5.92, 2.25, 0.58, fill=ICE_TEAL_HDR, rounded=True)
        _text(sd, 0.78, 5.92, 2.25, 0.58, f"เฉลี่ย  {info['acc']:.2f}%", size=14, bold=True, color=TEAL_DARK, align=PP_ALIGN.CENTER)

        _text(sd, 3.25, 5.86, 2.35, 0.22, "ต่ำสุด (Min/Day)", size=8.5, color=MUTED)
        _text(sd, 3.25, 6.06, 2.35, 0.30, f"{info['min_acc']:.2f}%", size=15, bold=True, color=NAVY)
        _text(sd, 3.25, 6.35, 2.45, 0.22, info["min_days_label"], size=8.5, color=CORAL)

        _rect(sd, 5.75, 5.95, 0.015, 0.52, fill=LINE_GRAY)
        _text(sd, 5.92, 5.86, 2.35, 0.22, "สูงสุด (Max/Day)", size=8.5, color=MUTED)
        _text(sd, 5.92, 6.06, 2.35, 0.30, f"{info['max_acc']:.2f}%", size=15, bold=True, color=NAVY)
        _text(sd, 5.92, 6.35, 2.45, 0.22, info["max_days_label"], size=8.5, color=TEAL_DARK)

        # Right card (Donut + summary)
        _rect(sd, 8.85, 1.15, 4.03, 5.65, fill=ICE_TEAL, line=ICE_TEAL_HDR, line_pt=1, rounded=True)
        _rect(sd, 8.85, 1.15, 4.03, 0.50, fill=ICE_TEAL_HDR, rounded=False)
        _text(sd, 9.05, 1.15, 3.6, 0.50, "สัดส่วนและเกณฑ์", size=13, bold=True, color=NAVY)
        d_buf = _make_donut([max(info["correct"], 0.01), info["err"], info["allow"]], f"{info['acc']:.2f}%", "ความถูกต้อง", [HEX_TEAL, HEX_CORAL, HEX_AMBER])
        sd.shapes.add_picture(d_buf, Inches(9.55), Inches(1.88), width=Inches(2.6))

        passed = info["acc"] >= tgt
        _rect(sd, 9.15, 4.60, 3.43, 0.48, fill=ICE_TEAL_HDR if passed else ICE_CORAL, rounded=True)
        _text(sd, 9.15, 4.60, 3.43, 0.48, f"{'ผ่านเกณฑ์เป้าหมาย' if passed else 'ต่ำกว่าเกณฑ์เป้าหมาย'} ({tgt:.2f}%)", size=11, bold=True, color=TEAL_DARK if passed else CORAL, align=PP_ALIGN.CENTER)

        for idx_l, (dot_c, lbl, val) in enumerate([
            (TEAL, "ถูกต้อง", f"{info['correct']:,.0f}"),
            (CORAL, "ผิด (ไม่รวมอนุโลม)", f"{info['err']:,.0f}"),
            (AMBER, "อนุโลม", f"{info['allow']:,.0f}"),
            (NAVY, "รวมทั้งหมด (ผิด+อนุโลม)", f"{info['tot_err_allow']:,.0f}"),
        ]):
            ly = 5.30 + idx_l * 0.34
            _rect(sd, 9.20, ly + 0.08, 0.14, 0.14, fill=dot_c, rounded=True)
            _text(sd, 9.45, ly, 2.2, 0.30, lbl, size=9.5, color=MUTED)
            _text(sd, 11.45, ly, 1.15, 0.30, val, size=10.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)

        # 1b. 3-Month Trend Comparison
        st = _new_blank(prs)
        _header(st, f"{cat}  เปรียบเทียบ 3 เดือนล่าสุด", f"เกณฑ์เป้าหมาย {tgt:.2f}%", badge=grp_badge)
        m_labels = [ym_to_thai_label(m, short=True) for m in trend_months]
        m_accs = [data["t7_by_month"][m][cat]["acc"] for m in trend_months]
        m_qcs = [data["t7_by_month"][m][cat]["qc"] for m in trend_months]
        _rect(st, 0.45, 1.15, 6.1, 5.65, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
        _rect(st, 0.45, 1.15, 6.1, 0.50, fill=ICE_BLUE_HDR)
        _text(st, 0.65, 1.15, 5.7, 0.50, f"ร้อยละความถูกต้อง ({len(trend_months)} เดือน)", size=12.5, bold=True, color=NAVY)
        st.shapes.add_picture(_make_3m_bar(m_labels, m_accs, is_pct=True, target_pct=tgt), Inches(0.68), Inches(1.85), width=Inches(5.6))
        if len(m_accs) >= 2:
            diff = m_accs[-1] - m_accs[-2]
            _rect(st, 0.72, 5.55, 5.56, 0.85, fill=ICE_TEAL_HDR if diff >= 0 else ICE_CORAL, rounded=True)
            _text(st, 0.90, 5.55, 5.2, 0.85, f"เปลี่ยนแปลงจากเดือนก่อน:  {diff:+.2f}%", size=16, bold=True, color=TEAL_DARK if diff >= 0 else CORAL, align=PP_ALIGN.CENTER)

        _rect(st, 6.78, 1.15, 6.1, 5.65, fill=ICE_TEAL, line=ICE_TEAL_HDR, line_pt=1, rounded=True)
        _rect(st, 6.78, 1.15, 6.1, 0.50, fill=ICE_TEAL_HDR)
        _text(st, 6.98, 1.15, 5.7, 0.50, f"ปริมาณตรวจสอบรวม ({len(trend_months)} เดือน)", size=12.5, bold=True, color=NAVY)
        st.shapes.add_picture(_make_3m_bar(m_labels, m_qcs, is_pct=False), Inches(7.00), Inches(1.85), width=Inches(5.6))
        t_rows = []
        for m in trend_months:
            mi = data["t7_by_month"][m][cat]
            t_rows.append([ym_to_thai_label(m, short=True), f"{mi['qc']:,.0f}", f"{mi['correct']:,.0f}", f"{mi['err']:,.0f}", f"{mi['allow']:,.0f}"])
        _add_table(st, 7.00, 5.05, 5.66, 1.45, ["เดือน", "ตรวจรวม", "ถูกต้อง", "ผิด", "อนุโลม"], t_rows, [1.2, 1.1, 1.1, 0.9, 0.9], font_size=9.5, hdr_fill=ICE_TEAL_HDR)

        # 1c. QC Examples slide (3 clean slots)
        sq = _new_blank(prs)
        _header(sq, f"ตัวอย่าง QC  •  {cat}", f"{desc} • {sel_label}", badge="QC EXAMPLES")
        for i in range(3):
            cx = 0.52 + i * 4.18
            _rect(sq, cx, 1.30, 3.92, 5.45, fill=ICE_BLUE if i % 2 == 0 else ICE_TEAL, line=LINE_GRAY, line_pt=1, rounded=True)
            _rect(sq, cx + 0.22, 1.52, 1.55, 0.36, fill=WHITE, line=LINE_GRAY, rounded=True)
            _text(sq, cx + 0.22, 1.52, 1.55, 0.36, f"ตัวอย่างที่ {i+1}", size=10, bold=True, color=SKY, align=PP_ALIGN.CENTER)
            _rect(sq, cx + 0.22, 2.02, 3.48, 3.30, fill=WHITE, line=LINE_GRAY, line_pt=0.8, rounded=True)
            _text(sq, cx + 0.22, 2.02, 3.48, 3.30, "วางภาพตัวอย่าง QC ได้ที่นี่", size=10.5, color=MUTED, align=PP_ALIGN.CENTER)
            _rect(sq, cx + 0.22, 5.50, 3.48, 0.45, fill=ICE_CORAL, rounded=True)
            _text(sq, cx + 0.36, 5.50, 3.2, 0.45, "ข้อผิดพลาด: —", size=9.5, color=NAVY)
            _rect(sq, cx + 0.22, 6.06, 3.48, 0.45, fill=ICE_TEAL_HDR, rounded=True)
            _text(sq, cx + 0.36, 6.06, 3.2, 0.45, "ข้อแก้ไข: —", size=9.5, color=NAVY)

    # ── SECTION 02: Permanent Teams (Teams 1–5)
    perm_sel = data["perm_by_month"].get(selected_ym, [])
    active_perm = [p for p in perm_sel if p["team"] in PERM_TEAMS]
    _add_divider(prs, "02", "ทีมหลัก (ทีม 1–5)", f"สรุปยอดงานรายบุคคล และสัดส่วนการทำงาน • {sel_label}")

    for team_name in PERM_TEAMS:
        members = [m for m in active_perm if m["team"] == team_name]
        if not members:
            continue
        members.sort(key=lambda m: m["prod_day"], reverse=True)
        t_tot = sum(m["total"] for m in members)
        t_days = sum(m["work_days"] for m in members)
        t_pday = t_tot / t_days if t_days > 0 else 0.0
        t_err = sum(m["qc_err"] for m in members)
        t_allow = sum(m["qc_allow"] for m in members)

        st_m = _new_blank(prs)
        _header(st_m, f"{team_name}  •  สรุปผลงานรายบุคคล", f"{sel_label}  •  จำนวนสมาชิก {len(members)} คน", badge=team_name)
        for ci, (lbl, val, bg, col) in enumerate([
            ("ยอดงานรวมทั้งหมด", f"{t_tot:,.0f}", ICE_BLUE, NAVY),
            ("เฉลี่ย Product/Day", f"{t_pday:,.1f}", ICE_TEAL, TEAL_DARK),
            ("ยอดผิดรวม (QC)", f"{t_err:,.0f}", ICE_CORAL, CORAL),
            ("ยอดอนุโลมรวม", f"{t_allow:,.0f}", ICE_AMBER, AMBER),
        ]):
            kx = 0.45 + ci * 3.16
            _rect(st_m, kx, 1.15, 2.95, 0.92, fill=bg, line=LINE_GRAY, line_pt=0.8, rounded=True)
            _text(st_m, kx + 0.18, 1.24, 2.6, 0.25, lbl, size=9.5, color=MUTED)
            _text(st_m, kx + 0.18, 1.48, 2.6, 0.48, val, size=22, bold=True, color=col)

        t_rows = [
            [
                f"{m['full_name']} ({m['nick']})",
                f"{m['mlpr']:,.0f}", f"{m['mnpr']:,.0f}", f"{m['reconfirm']:,.0f}", f"{m['other']:,.0f}",
                f"{m['total']:,.0f}", f"{m['work_days']:,.0f}", f"{m['prod_day']:,.1f}",
                f"{m['qc_err']:,.0f}", f"{m['qc_allow']:,.0f}",
            ]
            for m in members
        ]
        _add_table(
            st_m, 0.45, 2.30, 12.43, min(4.30, 0.48 + 0.46 * len(members)),
            ["ชื่อ - สกุล (ชื่อเล่น)", "MLPR", "MNPR", "RCF", "งานอื่น", "รวม", "วัน", "Prod/Day", "QC ผิด", "อนุโลม"],
            t_rows, [3.0, 1.0, 1.0, 0.9, 0.9, 1.1, 0.7, 1.1, 0.9, 0.9], font_size=9.5,
        )

        # Donut Contribution Slide (6 KPIs)
        sd_t = _new_blank(prs)
        _header(sd_t, f"{team_name}  •  สัดส่วนการทำงาน", f"เปรียบเทียบรายบุคคล • {sel_label}", badge=team_name)
        donut_defs = [
            ("MLPR", [m["mlpr"] for m in members], ICE_BLUE),
            ("MNPR", [m["mnpr"] for m in members], ICE_TEAL),
            ("Reconfirm", [m["reconfirm"] for m in members], ICE_BLUE),
            ("งานอื่นรวม", [m["other"] for m in members], ICE_TEAL),
            ("QC (ยอดผิด)", [m["qc_err"] for m in members], ICE_BLUE),
            ("QC (อนุโลม)", [m["qc_allow"] for m in members], ICE_TEAL),
        ]
        for di, (d_title, vals, bg) in enumerate(donut_defs):
            col, row = di % 3, di // 3
            dx, dy = 0.45 + col * 4.21, 1.20 + row * 2.86
            _rect(sd_t, dx, dy, 4.00, 2.66, fill=bg, line=LINE_GRAY, line_pt=0.8, rounded=True)
            _text(sd_t, dx + 0.20, dy + 0.12, 3.6, 0.34, d_title, size=12, bold=True, color=NAVY)
            tot_v = sum(vals)
            sd_t.shapes.add_picture(_make_donut(vals, f"{tot_v:,.0f}"), Inches(dx + 0.12), Inches(dy + 0.50), width=Inches(1.98))
            for li, (m, v) in enumerate(zip(members, vals)):
                if li >= 6:
                    break
                pct = (v / tot_v * 100.0) if tot_v > 0 else 0.0
                ly = dy + 0.56 + li * 0.32
                _rect(sd_t, dx + 2.22, ly + 0.07, 0.12, 0.12, fill=RGBColor.from_string(DONUT_COLORS[li % len(DONUT_COLORS)][1:]), rounded=True)
                _text(sd_t, dx + 2.40, ly, 0.95, 0.26, m["nick"], size=9, color=NAVY)
                _text(sd_t, dx + 3.32, ly, 0.56, 0.26, f"{pct:.0f}%", size=9, bold=True, color=MUTED, align=PP_ALIGN.RIGHT)

    # ── Helper: Temp Weighted Score (exact match to index.html buildTempTeamStats)
    def _enrich_temp(items: List[Dict[str, Any]], ym: str, target: float = 4000.0) -> List[Dict[str, Any]]:
        try:
            yy, mm = [int(p) for p in ym.split("-")[:2]]
            days_in_month = calendar.monthrange(yy, mm)[1]
        except Exception:
            days_in_month = 30
        total_team_qc_avg = 0.0
        for x in items:
            wd = float(x.get("work_days", 0) or 0)
            qc_e = float(x.get("qc_err", 0) or 0)
            if wd > 0:
                total_team_qc_avg += qc_e / wd
        out = []
        for x in items:
            wd = float(x.get("work_days", 0) or 0)
            tot_app = float(x.get("total_approve", 0) or 0)
            qc_e = float(x.get("qc_err", 0) or 0)
            avg_d = (tot_app / wd) if wd > 0 else 0.0
            avg_qc = (qc_e / wd) if wd > 0 else 0.0
            s_days = (wd / days_in_month) * 10.0
            s_app = (avg_d / target) * 25.0 if target > 0 else 0.0
            s_qc = max(0.0, (1.0 - (avg_qc / total_team_qc_avg if total_team_qc_avg > 0 else 0.0)) * 65.0) if wd > 0 else 0.0
            s_tot = s_days + s_app + s_qc
            nx = dict(x)
            nx["approve_per_day"] = avg_d
            nx["avg_qc"] = avg_qc
            nx["score_days"] = s_days
            nx["score_approve"] = s_app
            nx["score_qc"] = s_qc
            nx["score_total"] = s_tot
            out.append(nx)
        out.sort(key=lambda r: (
            -r["score_total"],
            r["avg_qc"],
            -r["approve_per_day"],
            -float(r.get("work_days", 0) or 0),
            str(r.get("user_code") or r.get("full_name") or ""),
        ))
        return out

    def _person_key(it: Dict[str, Any]) -> str:
        return str(it.get("user_code") or it.get("full_name") or it.get("nick") or "").strip().lower()

    def _rank_map(items: List[Dict[str, Any]], key_fn) -> Dict[str, int]:
        ordered = sorted(items, key=key_fn, reverse=True)
        return {_person_key(it): idx + 1 for idx, it in enumerate(ordered)}

    temp_sel = _enrich_temp(data["temp_by_month"].get(selected_ym, []), selected_ym)
    temp_prev = _enrich_temp(data["temp_by_month"].get(prev_ym, []), prev_ym) if prev_ym else []
    perm_prev = [p for p in data["perm_by_month"].get(prev_ym, []) if p["team"] in PERM_TEAMS] if prev_ym else []

    # ── SECTION 03: Temp Team (10 columns matching MLPR_Sample_Presentation.pptx)
    _add_divider(prs, "03", "ทีม Temp", f"สรุปผลงานรายเดือน แบ่งตามจำนวนวันทำงาน และคะแนนรวม • {sel_label}")
    tiers = [
        ("กลุ่ม 20–31 วันทำงาน (ทีม Temp)", lambda x: x["work_days"] >= 20),
        ("กลุ่ม 10–19 วันทำงาน (ทีม Temp)", lambda x: 10 <= x["work_days"] <= 19),
        ("กลุ่ม 1–9 วันทำงาน (ทีม Temp)", lambda x: x["work_days"] < 10),
    ]
    for tier_title, pred in tiers:
        t_list = sorted([x for x in temp_sel if pred(x)], key=lambda x: x["score_total"], reverse=True)
        st_tmp = _new_blank(prs)
        _header(st_tmp, tier_title, f"เป้าหมาย Approve 4,000 รายการ/วัน  •  ประจำเดือน {sel_label}", badge="TEAM TEMP")
        # Crisp flat card wrapper matching sample
        _rect(st_tmp, 0.42, 1.15, 12.49, 5.62, fill=ICE_TEAL, line=ICE_TEAL_HDR, line_pt=1.0, rounded=True)
        if t_list:
            rows_show = t_list[:14]
            t_rows = [
                [
                    f"#{i+1}",
                    f"{x['full_name']} ({x['user_code']})" if x.get("user_code") else x["full_name"],
                    f"{x['work_days']:,.0f}",
                    f"{x['total_approve']:,.0f}",
                    f"{x['approve_per_day']:,.0f}",
                    f"{x['qc_err']:,.0f}",
                    f"{x['score_days']:.2f}",
                    f"{x['score_approve']:.2f}",
                    f"{x['score_qc']:.2f}",
                    f"{x['score_total']:.2f}%",
                ]
                for i, x in enumerate(rows_show)
            ]
            _add_table(
                st_tmp, 0.62, 1.38, 12.09, min(5.12, 0.50 + 0.34 * len(rows_show)),
                ["อันดับ", "ชื่อ - สกุล (User)", "วันทำงาน", "Approve รวม", "เฉลี่ย/วัน", "QC ผิด", "คะแนนวันทำงาน", "คะแนน Approve", "คะแนน QC", "คะแนนรวม"],
                t_rows, [0.72, 3.15, 0.90, 1.18, 0.96, 0.80, 1.12, 1.12, 1.02, 1.12],
                font_size=8.6, hdr_fill=ICE_TEAL_HDR,
            )
            # Highlight score_total column bold teal
            tbl = st_tmp.shapes[-1].table
            for ri in range(1, len(rows_show) + 1):
                cell_t = tbl.cell(ri, 9)
                for p_el in cell_t.text_frame.paragraphs:
                    for r_el in p_el.runs:
                        r_el.font.bold = True
                        r_el.font.color.rgb = TEAL_DARK
                cell_q = tbl.cell(ri, 5)
                for p_el in cell_q.text_frame.paragraphs:
                    for r_el in p_el.runs:
                        r_el.font.color.rgb = CORAL
        else:
            _text(st_tmp, 1.0, 3.2, 11.3, 0.8, "ไม่มีข้อมูลพนักงาน Temp ในกลุ่มนี้", size=14, color=MUTED, align=PP_ALIGN.CENTER)

    # ── SECTION 04: Top Performance & QC (with MoM Rank Change pills!)
    _add_divider(prs, "04", "Top Performance & QC", f"จัดอันดับผลงานดีเด่นและยอดผิด QC เทียบเดือนก่อนหน้า • {sel_label}")

    def _add_rank_slide(
        title_s: str,
        subtitle_s: str,
        cur_items: List[Dict[str, Any]],
        prev_items: List[Dict[str, Any]],
        sort_fn,
        val_fn,
        sub_fn,
        is_err: bool = False,
    ):
        sr = _new_blank(prs)
        _header(sr, title_s, subtitle_s, badge="TOP RANKING")
        ordered = sorted(cur_items, key=sort_fn, reverse=True)
        prev_ranks = _rank_map(prev_items, sort_fn) if prev_items else {}
        top_items = ordered[:10]
        if not top_items:
            _text(sr, 1.0, 3.2, 11.3, 0.8, "ไม่มีข้อมูลสำหรับจัดอันดับในเดือนนี้", size=14, color=MUTED, align=PP_ALIGN.CENTER)
            return
        row_h = 0.46 if len(top_items) > 6 else 0.70
        for i, it in enumerate(top_items):
            cur_rank = i + 1
            ry = 1.20 + i * (row_h + 0.09)
            bg = ICE_CORAL if (is_err and i < 3) else (ICE_TEAL if i < 3 else ICE_BLUE)
            b_edge = RGBColor(0xF5, 0xC2, 0xBC) if (is_err and i < 3) else (ICE_TEAL_HDR if i < 3 else ICE_BLUE_HDR)
            badge_c = CORAL if (is_err and i < 3) else (TEAL_DARK if i < 3 else SKY)

            _rect(sr, 0.50, ry, 12.33, row_h, fill=bg, line=b_edge, line_pt=0.8, rounded=True)
            # Left pill rank badge
            pill_h = min(0.32, row_h - 0.12)
            pill = sr.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.68), Inches(ry + (row_h - pill_h) / 2), Inches(0.68), Inches(pill_h))
            pill.fill.solid(); pill.fill.fore_color.rgb = badge_c; pill.line.fill.background()
            try: pill.adjustments[0] = 0.5
            except Exception: pass
            _strip_shadow(pill)
            _text(sr, 0.68, ry, 0.68, row_h, f"#{cur_rank}", size=10, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

            disp_name = f"{it['full_name']} ({it['nick']})" if it.get("nick") else it["full_name"]
            _text(sr, 1.56, ry, 5.45, row_h, disp_name, size=10.5, bold=True, color=NAVY)
            _text(sr, 7.05, ry, 2.75, row_h, val_fn(it), size=10.5, bold=True, color=CORAL if is_err else NAVY, align=PP_ALIGN.RIGHT)
            _text(sr, 9.88, ry, 1.48, row_h, sub_fn(it), size=9, color=MUTED, align=PP_ALIGN.RIGHT)

            # Right-side MoM Rank Change pill (เทียบเดือนก่อนหน้า)
            pk = _person_key(it)
            if not prev_ranks:
                d_txt, d_bg, d_fg = "—", RGBColor(0xE2, 0xE8, 0xF0), MUTED
            elif pk not in prev_ranks:
                d_txt, d_bg, d_fg = "NEW", ICE_BLUE_HDR, SKY
            else:
                delta = prev_ranks[pk] - cur_rank
                if delta > 0:
                    d_txt, d_bg, d_fg = f"▲ {delta}", ICE_TEAL_HDR, TEAL_DARK
                elif delta < 0:
                    d_txt, d_bg, d_fg = f"▼ {abs(delta)}", ICE_CORAL, CORAL
                else:
                    d_txt, d_bg, d_fg = "—", RGBColor(0xE2, 0xE8, 0xF0), MUTED
            dp = sr.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.50), Inches(ry + (row_h - pill_h) / 2), Inches(1.12), Inches(pill_h))
            dp.fill.solid(); dp.fill.fore_color.rgb = d_bg; dp.line.fill.background()
            try: dp.adjustments[0] = 0.5
            except Exception: pass
            _strip_shadow(dp)
            _text(sr, 11.50, ry, 1.12, row_h, d_txt, size=9.2, bold=True, color=d_fg, align=PP_ALIGN.CENTER)

    prev_lbl_txt = f"เทียบกับ {ym_to_thai_label(prev_ym, short=True)}" if prev_ym else "ไม่มีข้อมูลเดือนก่อนหน้า"
    temp_sel_elig = [x for x in temp_sel if x["work_days"] > 0 and x["total_approve"] > 0 and x["work_days"] >= min_temp_days]
    temp_prev_elig = [x for x in temp_prev if x["work_days"] > 0 and x["total_approve"] > 0 and x["work_days"] >= min_temp_days]
    _min_note = f"กรองขั้นต่ำ {min_temp_days} วัน  •  " if min_temp_days > 0 else ""
    _add_rank_slide(
        "Top Performance (ทีม Temp)",
        f"{_min_note}คะแนนรวม % (10% วัน + 25% Approve + 65% QC สัดส่วนทีม)  •  {prev_lbl_txt}",
        temp_sel_elig, temp_prev_elig,
        lambda x: x["score_total"],
        lambda x: f"{x['score_total']:.2f}%  •  {x['approve_per_day']:,.0f}/วัน",
        lambda x: f"{x['work_days']:,.0f} วัน",
    )
    _add_rank_slide(
        "Top ยอดผิด QC (ทีม Temp)",
        f"จัดอันดับตามจำนวนยอดผิด QC สูงสุด  •  {prev_lbl_txt}",
        temp_sel, temp_prev,
        lambda x: x["qc_err"],
        lambda x: f"{x['qc_err']:,.0f} รายการ",
        lambda x: f"{x['work_days']:,.0f} วัน",
        is_err=True,
    )

    # Slide 55 equivalent: Top 10 Overview Table (รวมทีมหลัก 1–5)
    s_ov10 = _new_blank(prs)
    _header(s_ov10, "สรุปผลงานทีมหลัก 1–5 (Top 10)", f"เรียงตาม Product/Day  •  ประจำเดือน {sel_label}", badge="TEAM OVERVIEW")
    _rect(s_ov10, 0.42, 1.15, 12.49, 5.62, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1.0, rounded=True)
    ov_rows = []
    for idx_o, m in enumerate(sorted(active_perm, key=lambda x: x["prod_day"], reverse=True)[:10], start=1):
        ov_rows.append([
            f"#{idx_o}",
            f"{m['full_name']} ({m['nick']})",
            m["team"],
            f"{m['total']:,.0f}",
            f"{m['work_days']:,.0f}",
            f"{m['prod_day']:,.1f}",
            f"{m['qc_err']:,.0f}",
            f"{m['qc_allow']:,.0f}",
        ])
    if ov_rows:
        _add_table(
            s_ov10, 0.65, 1.40, 12.03, min(5.05, 0.50 + 0.44 * len(ov_rows)),
            ["อันดับ", "ชื่อ - สกุล (ชื่อเล่น)", "ทีม", "ยอดงานรวม", "วันทำงาน", "Prod/Day", "QC ผิด", "อนุโลม"],
            ov_rows, [0.85, 3.60, 1.15, 1.45, 1.10, 1.40, 1.24, 1.24],
            font_size=9.5, hdr_fill=ICE_BLUE_HDR,
        )
        tbl_ov = s_ov10.shapes[-1].table
        for ri in range(1, len(ov_rows) + 1):
            for p_el in tbl_ov.cell(ri, 5).text_frame.paragraphs:
                for r_el in p_el.runs:
                    r_el.font.bold = True; r_el.font.color.rgb = TEAL_DARK
            for p_el in tbl_ov.cell(ri, 6).text_frame.paragraphs:
                for r_el in p_el.runs:
                    r_el.font.color.rgb = CORAL

    _add_rank_slide(
        "Top Performance (ทีมหลัก 1–5)",
        f"จัดอันดับตาม Product/Day  •  {prev_lbl_txt}",
        active_perm, perm_prev,
        lambda x: x["prod_day"],
        lambda x: f"{x['prod_day']:,.1f} /วัน",
        lambda x: f"{x['team']} • {x['work_days']:,.0f} วัน",
    )
    _add_rank_slide(
        "Top ยอดผิด QC (ทีมหลัก 1–5)",
        f"จัดอันดับตามจำนวนยอดผิด QC สูงสุด  •  {prev_lbl_txt}",
        active_perm, perm_prev,
        lambda x: x["qc_err"],
        lambda x: f"{x['qc_err']:,.0f} รายการ",
        lambda x: f"{x['team']} • อนุโลม {x['qc_allow']:,.0f}",
        is_err=True,
    )

    # ── SECTION 05: Cost / Value Trend (Original Style) + Team QC Performance
    _add_divider(prs, "05", "ทีม QC & มูลค่าที่ตรวจสอบได้", f"สรุปมูลค่าที่ตรวจสอบได้ และสัดส่วน Product/Day • {sel_label}")

    # 5a. Cost / Value Trend (preserves original teal sidebar + 3 horizontal area charts)
    s_cost = _new_blank(prs)
    _rect(s_cost, 0.0, 0.0, 3.25, 7.5, fill=TEAL_SIDE)
    _text(s_cost, 0.32, 2.25, 2.75, 0.75, "มูลค่าที่ตรวจสอบได้", size=20, bold=True, color=WHITE)
    _text(s_cost, 0.32, 3.20, 2.65, 1.85, "-> Member\n\n-> Non-Member\n\n-> Illegal", size=17, bold=True, color=WHITE)
    cost_monthly = [c for c in data["cost_rows"] if "ยอดยกมา" not in c["label"]]
    c_labels = [c["label"].replace(" 69", "") for c in cost_monthly]
    chart_defs = [
        ("1. T+7 (Save เงินที่บริษัทต้องชดเชย)", [c["t7"] for c in cost_monthly], avg2568[0], HEX_ROSE, "#FDA4AF", 0.24),
        ("2. R1-R7 (บริษัทได้ค่าบริหาร Txn เพิ่ม)", [c["r1_r7"] for c in cost_monthly], avg2568[1], HEX_TEAL, "#6EE7B7", 2.48),
        ("3. Save เงินที่บริษัทถูกปรับ SLA (ร้องเรียนการให้บริการ M-Flow)", [c["sla"] for c in cost_monthly], avg2568[2], HEX_SKY, "#93C5FD", 4.72),
    ]
    legend_meta = [
        (RGBColor(0xE1, 0x1D, 0x48), RGBColor(0xFD, 0xA4, 0xAF), "Avg. 2568 (T+7 Save)", "(T+7) 2569"),
        (RGBColor(0x10, 0xB9, 0x81), RGBColor(0x6E, 0xE7, 0xB7), "Avg. 2568 (R1-R7 Txn)", "(R1-R7) 2569"),
        (RGBColor(0x3B, 0x82, 0xF6), RGBColor(0x93, 0xC5, 0xFD), "Avg. 2568 (SLA Save)", "ค่าปรับ SLA 2569"),
    ]
    for idx_c, (title_c, vals, avg_v, lc, bc, cy) in enumerate(chart_defs):
        dot_rgb, bar_rgb, leg_prev, leg_cur = legend_meta[idx_c]
        if idx_c > 0:
            for dx in np.linspace(3.55, 12.65, 36):
                _rect(s_cost, float(dx), cy - 0.11, 0.14, 0.03, fill=RGBColor(0xCB, 0xD5, 0xE1))
        # Colored circle bullet + title
        dot = s_cost.shapes.add_shape(MSO_SHAPE.OVAL, Inches(3.55), Inches(cy + 0.06), Inches(0.18), Inches(0.18))
        dot.fill.solid(); dot.fill.fore_color.rgb = dot_rgb; dot.line.fill.background()
        _strip_shadow(dot)
        _text(s_cost, 3.80, cy, 5.4, 0.30, title_c, size=11, bold=True, color=NAVY)
        # Right-side inline legends
        _rect(s_cost, 9.20, cy + 0.10, 0.22, 0.10, fill=bar_rgb, rounded=True)
        _text(s_cost, 9.46, cy + 0.02, 1.70, 0.25, leg_prev, size=7.5, color=MUTED)
        _rect(s_cost, 11.20, cy + 0.12, 0.22, 0.06, fill=dot_rgb, rounded=True)
        _text(s_cost, 11.46, cy + 0.02, 1.45, 0.25, leg_cur, size=7.5, color=MUTED)
        s_cost.shapes.add_picture(_make_cost_trend_chart(c_labels, vals, avg_v, lc, bc), Inches(3.52), Inches(cy + 0.30), width=Inches(9.35), height=Inches(1.76))

    # 5b. Team QC Performance & Donut
    qc_sel = [q for q in data["qc_by_month"].get(selected_ym, []) if q["status"] in ("ทีม QC", "")]
    s_qc = _new_blank(prs)
    tot_qc_work = sum(q["total"] for q in qc_sel)
    tot_qc_err = sum(q["found_err"] for q in qc_sel)
    tot_qc_pday = sum(q["prod_day"] for q in qc_sel)
    _header(s_qc, "สรุปผลงานและสัดส่วน Product/Day (ทีม QC)", f"ประจำเดือน {sel_label}  •  ยอดตรวจรวม {tot_qc_work:,.0f} รายการ", badge="TEAM QC")

    _rect(s_qc, 0.45, 1.15, 7.65, 5.65, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
    _rect(s_qc, 0.45, 1.15, 7.65, 0.50, fill=ICE_BLUE_HDR)
    _text(s_qc, 0.65, 1.15, 7.2, 0.50, "สรุปยอดตรวจสอบรายบุคคล", size=13, bold=True, color=NAVY)
    q_rows = []
    for q in qc_sel:
        pct = (q["prod_day"] / tot_qc_pday * 100.0) if tot_qc_pday > 0 else 0.0
        q_rows.append([
            f"{q['full_name']} ({q['nick']})",
            f"{q['t7']:,.0f}", f"{q['r1_r10']:,.0f}", f"{q['total']:,.0f}",
            f"{q['found_err']:,.0f}", f"{q['work_days']:,.0f}", f"{q['prod_day']:,.1f}", f"{pct:.1f}%",
        ])
    if q_rows:
        _add_table(s_qc, 0.62, 1.85, 7.30, min(3.75, 0.50 + 0.55 * len(q_rows)),
                   ["ชื่อ - สกุล", "T+7", "R1–R10", "รวม", "เจอผิด", "วัน", "Prod/Day", "%"],
                   q_rows, [2.6, 0.8, 0.8, 0.85, 0.75, 0.55, 0.85, 0.65], font_size=9.0)
    _rect(s_qc, 0.65, 5.88, 7.25, 0.72, fill=WHITE, line=LINE_GRAY, line_pt=0.7, rounded=True)
    _text(s_qc, 0.85, 5.88, 3.6, 0.72, f"รวมตรวจทั้งหมด  {tot_qc_work:,.0f}", size=13.5, bold=True, color=NAVY)
    _text(s_qc, 4.45, 5.88, 3.25, 0.72, f"เจออนุมัติผิดรวม  {tot_qc_err:,.0f}  รายการ", size=12.5, bold=True, color=CORAL, align=PP_ALIGN.RIGHT)

    _rect(s_qc, 8.35, 1.15, 4.53, 5.65, fill=ICE_TEAL, line=ICE_TEAL_HDR, line_pt=1, rounded=True)
    _rect(s_qc, 8.35, 1.15, 4.53, 0.50, fill=ICE_TEAL_HDR)
    _text(s_qc, 8.55, 1.15, 4.1, 0.50, "สัดส่วน Product/Day (%)", size=13, bold=True, color=NAVY)
    s_qc.shapes.add_picture(_make_donut([q["prod_day"] for q in qc_sel], f"{tot_qc_pday:,.0f}", "รวม Prod/Day"), Inches(9.20), Inches(1.85), width=Inches(2.85))
    for qi, q in enumerate(qc_sel[:8]):
        pct = (q["prod_day"] / tot_qc_pday * 100.0) if tot_qc_pday > 0 else 0.0
        qy = 4.92 + qi * 0.31
        _rect(s_qc, 8.70, qy + 0.07, 0.14, 0.14, fill=RGBColor.from_string(DONUT_COLORS[qi % len(DONUT_COLORS)][1:]), rounded=True)
        _text(s_qc, 8.95, qy, 2.2, 0.28, q["nick"], size=10, color=NAVY)
        _text(s_qc, 11.45, qy, 1.05, 0.28, f"{pct:.1f}%", size=10.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)

    # ── Closing Slide (Audit Soft Corporate V2)
    s_end = _new_blank(prs)
    s_end.shapes.add_picture(io.BytesIO(_get_ribbon_bytes()), Inches(5.40), Inches(0.28), width=Inches(7.60))
    _add_slash_mark(s_end, 0.68, 0.58, w=0.30, h=0.52, gap=0.10)
    _text(s_end, 1.50, 0.63, 4.0, 0.42, "Monthly Report", size=16, bold=True, color=NAVY)
    _text(s_end, 0.68, 2.25, 5.5, 1.1, "THANK", size=60, bold=True, color=NAVY)
    _text(s_end, 0.68, 3.12, 5.5, 1.1, "YOU", size=60, bold=True, color=TEAL_DARK)
    _rect(s_end, 0.68, 4.25, 1.45, 0.10, fill=TEAL, rounded=True)
    _text(s_end, 0.68, 4.55, 5.2, 0.45, f"รายงานประจำเดือน MLPR • {sel_label}", size=14, color=MUTED)

    # Stamp page numbers cleanly (skip left line/label on dark teal sidebar cost slide)
    total_slides = len(prs.slides)
    for idx_s, sl in enumerate(prs.slides, start=1):
        if sl is s_cost:
            _text(sl, 11.4, 7.08, 1.48, 0.28, f"{idx_s:02d}  /  {total_slides:02d}", size=8.5, bold=True, color=MUTED, align=PP_ALIGN.RIGHT)
        else:
            _footer(sl, idx_s, total_slides)

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()
