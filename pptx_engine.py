"""PowerPoint generator for MLPR Monthly Report (matches MLPR_Sample_Presentation.pptx style)."""
from __future__ import annotations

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


def _header(slide, title: str, subtitle: str, badge: str = ""):
    _rect(slide, 0.42, 0.30, 0.06, 0.56, fill=SKY, rounded=True)
    _text(slide, 0.58, 0.25, 9.6, 0.48, title, size=22, bold=True, color=NAVY)
    _rect(slide, 0.58, 0.74, 1.05, 0.07, fill=TEAL, rounded=True)
    if subtitle:
        _text(slide, 1.75, 0.67, 8.6, 0.28, subtitle, size=10.5, color=MUTED)
    if badge:
        _rect(slide, 10.65, 0.32, 2.25, 0.38, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
        _text(slide, 10.65, 0.32, 2.25, 0.38, badge, size=9.5, bold=True, color=SKY, align=PP_ALIGN.CENTER)


def _footer(slide, page_no: int, total_pages: int):
    _rect(slide, 0.45, 7.03, 12.43, 0.015, fill=LINE_GRAY)
    _text(slide, 0.45, 7.08, 6.0, 0.28, "MLPR  •  MONTHLY REPORT", size=8.5, bold=True, color=MUTED)
    _text(slide, 11.4, 7.08, 1.48, 0.28, f"{page_no:02d}  /  {total_pages:02d}", size=8.5, bold=True, color=NAVY, align=PP_ALIGN.RIGHT)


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


def _img_buf(fig) -> io.BytesIO:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=180, bbox_inches="tight", facecolor="none", transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf


def _make_daily_bar_chart(daily: List[Dict[str, Any]], target_pct: float) -> io.BytesIO:
    days = [d["day"] for d in daily]
    accs = [d["acc"] for d in daily]
    min_y = max(0.0, min(min(accs) - 2.0, target_pct - 2.0))
    if target_pct >= 99.0:
        min_y = max(min(min(accs) - 1.0, 96.5), 0.0)
    max_y = min(100.5, max(max(accs) + 0.5, 100.2))

    fig, ax = plt.subplots(figsize=(7.2, 2.35))
    colors = [HEX_TEAL if a >= target_pct else HEX_CORAL for a in accs]
    ax.bar(days, accs, color=colors, width=0.68, alpha=0.92, zorder=3)
    ax.axhline(target_pct, color=HEX_TEAL_DARK, linestyle="--", linewidth=1.3, zorder=4)
    ax.set_ylim(min_y, max_y)
    ax.set_xlim(0.3, len(days) + 0.7)
    ax.set_xticks([d for d in days if d == 1 or d % 2 == 1 or d == len(days)])
    ax.tick_params(axis="both", labelsize=7.5, colors=HEX_MUTED)
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:.1f}%")
    ax.grid(axis="y", color="#CBD5E1", linewidth=0.5, zorder=0)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    return _img_buf(fig)


def _make_donut(values: List[float], center_top: str, center_sub: str = "", colors: Optional[List[str]] = None) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(2.4, 2.4))
    total = sum(v for v in values if v > 0)
    if total <= 0:
        ax.pie([1], colors=["#E2E8F0"], wedgeprops=dict(width=0.30, edgecolor="white"))
    else:
        cs = (colors or DONUT_COLORS)[:len(values)]
        ax.pie(values, colors=cs, startangle=90, counterclock=False, wedgeprops=dict(width=0.30, edgecolor="white", linewidth=1.5))
    ax.text(0, 0.08 if center_sub else 0.0, center_top, ha="center", va="center", fontsize=14, fontweight="bold", color=HEX_NAVY)
    if center_sub:
        ax.text(0, -0.20, center_sub, ha="center", va="center", fontsize=7.5, color=HEX_MUTED)
    ax.set_aspect("equal")
    return _img_buf(fig)


def _make_3m_bar(labels: List[str], values: List[float], is_pct: bool = False, target_pct: Optional[float] = None) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(5.3, 2.8))
    x = np.arange(len(labels))
    bar_colors = [HEX_SKY] * max(0, len(labels) - 1) + [HEX_TEAL]
    bars = ax.bar(x, values, color=bar_colors[:len(labels)], width=0.52, zorder=3)
    if is_pct and target_pct is not None:
        ax.axhline(target_pct, color=HEX_TEAL_DARK, linestyle="--", linewidth=1.3, zorder=4)
        lo = max(0.0, min(min(values) - 1.5, target_pct - 2.0))
        ax.set_ylim(lo, min(101.0, max(values) + 1.5))
        ax.yaxis.set_major_formatter(lambda v, _: f"{v:.1f}%")
    else:
        ax.set_ylim(0, max(values) * 1.25 if max(values) > 0 else 10)
        ax.yaxis.set_major_formatter(lambda v, _: f"{v:,.0f}")
    for b, v in zip(bars, values):
        txt = f"{v:.2f}%" if is_pct else f"{v:,.0f}"
        ax.text(b.get_x() + b.get_width() / 2, v, txt, ha="center", va="bottom", fontsize=9, fontweight="bold", color=HEX_NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9, color=HEX_NAVY)
    ax.tick_params(axis="y", labelsize=8, colors=HEX_MUTED)
    ax.grid(axis="y", color="#CBD5E1", linewidth=0.5, zorder=0)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    return _img_buf(fig)


def _make_cost_trend_chart(labels: List[str], values: List[float], avg_prev: float, line_color: str, bar_color: str) -> io.BytesIO:
    fig, ax = plt.subplots(figsize=(9.2, 1.85))
    x = np.arange(len(labels) + 1)
    all_labels = ["2568"] + labels
    # Baseline bar for 2568
    ax.bar([0], [avg_prev], color=bar_color, alpha=0.55, width=0.48, zorder=3)
    ax.text(0, avg_prev, f"{avg_prev:,.0f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=HEX_NAVY,
            bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="#CBD5E1", lw=0.7))
    # Monthly line + area
    if values:
        mx = np.arange(1, len(values) + 1)
        ax.plot(mx, values, color=line_color, marker="o", markersize=4.5, linewidth=2.0, zorder=4)
        ax.fill_between(mx, values, color=line_color, alpha=0.14, zorder=2)
        for xi, yi in zip(mx, values):
            ax.text(xi, yi, f"{yi:,.0f}", ha="center", va="bottom", fontsize=7, fontweight="bold", color=line_color,
                    bbox=dict(boxstyle="round,pad=0.16", fc="white", ec=line_color, lw=0.6))
    ymax = max([avg_prev] + values) if values or avg_prev else 100
    ax.set_ylim(0, ymax * 1.28)
    ax.set_xticks(x)
    ax.set_xticklabels(all_labels, fontsize=7.5, color=HEX_NAVY)
    ax.tick_params(axis="y", labelsize=7, colors=HEX_MUTED)
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:,.0f}")
    ax.grid(axis="y", color="#CBD5E1", linewidth=0.5, zorder=0)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color("#CBD5E1")
    return _img_buf(fig)


def _add_divider(prs: Presentation, num: str, title: str, subtitle: str):
    s = _new_blank(prs)
    _text(s, 0.75, 2.75, 6.0, 1.0, title, size=36, bold=True, color=NAVY)
    _rect(s, 0.75, 3.72, 1.65, 0.10, fill=TEAL, rounded=True)
    _text(s, 0.75, 3.98, 5.8, 0.65, subtitle, size=14, color=MUTED)
    _rect(s, 6.7, 0.55, 5.95, 6.1, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
    _rect(s, 8.05, 2.25, 3.25, 2.7, fill=WHITE, line=LINE_GRAY, line_pt=1, rounded=True)
    _text(s, 8.05, 2.25, 3.25, 2.7, num, size=82, bold=True, color=SKY, align=PP_ALIGN.CENTER)
    return s


def build_mlpr_pptx(
    data: Dict[str, Any],
    selected_ym: str,
    t7_target: float = 99.5,
    r_target: float = 85.0,
    avg2568: Tuple[float, float, float] = (420000.0, 285000.0, 150000.0),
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

    # ── 1. Cover Slide
    s_cov = _new_blank(prs)
    _text(s_cov, 0.80, 0.65, 5.0, 0.4, "Monthly Report", size=16, bold=True, color=NAVY)
    _text(s_cov, 0.80, 2.00, 5.6, 1.3, "MLPR", size=68, bold=True, color=NAVY)
    _rect(s_cov, 0.80, 3.30, 1.45, 0.11, fill=TEAL, rounded=True)
    _text(s_cov, 0.80, 4.10, 5.0, 0.55, sel_label, size=24, bold=True, color=TEAL_DARK)
    _rect(s_cov, 0.80, 4.88, 5.0, 0.025, fill=LINE_GRAY)
    _text(s_cov, 0.80, 5.08, 5.5, 0.35, "M-Flow Operations  •  T+7 / R1–R10", size=13, bold=True, color=NAVY)
    _text(s_cov, 0.80, 5.45, 5.5, 0.35, "ทีมหลัก  •  Temp  •  ทีม QC", size=12, color=MUTED)
    _rect(s_cov, 6.75, 0.55, 5.95, 6.1, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
    _rect(s_cov, 7.65, 2.15, 4.15, 2.75, fill=WHITE, line=LINE_GRAY, line_pt=1, rounded=True)
    _text(s_cov, 7.65, 2.55, 4.15, 0.7, "รายงานประจำเดือน", size=18, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    _text(s_cov, 7.65, 3.25, 4.15, 0.9, sel_be, size=48, bold=True, color=TEAL, align=PP_ALIGN.CENTER)
    _text(s_cov, 7.65, 4.18, 4.15, 0.4, "Connected to Google Sheets", size=10, color=MUTED, align=PP_ALIGN.CENTER)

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
        sd.shapes.add_picture(bar_buf, Inches(0.58), Inches(3.15), width=Inches(7.85))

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

    # ── SECTION 03: Temp Team
    temp_sel = data["temp_by_month"].get(selected_ym, [])
    _add_divider(prs, "03", "ทีม Temp", f"สรุปผลงานรายเดือน แบ่งตามจำนวนวันทำงาน • {sel_label}")
    tiers = [
        ("กลุ่ม 20–31 วันทำงาน (ทีม Temp)", lambda x: x["work_days"] >= 20),
        ("กลุ่ม 10–19 วันทำงาน (ทีม Temp)", lambda x: 10 <= x["work_days"] <= 19),
        ("กลุ่ม 1–9 วันทำงาน (ทีม Temp)", lambda x: x["work_days"] < 10),
    ]
    for tier_title, pred in tiers:
        t_list = sorted([x for x in temp_sel if pred(x)], key=lambda x: x["approve_per_day"], reverse=True)
        st_tmp = _new_blank(prs)
        _header(st_tmp, tier_title, f"เป้าหมาย Approve 4,000 รายการ/วัน • {sel_label}", badge="TEAM TEMP")
        if t_list:
            rows_show = t_list[:14]
            t_rows = [
                [f"#{i+1}", f"{x['full_name']} ({x['nick']})" if x['nick'] else x['full_name'], x["user_code"],
                 f"{x['work_days']:,.0f}", f"{x['total_approve']:,.0f}", f"{x['approve_per_day']:,.0f}", f"{x['qc_err']:,.0f}"]
                for i, x in enumerate(rows_show)
            ]
            _add_table(st_tmp, 0.45, 1.25, 12.43, min(5.45, 0.46 + 0.34 * len(rows_show)),
                       ["#", "ชื่อ - สกุล (ชื่อเล่น)", "UserCode", "วันทำงาน", "รวมอนุมัติ", "เฉลี่ย/วัน", "QC ผิด"],
                       t_rows, [0.55, 3.2, 2.0, 1.0, 1.4, 1.3, 0.9], font_size=8.8, hdr_fill=ICE_TEAL_HDR)
        else:
            _text(st_tmp, 1.0, 3.2, 11.3, 0.8, "ไม่มีข้อมูลพนักงาน Temp ในกลุ่มนี้", size=14, color=MUTED, align=PP_ALIGN.CENTER)

    # ── SECTION 04: Top Performance & QC
    _add_divider(prs, "04", "Top Performance & QC", f"จัดอันดับผลงานดีเด่นและยอดผิด QC • {sel_label}")

    def _add_rank_slide(title_s: str, subtitle_s: str, items: List[Dict[str, Any]], val_fn, sub_fn, is_err=False):
        sr = _new_blank(prs)
        _header(sr, title_s, subtitle_s, badge="TOP RANKING")
        top_items = items[:10]
        if not top_items:
            _text(sr, 1.0, 3.2, 11.3, 0.8, "ไม่มีข้อมูลสำหรับจัดอันดับในเดือนนี้", size=14, color=MUTED, align=PP_ALIGN.CENTER)
            return
        row_h = 0.46 if len(top_items) > 6 else 0.72
        for i, it in enumerate(top_items):
            ry = 1.22 + i * (row_h + 0.09)
            bg = ICE_CORAL if (is_err and i < 3) else (ICE_TEAL if i < 3 else ICE_BLUE)
            badge_c = CORAL if (is_err and i < 3) else (TEAL_DARK if i < 3 else SKY)
            _rect(sr, 0.55, ry, 12.23, row_h, fill=bg, line=LINE_GRAY, line_pt=0.6, rounded=True)
            _rect(sr, 0.72, ry + (row_h - 0.34) / 2, 0.72, 0.34, fill=badge_c, rounded=True)
            _text(sr, 0.72, ry, 0.72, row_h, f"#{i+1}", size=10.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
            disp_name = f"{it['full_name']} ({it['nick']})" if it.get("nick") else it["full_name"]
            _text(sr, 1.65, ry, 6.2, row_h, disp_name, size=11, bold=True, color=NAVY)
            _text(sr, 7.9, ry, 2.8, row_h, val_fn(it), size=11, bold=True, color=CORAL if is_err else NAVY, align=PP_ALIGN.RIGHT)
            _text(sr, 10.85, ry, 1.75, row_h, sub_fn(it), size=9.5, color=MUTED, align=PP_ALIGN.RIGHT)

    _add_rank_slide(
        "Top Performance (ทีม Temp)", f"จัดอันดับตามยอดอนุมัติเฉลี่ย/วัน • {sel_label}",
        sorted(temp_sel, key=lambda x: x["approve_per_day"], reverse=True),
        lambda x: f"{x['approve_per_day']:,.0f} /วัน",
        lambda x: f"{x['work_days']:,.0f} วัน",
    )
    _add_rank_slide(
        "Top ยอดผิด QC (ทีม Temp)", f"จัดอันดับตามจำนวนยอดผิด QC สูงสุด • {sel_label}",
        sorted(temp_sel, key=lambda x: x["qc_err"], reverse=True),
        lambda x: f"{x['qc_err']:,.0f} รายการ",
        lambda x: f"{x['work_days']:,.0f} วัน",
        is_err=True,
    )
    _add_rank_slide(
        "Top Performance (ทีมหลัก 1–5)", f"จัดอันดับตาม Product/Day • {sel_label}",
        sorted(active_perm, key=lambda x: x["prod_day"], reverse=True),
        lambda x: f"{x['prod_day']:,.1f} /วัน",
        lambda x: f"{x['team']} • {x['work_days']:,.0f} วัน",
    )
    _add_rank_slide(
        "Top ยอดผิด QC (ทีมหลัก 1–5)", f"จัดอันดับตามจำนวนยอดผิด QC สูงสุด • {sel_label}",
        sorted(active_perm, key=lambda x: x["qc_err"], reverse=True),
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
        ("1. T+7 (Save เงินที่บริษัทต้องชดเชย)", [c["t7"] for c in cost_monthly], avg2568[0], HEX_ROSE, "#FDA4AF", 0.32),
        ("2. R1-R7 (บริษัทได้ค่าบริหาร Txn เพิ่ม)", [c["r1_r7"] for c in cost_monthly], avg2568[1], HEX_TEAL, "#6EE7B7", 2.62),
        ("3. Save เงินที่บริษัทถูกปรับ SLA (ร้องเรียนการให้บริการ M-Flow)", [c["sla"] for c in cost_monthly], avg2568[2], HEX_SKY, "#93C5FD", 4.92),
    ]
    for title_c, vals, avg_v, lc, bc, cy in chart_defs:
        _text(s_cost, 3.55, cy, 9.4, 0.34, title_c, size=12, bold=True, color=NAVY)
        s_cost.shapes.add_picture(_make_cost_trend_chart(c_labels, vals, avg_v, lc, bc), Inches(3.52), Inches(cy + 0.32), width=Inches(9.4))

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

    # ── Closing Slide
    s_end = _new_blank(prs)
    _text(s_end, 0.85, 2.55, 5.5, 1.0, "ขอบคุณ / Thank You", size=34, bold=True, color=NAVY)
    _rect(s_end, 0.85, 3.60, 1.65, 0.10, fill=TEAL, rounded=True)
    _text(s_end, 0.85, 3.92, 5.5, 0.55, f"รายงานประจำเดือน MLPR • {sel_label}", size=16, color=TEAL_DARK)
    _rect(s_end, 6.75, 0.55, 5.95, 6.1, fill=ICE_BLUE, line=ICE_BLUE_HDR, line_pt=1, rounded=True)
    _rect(s_end, 7.65, 2.35, 4.15, 2.35, fill=WHITE, line=LINE_GRAY, line_pt=1, rounded=True)
    _text(s_end, 7.65, 2.95, 4.15, 0.7, "MLPR Operations", size=24, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
    _text(s_end, 7.65, 3.68, 4.15, 0.45, sel_be, size=20, bold=True, color=TEAL, align=PP_ALIGN.CENTER)

    # Stamp page numbers across all slides except cover? Keep uniform X / N like sample
    total_slides = len(prs.slides)
    for idx_s, sl in enumerate(prs.slides, start=1):
        _footer(sl, idx_s, total_slides)

    out_buf = io.BytesIO()
    prs.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()
