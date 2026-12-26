# -*- coding: utf-8 -*-
"""
Generates a 2-view engineering schematic (bottom view + side cross-section)
of the revised 4 mm poplar plywood spreader plate and 5 x M3 bolt pattern
with internal 20 x 20 x 3 mm backing pads for the nose landing gear mount.

Usage:
    python scripts/python/nose_gear_bolt_schematic.py
    python scripts/python/nose_gear_bolt_schematic.py --plate-thickness "4 mm" --output outputs/nose_gear_bolt_schematic.png
"""

import argparse
import math
from pathlib import Path
import pymupdf

REPO_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUT = REPO_ROOT / "outputs" / "nose_gear_bolt_schematic.png"
FONT_REG = r"C:\Windows\Fonts\arial.ttf"
FONT_BLD = r"C:\Windows\Fonts\arialbd.ttf"

BLACK = (0.0, 0.0, 0.0)
DARK = (0.18, 0.18, 0.18)
MID = (0.45, 0.45, 0.45)
LIGHT = (0.82, 0.82, 0.82)
WHITE = (1.0, 1.0, 1.0)


def _load_fonts():
    if Path(FONT_REG).exists() and Path(FONT_BLD).exists():
        return pymupdf.Font(fontfile=FONT_REG), pymupdf.Font(fontfile=FONT_BLD), FONT_REG, FONT_BLD
    return pymupdf.Font("helv"), pymupdf.Font("hebo"), None, None


def hatch_rect(page, rect, spacing=6.0, angle_deg=45.0, color=MID, width=0.45, cross=False):
    x0, y0, x1, y1 = rect.x0, rect.y0, rect.x1, rect.y1
    w, h = x1 - x0, y1 - y0

    def draw_family(slope):
        c_min = min(0.0, -slope * w)
        c_max = max(h, h - slope * w)
        step = spacing * math.sqrt(1 + slope * slope)
        c = c_min + step * 0.35
        while c < c_max:
            pts = []
            yl = y0 + c
            if y0 <= yl <= y1:
                pts.append((x0, yl))
            yr = y0 + slope * w + c
            if y0 <= yr <= y1:
                pts.append((x1, yr))
            if abs(slope) > 1e-6:
                xt = x0 - c / slope
                if x0 < xt < x1:
                    pts.append((xt, y0))
                xb = x0 + (h - c) / slope
                if x0 < xb < x1:
                    pts.append((xb, y1))
            if len(pts) >= 2:
                page.draw_line(pts[0], pts[1], color=color, width=width)
            c += step

    draw_family(1.0)
    if cross:
        draw_family(-1.0)


def build_schematic(out_png: Path, ply_thk_label: str = "4 mm"):
    f_reg, f_bld, ff_reg, ff_bld = _load_fonts()
    ply_thk_mm = 4.0 if "4" in ply_thk_label else 3.0

    def txt(page, x, y, s, size=9.0, bold=False, color=BLACK, align="left"):
        fo = f_bld if bold else f_reg
        w = fo.text_length(s, fontsize=size)
        if align == "center":
            x = x - w * 0.5
        elif align == "right":
            x = x - w
        if ff_reg and ff_bld:
            fn = "F_BLD" if bold else "F_REG"
            ff = ff_bld if bold else ff_reg
            page.insert_text((x, y), s, fontname=fn, fontfile=ff, fontsize=size, color=color)
        else:
            fn = "hebo" if bold else "helv"
            page.insert_text((x, y), s, fontname=fn, fontsize=size, color=color)

    def arrow_h(page, x1, x2, y, label, ext_y1=None, ext_y2=None, text_dy=-4.0, size=8.2):
        if ext_y1 is not None:
            page.draw_line((x1, ext_y1), (x1, y + (4 if y > ext_y1 else -4)), color=DARK, width=0.55)
        if ext_y2 is not None:
            page.draw_line((x2, ext_y2), (x2, y + (4 if y > ext_y2 else -4)), color=DARK, width=0.55)
        page.draw_line((x1, y), (x2, y), color=BLACK, width=0.7)
        for ax, sign in [(x1, 1), (x2, -1)]:
            pts = [(ax, y), (ax + sign * 5.0, y - 2.0), (ax + sign * 5.0, y + 2.0)]
            page.draw_polyline(pts + [pts[0]], color=BLACK, fill=BLACK, width=0.4)
        tw = f_reg.text_length(label, fontsize=size)
        cx = 0.5 * (x1 + x2)
        if abs(text_dy) < 2.0:
            page.draw_rect(pymupdf.Rect(cx - tw * 0.5 - 3, y - size * 0.6, cx + tw * 0.5 + 3, y + size * 0.5), color=WHITE, fill=WHITE)
            txt(page, cx, y + size * 0.32, label, size=size, align="center")
        else:
            txt(page, cx, y + text_dy, label, size=size, align="center")

    def arrow_v(page, x, y1, y2, label, ext_x1=None, ext_x2=None, text_dx=6.0, align="left", size=8.2):
        if ext_x1 is not None:
            page.draw_line((ext_x1, y1), (x + (4 if x > ext_x1 else -4), y1), color=DARK, width=0.55)
        if ext_x2 is not None:
            page.draw_line((ext_x2, y2), (x + (4 if x > ext_x2 else -4), y2), color=DARK, width=0.55)
        page.draw_line((x, y1), (x, y2), color=BLACK, width=0.7)
        for ay, sign in [(y1, 1), (y2, -1)]:
            pts = [(x, ay), (x - 2.0, ay + sign * 5.0), (x + 2.0, ay + sign * 5.0)]
            page.draw_polyline(pts + [pts[0]], color=BLACK, fill=BLACK, width=0.4)
        cy = 0.5 * (y1 + y2)
        txt(page, x + text_dx, cy + size * 0.35, label, size=size, align=align)

    W, H = 960.0, 440.0
    doc = pymupdf.open()
    page = doc.new_page(width=W, height=H)
    page.draw_rect(pymupdf.Rect(0, 0, W, H), color=WHITE, fill=WHITE)

    page.draw_rect(pymupdf.Rect(8, 8, W - 8, H - 8), color=DARK, width=0.8)
    page.draw_line((485, 36), (485, H - 18), color=MID, width=0.6, dashes="[4 3]")

    txt(page, 20, 27, f"ÖN İNİŞ TAKIMI — 5 × M3 CIVATALI GÖVDE BAĞLANTI ŞEMASI ({ply_thk_label} KAVAK KONTRPLAK)", size=10.5, bold=True)
    page.draw_line((8, 36), (W - 8, 36), color=DARK, width=0.7)

    # VIEW A (LEFT): BOTTOM VIEW (Y-Z PLANE)
    txt(page, 246, 56, "GÖRÜNÜM A: ALT GÖRÜNÜM (Y–Z DÜZLEMİ)", size=9.5, bold=True, align="center")
    scA = 3.35
    cxA, cyA = 230.0, 218.0
    pwA, phA = 80.0 * scA, 60.0 * scA
    plate_rect = pymupdf.Rect(cxA - pwA / 2, cyA - phA / 2, cxA + pwA / 2, cyA + phA / 2)
    page.draw_rect(plate_rect, color=BLACK, width=1.6)

    fwA, fhA = 22.07 * scA, 20.0 * scA
    face24_rect = pymupdf.Rect(cxA - fwA / 2, cyA - fhA / 2, cxA + fwA / 2, cyA + fhA / 2)
    hatch_rect(page, face24_rect, spacing=5.5, color=MID, width=0.45)
    page.draw_rect(face24_rect, color=BLACK, width=1.0)

    bolts_rel = [
        (0.0, 0.0, "Merkez M3 (#24)"),
        (-30.0, -20.0, ""),
        (+30.0, -20.0, ""),
        (-30.0, +20.0, ""),
        (+30.0, +20.0, ""),
    ]

    b20 = 20.0 * scA
    for dz, dy, _ in bolts_rel:
        bx = cxA + dz * scA
        by = cyA + dy * scA
        r_back = pymupdf.Rect(bx - b20 / 2, by - b20 / 2, bx + b20 / 2, by + b20 / 2)
        page.draw_rect(r_back, color=DARK, width=0.75, dashes="[4 3]")

    page.draw_line((plate_rect.x0 - 10, cyA), (plate_rect.x1 + 10, cyA), color=MID, width=0.45, dashes="[8 3 2 3]")
    page.draw_line((cxA, plate_rect.y0 - 10), (cxA, plate_rect.y1 + 10), color=MID, width=0.45, dashes="[8 3 2 3]")

    r_hole = 1.8 * scA
    r_head = 3.2 * scA
    for dz, dy, _ in bolts_rel:
        bx = cxA + dz * scA
        by = cyA + dy * scA
        page.draw_circle((bx, by), r_head, color=BLACK, fill=WHITE, width=0.7)
        page.draw_circle((bx, by), r_hole, color=BLACK, fill=BLACK, width=0.7)
        page.draw_line((bx - r_head - 4, by), (bx + r_head + 4, by), color=BLACK, width=0.45)
        page.draw_line((bx, by - r_head - 4), (bx, by + r_head + 4), color=BLACK, width=0.45)

    arrow_h(page, plate_rect.x0, plate_rect.x1, plate_rect.y0 - 34, "80 mm (Dış Kontrplak Uzunluğu)", ext_y1=plate_rect.y0, ext_y2=plate_rect.y0, text_dy=-4)
    bx_L = cxA - 30.0 * scA
    bx_R = cxA + 30.0 * scA
    arrow_h(page, bx_L, bx_R, plate_rect.y0 - 15, "60 mm (Cıvata Z Aralığı)", ext_y1=cyA - 20 * scA - 8, ext_y2=cyA - 20 * scA - 8, text_dy=-3.5, size=7.8)
    arrow_h(page, plate_rect.x0, bx_L, plate_rect.y1 + 16, "10 mm", ext_y1=plate_rect.y1, ext_y2=cyA + 20 * scA + 8, text_dy=10.5, size=7.8)

    by_T = cyA - 20.0 * scA
    by_B = cyA + 20.0 * scA
    arrow_v(page, plate_rect.x1 + 48, plate_rect.y0, plate_rect.y1, "60 mm", ext_x1=plate_rect.x1, ext_x2=plate_rect.x1, text_dx=4, size=8.0)
    arrow_v(page, plate_rect.x1 + 16, by_T, by_B, "40 mm", ext_x1=bx_R + 8, ext_x2=bx_R + 8, text_dx=4, size=7.8)
    arrow_v(page, plate_rect.x0 - 18, plate_rect.y0, by_T, "10 mm", ext_x1=plate_rect.x0, ext_x2=bx_L - 8, text_dx=-4, align="right", size=7.8)

    bx_bl, by_bl = cxA - 30 * scA, cyA + 20 * scA
    page.draw_line((bx_bl - 2, by_bl + r_head), (112, plate_rect.y1 + 42), color=BLACK, width=0.6)
    txt(page, 112, plate_rect.y1 + 53, "Köşe M3 Cıvatalar (4×)", size=8.0, bold=True, align="center")
    txt(page, 112, plate_rect.y1 + 63, "Kenarlardan 10 mm içeride", size=7.5, align="center")

    page.draw_line((cxA + 6, cyA + 12), (cxA + 16, plate_rect.y1 + 22), color=BLACK, width=0.6)
    txt(page, cxA + 18, plate_rect.y1 + 31, "PLA #24 Temas (20×22,1 mm)", size=7.8, bold=True)
    txt(page, cxA + 18, plate_rect.y1 + 41, "+ Merkez M3 (Y=10, Z=12 mm)", size=7.4)

    bx_br, by_br = cxA + 30 * scA, cyA + 20 * scA
    page.draw_line((bx_br + b20 * 0.35, by_br + b20 * 0.5), (382, plate_rect.y1 + 52), color=BLACK, width=0.6)
    txt(page, 382, plate_rect.y1 + 63, "Kesikli Kare: İç 20×20×3 mm", size=7.8, bold=True, align="center")
    txt(page, 382, plate_rect.y1 + 73, "Kontrplak Karşı Parça (5×)", size=7.5, align="center")

    txt(page, 24, H - 22, "Toplam Bağlantı: 5 × M3 Cıvata + Geniş Pul + Fiberli Somun (Ölçüler mm)", size=8.2, bold=True)

    # VIEW B (RIGHT): SIDE SECTION (X-Z PLANE)
    txt(page, 725, 56, "GÖRÜNÜM B: YAN KESİT (KATMAN VE CIVATA DÜZENİ)", size=9.5, bold=True, align="center")
    scB = 3.25
    cxB = 695.0
    y_xps_top = 152.0
    h_xps = 30.0 * scB
    y_xps_bot = y_xps_top + h_xps
    h_ply_out = ply_thk_mm * scB
    y_ply_bot = y_xps_bot + h_ply_out
    h_ply_in = 3.0 * scB
    y_in_top = y_xps_top - h_ply_in

    pwB = 80.0 * scB
    xwB = 104.0 * scB

    r_xps = pymupdf.Rect(cxB - xwB / 2, y_xps_top, cxB + xwB / 2, y_xps_bot)
    hatch_rect(page, r_xps, spacing=9.0, color=(0.68, 0.68, 0.68), width=0.45, cross=True)
    page.draw_rect(r_xps, color=BLACK, width=1.1)
    bay_cx = cxB - 15.0 * scB
    page.draw_rect(pymupdf.Rect(bay_cx - 38, y_xps_top + 32, bay_cx + 38, y_xps_top + 60), color=WHITE, fill=WHITE, width=0.5)
    txt(page, bay_cx, y_xps_top + 44, "XPS 35 DNS", size=8.0, bold=True, align="center")
    txt(page, bay_cx, y_xps_top + 55, "Köpük (30 mm)", size=7.8, align="center")

    r_ply_out = pymupdf.Rect(cxB - pwB / 2, y_xps_bot, cxB + pwB / 2, y_ply_bot)
    page.draw_rect(r_ply_out, color=BLACK, fill=WHITE, width=1.2)
    for gy in [y_xps_bot + h_ply_out * 0.33, y_xps_bot + h_ply_out * 0.67]:
        page.draw_line((r_ply_out.x0 + 2, gy), (r_ply_out.x1 - 2, gy), color=MID, width=0.45)

    fwB = 22.07 * scB
    pla_pts = [
        (cxB - fwB / 2, y_ply_bot),
        (cxB + fwB / 2, y_ply_bot),
        (cxB + fwB / 2 + 26, y_ply_bot + 78),
        (cxB - fwB / 2 + 12, y_ply_bot + 78),
    ]
    page.draw_polyline(pla_pts + [pla_pts[0]], color=BLACK, fill=(0.94, 0.94, 0.94), width=1.2)
    txt(page, cxB + 11, y_ply_bot + 54, "PLA Ön", size=7.8, bold=True, align="center")
    txt(page, cxB + 11, y_ply_bot + 64, "İniş Takımı", size=7.8, bold=True, align="center")

    b20B = 20.0 * scB
    for dz in [-30.0, 0.0, +30.0]:
        bx = cxB + dz * scB
        r_in = pymupdf.Rect(bx - b20B / 2, y_in_top, bx + b20B / 2, y_xps_top)
        page.draw_rect(r_in, color=BLACK, fill=WHITE, width=1.1)
        page.draw_line((r_in.x0 + 2, y_in_top + h_ply_in * 0.5), (r_in.x1 - 2, y_in_top + h_ply_in * 0.5), color=MID, width=0.45)

        sh_w = 5.0
        if dz == 0.0:
            y_head_bot = y_ply_bot + 26.0
            y_head_top = y_ply_bot + 21.0
            page.draw_rect(pymupdf.Rect(bx - 6.0, y_head_top - 2, bx + 6.0, y_head_bot + 1), color=WHITE, fill=WHITE)
        else:
            y_head_top = y_ply_bot
            y_head_bot = y_ply_bot + 5.5

        y_washer_bot = y_in_top
        y_washer_top = y_in_top - 3.0
        y_nut_top = y_washer_top - 6.5
        y_bolt_tip = y_nut_top - 4.0

        page.draw_rect(pymupdf.Rect(bx - sh_w / 2, y_bolt_tip, bx + sh_w / 2, y_head_top), color=BLACK, fill=(0.88, 0.88, 0.88), width=0.8)
        page.draw_rect(pymupdf.Rect(bx - 5.5, y_head_top, bx + 5.5, y_head_bot), color=BLACK, fill=DARK, width=0.8)
        page.draw_rect(pymupdf.Rect(bx - 8.5, y_washer_top, bx + 8.5, y_washer_bot), color=BLACK, fill=(0.7, 0.7, 0.7), width=0.8)
        page.draw_rect(pymupdf.Rect(bx - 5.8, y_nut_top, bx + 5.8, y_washer_top), color=BLACK, fill=WHITE, width=0.9)
        page.draw_line((bx - 2.9, y_nut_top), (bx - 2.9, y_washer_top), color=BLACK, width=0.55)
        page.draw_line((bx + 2.9, y_nut_top), (bx + 2.9, y_washer_top), color=BLACK, width=0.55)
        page.draw_line((bx, y_bolt_tip - 5), (bx, y_head_bot + 5), color=BLACK, width=0.45, dashes="[6 2 2 2]")

    txt(page, cxB - 30 * scB, y_in_top - 34, "İç Karşı Plaka", size=7.8, bold=True, align="center")
    txt(page, cxB - 30 * scB, y_in_top - 24, "20×20×3 mm (5×)", size=7.4, align="center")
    page.draw_line((cxB - 30 * scB - 18, y_in_top - 20), (cxB - 30 * scB - 18, y_in_top), color=BLACK, width=0.6)

    txt(page, cxB + 28, y_in_top - 48, "M3 Fiberli Somun + Geniş Pul", size=8.0, bold=True)
    page.draw_line((cxB + 6, y_in_top - 6), (cxB + 26, y_in_top - 49), color=BLACK, width=0.6)

    txt(page, cxB + 30 * scB + 22, y_in_top - 30, "Gövde İçi Tarafı", size=7.8, bold=True)
    txt(page, cxB + 30 * scB + 22, y_in_top - 20, "(Somun ezmesini önler)", size=7.2)

    page.draw_line((r_ply_out.x0 + 8, y_xps_bot + h_ply_out * 0.5), (540, y_ply_bot + 26), color=BLACK, width=0.6)
    txt(page, 498, y_ply_bot + 38, "Dış Kontrplak Plaka", size=7.9, bold=True)
    txt(page, 498, y_ply_bot + 48, f"60 × 80 × {ply_thk_label}", size=7.5)

    page.draw_line((cxB - 30 * scB, y_ply_bot + 6), (cxB - 24 * scB, y_ply_bot + 66), color=BLACK, width=0.6)
    txt(page, cxB - 24 * scB, y_ply_bot + 78, "5 × M3 Cıvata (Alttan)", size=7.8, bold=True, align="center")

    page.draw_line((r_ply_out.x1 - 12, y_xps_bot), (cxB + 126, y_ply_bot + 32), color=BLACK, width=0.6)
    txt(page, cxB + 122, y_ply_bot + 43, "2K Epoksi / PU Tutkal", size=7.9, bold=True)
    txt(page, cxB + 122, y_ply_bot + 53, "(Plaka–XPS ve Yüzey #24)", size=7.3)

    arrow_v(page, r_xps.x1 + 14, y_xps_top, y_xps_bot, "30 mm", ext_x1=r_xps.x1, ext_x2=r_xps.x1, text_dx=4, size=7.8)
    arrow_v(page, r_xps.x1 + 14, y_xps_bot, y_ply_bot, ply_thk_label, ext_x1=r_ply_out.x1, ext_x2=r_ply_out.x1, text_dx=4, size=7.8)

    txt(page, 500, H - 22, "Kesit Notu: Dışta tam plaka (60×80 mm), içte cıvata başı/somun altı lokal 20×20×3 mm takviye.", size=7.8)

    out_png.parent.mkdir(parents=True, exist_ok=True)
    pix = page.get_pixmap(dpi=220)
    pix.save(str(out_png))
    doc.close()
    print(f"Saved schematic: {out_png} ({pix.width}x{pix.height}, PLY={ply_thk_label})")


def main():
    parser = argparse.ArgumentParser(description="Generate 2-view 5x M3 nose landing gear mount schematic.")
    parser.add_argument("--plate-thickness", default="4 mm", help='Spreader plate thickness label, e.g. "4 mm" or "3 mm"')
    parser.add_argument("--output", type=Path, default=DEFAULT_OUT, help="Output PNG path")
    args = parser.parse_args()
    build_schematic(args.output, args.plate_thickness)


if __name__ == "__main__":
    main()
