# MailCraft — Dual-Mode Mass Mail & Invitation Label Automation
# Created by Danang Satria (https://github.com/Smurffahh/mailcraft)

__author__ = "Danang Satria"

import math
import os
from pathlib import Path
import shutil
import threading
from typing import Any, Callable

import reportlab.rl_config
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

from app.config.settings import (
    DEFAULT_LABEL_PRESET,
    FONTS_DIR,
    LABEL_ORIENTATION_LANDSCAPE,
    get_label_geometry,
)
from app.config.version import __app_name__, __author__, __repository__, __version__
from app.core.label_scanner import LabelGuest
from app.core.security import check_file_accessible_for_writing, safe_delete_file, to_win_abs_path

reportlab.rl_config.warnOnMissingFontGlyphs = 0

_FONT_LOCK = threading.Lock()
_FONT_CACHE: dict[str, tuple[str, str]] = {}

_WINDOWS_FONT_SPECS: dict[str, tuple[str, str, str, str]] = {
    "Times New Roman": ("MC_Times", "times.ttf", "MC_Times-Bold", "timesbd.ttf"),
    "Georgia": ("MC_Georgia", "georgia.ttf", "MC_Georgia-Bold", "georgiab.ttf"),
    "Arial": ("MC_Arial", "arial.ttf", "MC_Arial-Bold", "arialbd.ttf"),
    "Calibri": ("MC_Calibri", "calibri.ttf", "MC_Calibri-Bold", "calibrib.ttf"),
}


def resolve_label_fonts(font_choice: str = "Inter") -> tuple[str, str]:
    choice = str(font_choice or "Inter").strip()
    with _FONT_LOCK:
        if choice in _FONT_CACHE:
            return _FONT_CACHE[choice]

        if "Inter" not in _FONT_CACHE:
            inter_reg = FONTS_DIR / "Inter-Regular.ttf"
            inter_bold = FONTS_DIR / "Inter-Bold.ttf"
            if inter_reg.exists() and inter_bold.exists():
                try:
                    pdfmetrics.registerFont(TTFont("MC_Inter", str(inter_reg)))
                    pdfmetrics.registerFont(TTFont("MC_Inter-Bold", str(inter_bold)))
                    pdfmetrics.registerFontFamily("MC_Inter", normal="MC_Inter", bold="MC_Inter-Bold")
                    _FONT_CACHE["Inter"] = ("MC_Inter", "MC_Inter-Bold")
                except Exception:
                    _FONT_CACHE["Inter"] = ("Helvetica", "Helvetica-Bold")
            else:
                _FONT_CACHE["Inter"] = ("Helvetica", "Helvetica-Bold")

        if choice == "Inter":
            return _FONT_CACHE["Inter"]

        if choice in _WINDOWS_FONT_SPECS:
            reg_alias, reg_file, bold_alias, bold_file = _WINDOWS_FONT_SPECS[choice]
            win_fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
            reg_path = win_fonts / reg_file
            bold_path = win_fonts / bold_file
            if reg_path.exists() and bold_path.exists():
                try:
                    pdfmetrics.registerFont(TTFont(reg_alias, str(reg_path)))
                    pdfmetrics.registerFont(TTFont(bold_alias, str(bold_path)))
                    pdfmetrics.registerFontFamily(reg_alias, normal=reg_alias, bold=bold_alias)
                    _FONT_CACHE[choice] = (reg_alias, bold_alias)
                    return _FONT_CACHE[choice]
                except Exception:
                    pass

            if choice in ("Times New Roman", "Georgia"):
                _FONT_CACHE[choice] = ("Times-Roman", "Times-Bold")
                return _FONT_CACHE[choice]

        fallback = _FONT_CACHE["Inter"]
        _FONT_CACHE[choice] = fallback
        return fallback


def compute_slot_rect_mm(
    slot_idx_0_based: int,
    geom: dict[str, Any],
    offset_x_mm: float = 0.0,
    offset_y_mm: float = 0.0,
) -> tuple[float, float, float, float]:
    col = slot_idx_0_based % geom["cols"]
    row = slot_idx_0_based // geom["cols"]
    # ReportLab berawal dari kiri-bawah; baris ke-0 dihitung turun dari sisi atas lembar.
    x_left_mm = geom["margin_left_mm"] + col * (geom["cell_w_mm"] + geom["gap_x_mm"]) + offset_x_mm
    y_bottom_mm = (
        geom["page_height_mm"]
        - (geom["margin_top_mm"] + (row + 1) * geom["cell_h_mm"] + row * geom["gap_y_mm"])
        + offset_y_mm
    )
    return x_left_mm, y_bottom_mm, geom["cell_w_mm"], geom["cell_h_mm"]


def _truncate_to_width(c: canvas.Canvas, text: str, font_name: str, font_size: float, max_w: float) -> str:
    if c.stringWidth(text, font_name, font_size) <= max_w:
        return text
    ellipsis = "..."
    lo, hi = 0, len(text)
    best = ellipsis
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = text[:mid].rstrip() + ellipsis
        if c.stringWidth(cand, font_name, font_size) <= max_w:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best


def _fit_text_lines(
    c: canvas.Canvas,
    text: str,
    font_name: str,
    base_pt: float,
    min_pt: float,
    max_w_pt: float,
    max_lines: int = 2,
) -> tuple[list[str], float]:
    cleaned = " ".join(str(text or "").split())
    if not cleaned:
        return [], base_pt

    single_floor = max(min_pt, base_pt - 2.0) if " " in cleaned and max_lines >= 2 else min_pt
    size = base_pt
    while size >= single_floor - 1e-6:
        if c.stringWidth(cleaned, font_name, size) <= max_w_pt:
            return [cleaned], round(size, 2)
        size -= 0.5

    if max_lines >= 2 and " " in cleaned:
        words = cleaned.split(" ")
        wrap_start = min(base_pt, base_pt - 0.5)
        size = max(min_pt, wrap_start)
        while size >= min_pt - 1e-6:
            best_pair: tuple[str, str] | None = None
            best_max_w = float("inf")
            for split_idx in range(1, len(words)):
                l1 = " ".join(words[:split_idx])
                l2 = " ".join(words[split_idx:])
                w1 = c.stringWidth(l1, font_name, size)
                w2 = c.stringWidth(l2, font_name, size)
                peak = max(w1, w2)
                if peak <= max_w_pt and peak < best_max_w:
                    best_max_w = peak
                    best_pair = (l1, l2)
            if best_pair is not None:
                return [best_pair[0], best_pair[1]], round(size, 2)
            size -= 0.5

        mid_idx = max(1, len(words) // 2)
        l1 = _truncate_to_width(c, " ".join(words[:mid_idx]), font_name, min_pt, max_w_pt)
        l2 = _truncate_to_width(c, " ".join(words[mid_idx:]), font_name, min_pt, max_w_pt)
        return [l1, l2], min_pt

    return [_truncate_to_width(c, cleaned, font_name, min_pt, max_w_pt)], min_pt


def _draw_cut_guide_grid(
    c: canvas.Canvas,
    geom: dict[str, Any],
    reg_font: str,
    offset_x_mm: float,
    offset_y_mm: float,
) -> None:
    page_w = geom["page_width_mm"] * mm
    page_h = geom["page_height_mm"] * mm

    c.saveState()
    c.setStrokeColorRGB(0.68, 0.71, 0.76)
    c.setLineWidth(0.4)
    c.setFillColorRGB(0.55, 0.59, 0.65)
    c.setFont(reg_font, 5.5)
    c.drawCentredString(page_w / 2.0, page_h - 1.15 * mm, "^ ARAH MASUK KERTAS KE PRINTER ^")

    for slot_idx in range(geom["labels_per_sheet"]):
        x_mm, y_mm, w_mm, h_mm = compute_slot_rect_mm(slot_idx, geom, offset_x_mm, offset_y_mm)
        x_pt, y_pt, w_pt, h_pt = x_mm * mm, y_mm * mm, w_mm * mm, h_mm * mm
        c.roundRect(x_pt, y_pt, w_pt, h_pt, 1.5 * mm, stroke=1, fill=0)
        c.setFont(reg_font, 6.0)
        c.drawString(x_pt + 1.4 * mm, y_pt + h_pt - 2.6 * mm, str(slot_idx + 1))

    c.restoreState()


def _draw_sticker_content(
    c: canvas.Canvas,
    guest: LabelGuest,
    cx_pt: float,
    cy_pt: float,
    geom: dict[str, Any],
    reg_font: str,
    bold_font: str,
    show_di: bool,
    empty_place_default: str,
    uppercase: bool,
    show_yth: bool,
) -> None:
    max_w_pt = (geom["logical_w_mm"] - 2.0 * geom["inner_pad_x_mm"]) * mm
    max_h_pt = (geom["logical_h_mm"] - 2.0 * geom["inner_pad_y_mm"]) * mm

    name_txt = guest.nama.strip()
    place_txt = guest.tempat.strip() or empty_place_default.strip() or "Tempat"
    if uppercase:
        name_txt = name_txt.upper()
        place_txt = place_txt.upper()

    name_lines, name_pt = _fit_text_lines(c, name_txt, bold_font, 10.5, 7.0, max_w_pt, max_lines=2)
    place_lines, place_pt = _fit_text_lines(c, place_txt, reg_font, 9.5, 7.0, max_w_pt, max_lines=2)

    items: list[tuple[str, str, float, float]] = []
    if show_yth:
        items.append(("Kepada Yth.", reg_font, 7.5, 1.4))

    for idx, line in enumerate(name_lines):
        is_last = idx == len(name_lines) - 1
        gap = 1.8 if (is_last and (show_di or place_lines)) else 0.0
        items.append((line, bold_font, name_pt, gap))

    if show_di:
        items.append(("di", reg_font, 8.5, 1.8 if place_lines else 0.0))

    for line in place_lines:
        items.append((line, reg_font, place_pt, 0.0))

    if not items:
        return

    leading_factor = 1.18
    total_h = sum(fs * leading_factor + gap for _, _, fs, gap in items)
    if total_h > max_h_pt and total_h > 0:
        scale_h = max_h_pt / total_h
        leading_factor = max(1.02, leading_factor * scale_h)
        items = [(txt, fn, fs, gap * scale_h) for txt, fn, fs, gap in items]
        total_h = sum(fs * leading_factor + gap for _, _, fs, gap in items)

    c.saveState()
    c.translate(cx_pt, cy_pt)
    # Pada Portrait 137x205 mm, kanvas diputar 90 deg agar teks stiker terbaca mendatar saat ditempel.
    if geom["rotated"]:
        c.rotate(90)

    c.setFillColorRGB(0.0, 0.0, 0.0)
    cursor_top = total_h / 2.0
    for txt, fn, fs, gap in items:
        line_h = fs * leading_factor
        baseline_y = cursor_top - (0.76 * fs) - ((line_h - fs) * 0.35)
        c.setFont(fn, fs)
        c.drawCentredString(0.0, baseline_y, txt)
        cursor_top -= line_h + gap

    c.restoreState()


def generate_labels_pdf(
    guests: list[LabelGuest],
    output_pdf_path: str | Path,
    group_name: str = "Tamu Undangan",
    preset_code: str = DEFAULT_LABEL_PRESET,
    orientation: str = LABEL_ORIENTATION_LANDSCAPE,
    font_name: str = "Inter",
    show_di: bool = True,
    empty_place_default: str = "Tempat",
    uppercase: bool = False,
    show_yth: bool = False,
    start_slot: int = 1,
    offset_x_mm: float = 0.0,
    offset_y_mm: float = 0.0,
    draw_cut_guides: bool = False,
    max_pages: int | None = None,
    progress_callback: Callable[[int, int, str], None] | None = None,
    cancel_event: threading.Event | None = None,
) -> tuple[bool, int, str]:
    abs_target = to_win_abs_path(output_pdf_path)
    Path(abs_target).parent.mkdir(parents=True, exist_ok=True)

    accessible, lock_err = check_file_accessible_for_writing(abs_target)
    if not accessible:
        return False, 0, lock_err

    geom = get_label_geometry(preset_code=preset_code, orientation=orientation)
    reg_font, bold_font = resolve_label_fonts(font_name)

    clamped_slot = max(1, min(geom["labels_per_sheet"], int(start_slot)))
    clamped_ox = max(-10.0, min(10.0, float(offset_x_mm)))
    clamped_oy = max(-10.0, min(10.0, float(offset_y_mm)))

    render_guests = list(guests)
    if not render_guests:
        if not draw_cut_guides:
            return False, 0, "Tidak ada data tamu untuk dicetak."
        render_guests = [LabelGuest(nomor="1", nama="Budi Santoso, S.T.", tempat="")]

    labels_per_sheet = geom["labels_per_sheet"]
    offset_slots = clamped_slot - 1
    total_pages = math.ceil((offset_slots + len(render_guests)) / labels_per_sheet)
    if max_pages is not None and max_pages > 0:
        total_pages = min(total_pages, int(max_pages))

    page_size = (geom["page_width_mm"] * mm, geom["page_height_mm"] * mm)
    tmp_pdf = f"{abs_target}.tmp"

    try:
        c = canvas.Canvas(tmp_pdf, pagesize=page_size)
        c.setAuthor(__author__)
        c.setCreator(f"{__app_name__} v{__version__}")
        c.setTitle(f"Label Undangan - {group_name}")
        c.setSubject(f"Stiker 103 ({geom['page_width_mm']:.0f} x {geom['page_height_mm']:.0f} mm) — {__repository__}")

        rendered_count = 0
        total_to_render = min(len(render_guests), total_pages * labels_per_sheet - offset_slots)

        for page_idx in range(total_pages):
            if cancel_event is not None and cancel_event.is_set():
                safe_delete_file(tmp_pdf)
                return False, 0, "Proses pembuatan label PDF dibatalkan oleh pengguna."

            if draw_cut_guides:
                _draw_cut_guide_grid(c, geom, reg_font, clamped_ox, clamped_oy)

            for slot_in_page in range(labels_per_sheet):
                global_slot = page_idx * labels_per_sheet + slot_in_page
                guest_idx = global_slot - offset_slots
                if guest_idx < 0 or guest_idx >= len(render_guests):
                    continue

                x_mm, y_mm, w_mm, h_mm = compute_slot_rect_mm(slot_in_page, geom, clamped_ox, clamped_oy)
                cx_pt = (x_mm + w_mm / 2.0) * mm
                cy_pt = (y_mm + h_mm / 2.0) * mm

                _draw_sticker_content(
                    c=c,
                    guest=render_guests[guest_idx],
                    cx_pt=cx_pt,
                    cy_pt=cy_pt,
                    geom=geom,
                    reg_font=reg_font,
                    bold_font=bold_font,
                    show_di=show_di,
                    empty_place_default=empty_place_default,
                    uppercase=uppercase,
                    show_yth=show_yth,
                )
                rendered_count += 1

            if progress_callback:
                progress_callback(rendered_count, max(1, total_to_render), group_name)

            c.showPage()

        if cancel_event is not None and cancel_event.is_set():
            safe_delete_file(tmp_pdf)
            return False, 0, "Proses pembuatan label PDF dibatalkan oleh pengguna."

        c.save()
        if not os.path.exists(tmp_pdf) or os.path.getsize(tmp_pdf) == 0:
            return False, 0, "Gagal menyimpan file label PDF."

        shutil.move(tmp_pdf, abs_target)
        return True, total_pages, "Berhasil"
    except Exception as exc:
        safe_delete_file(tmp_pdf)
        return False, 0, f"Gagal membuat label PDF: {exc}"
