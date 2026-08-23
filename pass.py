"""
antigravity_pass.py
===================
Pass generation engine for Kasturba DSEU Pitampura Campus - Freshers' Party 2026
Produces a high-resolution 3.5x7 inch (1050x2100px @300DPI) PNG + PDF pass.

Fields used (matching Google Form):
  Full Name, Branch, Year, Phone Number, Transaction ID, Email, UTR Number

NO QR code - clean modern card layout.
"""

from __future__ import annotations

import hashlib
import io
import os
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from reportlab.lib.pagesizes import A5
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas as rlcanvas

# ---------------------------------------------------------------------------
# Canvas size
# ---------------------------------------------------------------------------
PASS_W_PX = 1050   # 3.5 in @ 300 DPI
# PASS_H_PX is computed dynamically in _draw_pass based on full banner height
DPI = 300

# Colour palette
COL_BG_TOP    = (8,   5,  28)
COL_BG_BOT    = (20,   5,  45)
COL_ACCENT1   = (220,  40, 180)   # neon pink
COL_ACCENT2   = (0,  200, 255)    # electric cyan
COL_GOLD      = (255, 215,   0)
COL_GREEN     = (57,  255,  20)   # neon green
COL_WHITE     = (255, 255, 255)
COL_GRAY      = (160, 160, 185)
COL_PURPLE    = (138,  43, 226)


# ---------------------------------------------------------------------------
# Font helpers
# ---------------------------------------------------------------------------
def _load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont:
    if bold:
        candidates = [
            r"C:\Windows\Fonts\arialbd.ttf",
            r"C:\Windows\Fonts\calibrib.ttf",
            r"C:\Windows\Fonts\segoeuib.ttf",
            r"C:\Windows\Fonts\verdanab.ttf",
        ]
    else:
        candidates = [
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\calibri.ttf",
            r"C:\Windows\Fonts\segoeui.ttf",
            r"C:\Windows\Fonts\verdana.ttf",
        ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


# ---------------------------------------------------------------------------
# Drawing helpers
# ---------------------------------------------------------------------------
def _gradient_rect(draw, xy, col_start, col_end, vertical=True):
    x0, y0, x1, y1 = xy
    steps = (y1 - y0) if vertical else (x1 - x0)
    for i in range(max(steps, 1)):
        t = i / max(steps - 1, 1)
        r = int(col_start[0] + t * (col_end[0] - col_start[0]))
        g = int(col_start[1] + t * (col_end[1] - col_start[1]))
        b = int(col_start[2] + t * (col_end[2] - col_start[2]))
        if vertical:
            draw.line([(x0, y0 + i), (x1, y0 + i)], fill=(r, g, b))
        else:
            draw.line([(x0 + i, y0), (x0 + i, y1)], fill=(r, g, b))


def _centred_x(draw, text, font, canvas_w=PASS_W_PX):
    bbox = draw.textbbox((0, 0), text, font=font)
    return (canvas_w - (bbox[2] - bbox[0])) // 2


def _serial_from_utr(utr: str) -> str:
    digest = hashlib.md5(str(utr).encode()).hexdigest().upper()
    return f"FP26-{digest[:6]}"


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------
def generate_pass(
    full_name: str,
    branch: str,
    year: str,
    phone: str,
    transaction_id: str,
    email: str,
    utr_number: str,
    output_dir: str | Path,
    event_name: str = "Freshers' Party 2026",
    event_subtitle: str = "Freshtastic Fusion",
    event_date: str = "11 September 2026",
    event_time: str = "11:00 AM - 4:00 PM",
    event_venue: str = "Kasturba DSEU Pitampura Campus",
    banner_path: str | Path | None = None,
) -> dict[str, Path]:
    """Generate PNG + PDF pass. Returns dict with 'png' and 'pdf' keys."""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Use UTR or transaction_id as unique filename key
    unique_key = utr_number or transaction_id or full_name
    safe_key = "".join(c if c.isalnum() or c in "-_" else "_" for c in unique_key)
    png_path = output_dir / f"pass_{safe_key}.png"
    pdf_path = output_dir / f"pass_{safe_key}.pdf"

    serial = _serial_from_utr(unique_key)

    img = _draw_pass(
        full_name=full_name,
        branch=branch,
        year=year,
        phone=phone,
        transaction_id=transaction_id,
        utr_number=utr_number,
        serial=serial,
        event_name=event_name,
        event_subtitle=event_subtitle,
        event_date=event_date,
        event_time=event_time,
        event_venue=event_venue,
        banner_path=banner_path,
    )

    img.save(str(png_path), "PNG", dpi=(DPI, DPI))
    _export_pdf(img, pdf_path)
    return {"png": png_path, "pdf": pdf_path, "serial": serial}


# ---------------------------------------------------------------------------
# Internal drawing
# ---------------------------------------------------------------------------
def _draw_pass(
    full_name, branch, year, phone, transaction_id,
    utr_number, serial,
    event_name, event_subtitle, event_date, event_time, event_venue,
    banner_path,
) -> Image.Image:

    # ── Pre-load banner to measure its actual height ─────────────────────────
    banner_img_loaded = None
    bw = PASS_W_PX - 60   # banner display width (30px margin each side)
    banner_h = 0

    if banner_path and Path(banner_path).exists():
        try:
            raw = Image.open(str(banner_path)).convert("RGB")
            # Scale to full width, keep full height (NO cropping)
            scale = bw / raw.width
            banner_h = int(raw.height * scale)
            banner_img_loaded = raw.resize((bw, banner_h), Image.LANCZOS)
        except Exception:
            banner_h = 380   # fallback height
    else:
        banner_h = 380   # fallback drawn banner

    # ── Compute total canvas height dynamically ───────────────────────────────
    MARGIN_TOP  = 30
    N_ROWS      = 6     # info rows
    ROW_H       = 105
    STRIP_TOP   = 16
    DIV_H       = 4
    ADMIT_H     = 54
    CARD_PAD    = 48    # top + bottom padding inside card
    BADGE_H     = 120
    SERIAL_H    = 70
    STRIP_BOT   = 16
    PASS_H_PX   = (MARGIN_TOP + banner_h + 18 + DIV_H + ADMIT_H
                   + CARD_PAD + N_ROWS * ROW_H + BADGE_H + SERIAL_H + STRIP_BOT + 20)

    img = Image.new("RGB", (PASS_W_PX, PASS_H_PX), (8, 5, 28))
    draw = ImageDraw.Draw(img, "RGBA")

    # ── Full background gradient ─────────────────────────────────────────────
    _gradient_rect(draw, (0, 0, PASS_W_PX, PASS_H_PX), (8, 5, 28), (20, 5, 45))

    # ── Star field ───────────────────────────────────────────────────────────
    import random
    rng = random.Random(hash(full_name) % 10000)
    for _ in range(180):
        sx, sy = rng.randint(0, PASS_W_PX), rng.randint(0, PASS_H_PX)
        r = rng.randint(1, 3)
        alpha = rng.randint(60, 180)
        draw.ellipse([(sx - r, sy - r), (sx + r, sy + r)], fill=(255, 255, 255, alpha))

    # ── Top neon strip ───────────────────────────────────────────────────────
    _gradient_rect(draw, (0, 0, PASS_W_PX, STRIP_TOP), COL_ACCENT1, COL_ACCENT2, vertical=False)

    # ── Banner image (FULL — no crop) ────────────────────────────────────────
    banner_y = MARGIN_TOP
    banner_bottom = banner_y + banner_h

    if banner_img_loaded is not None:
        # Rounded-corner mask matching actual banner size
        mask = Image.new("L", (bw, banner_h), 0)
        mask_draw = ImageDraw.Draw(mask)
        mask_draw.rounded_rectangle([0, 0, bw, banner_h], radius=24, fill=255)
        banner_rgba = banner_img_loaded.convert("RGBA")
        banner_rgba.putalpha(mask)
        img.paste(banner_img_loaded, (30, banner_y), banner_rgba)

        # Neon glow border exactly around the full banner
        draw = ImageDraw.Draw(img, "RGBA")
        draw.rounded_rectangle(
            [28, banner_y - 2, 28 + bw + 4, banner_y + banner_h + 2],
            radius=26, outline=COL_ACCENT1, width=3
        )
        draw = ImageDraw.Draw(img, "RGBA")
    else:
        _draw_fallback_banner(draw, 30, banner_y, PASS_W_PX - 30, banner_bottom,
                               event_name, event_subtitle, event_date, event_time, event_venue)

    draw = ImageDraw.Draw(img, "RGBA")

    # ── Divider ──────────────────────────────────────────────────────────────
    div_y = banner_bottom + 18
    _gradient_rect(draw, (30, div_y, PASS_W_PX - 30, div_y + 4),
                   COL_ACCENT1, COL_ACCENT2, vertical=False)

    # ── ADMIT ONE label ───────────────────────────────────────────────────────
    font_admit = _load_font(30, bold=True)
    admit_text = "ADMIT ONE  *  ENTRY PASS"
    ax = _centred_x(draw, admit_text, font_admit)
    draw.text((ax, div_y + 10), admit_text, font=font_admit, fill=COL_GOLD)

    # ── Attendee info card ────────────────────────────────────────────────────
    card_top = div_y + 54
    font_label = _load_font(30, bold=True)
    font_value = _load_font(34, bold=False)
    font_small  = _load_font(24, bold=False)
    font_badge  = _load_font(30, bold=True)
    font_serial = _load_font(22, bold=False)

    rows = [
        ("NAME",           full_name),
        ("BRANCH",         branch),
        ("YEAR",           year),
        ("PHONE",          phone),
        ("TRANSACTION ID", transaction_id),
        ("UTR NUMBER",     utr_number),
    ]

    row_h = 105
    card_bot = card_top + len(rows) * row_h + 30

    draw.rounded_rectangle(
        [30, card_top, PASS_W_PX - 30, card_bot],
        radius=20,
        fill=(16, 12, 48, 215),
        outline=(100, 40, 160),
        width=2,
    )

    ry = card_top + 18
    for label, value in rows:
        # Pink accent bullet
        draw.ellipse([(52, ry + 12), (64, ry + 24)], fill=COL_ACCENT1)
        draw.text((78, ry), label, font=font_label, fill=COL_ACCENT2)
        val_display = (value[:30] + "...") if len(value) > 30 else value
        draw.text((78, ry + 36), val_display, font=font_value, fill=COL_WHITE)
        draw.line([(52, ry + row_h - 8), (PASS_W_PX - 52, ry + row_h - 8)],
                  fill=(50, 30, 80), width=1)
        ry += row_h

    # ── Payment Verified badge ────────────────────────────────────────────────
    badge_y = card_bot + 20
    draw.rounded_rectangle(
        [30, badge_y, PASS_W_PX - 30, badge_y + 100],
        radius=18,
        fill=(10, 40, 15, 240),
        outline=COL_GREEN,
        width=3,
    )
    font_check = _load_font(50, bold=True)
    draw.text((58, badge_y + 10), "OK", font=_load_font(22, bold=True), fill=COL_GREEN)
    draw.rounded_rectangle([52, badge_y + 8, 92, badge_y + 52], radius=8,
                           outline=COL_GREEN, width=2)
    draw.text((110, badge_y + 8),  "PAYMENT VERIFIED", font=font_badge, fill=COL_GREEN)
    draw.text((110, badge_y + 52), f"UTR: {utr_number or 'N/A'}", font=font_small, fill=(180, 255, 180))

    # ── Serial + "Non-Transferable" footer ───────────────────────────────────
    serial_y = badge_y + 118
    draw.text((_centred_x(draw, serial, font_serial), serial_y),
              serial, font=font_serial, fill=COL_GOLD)

    nt_text = "* NON-TRANSFERABLE  *  COLLEGE ID REQUIRED AT ENTRY *"
    draw.text((_centred_x(draw, nt_text, font_serial), serial_y + 32),
              nt_text, font=font_serial, fill=COL_GRAY)

    # ── Bottom neon strip ────────────────────────────────────────────────────
    _gradient_rect(draw, (0, PASS_H_PX - 16, PASS_W_PX, PASS_H_PX),
                   COL_ACCENT2, COL_ACCENT1, vertical=False)

    return img


def _draw_fallback_banner(draw, x0, y0, x1, y1,
                           event_name, event_subtitle, event_date, event_time, event_venue):
    """Render a gradient banner when no image is provided."""
    _gradient_rect(draw, (x0, y0, x1, y1), (30, 10, 60), (12, 5, 40))
    draw.rounded_rectangle([x0, y0, x1, y1], radius=24,
                            outline=(220, 40, 180), width=3)

    font_big   = _load_font(80, bold=True)
    font_med   = _load_font(42, bold=True)
    font_small = _load_font(30, bold=False)

    cw = x1 - x0

    def cx(text, font):
        bbox = draw.textbbox((0, 0), text, font=font)
        return x0 + (cw - (bbox[2] - bbox[0])) // 2

    college = "KASTURBA DSEU PITAMPURA CAMPUS"
    draw.text((cx(college, font_small), y0 + 20), college, font=font_small, fill=(200, 200, 220))

    draw.text((cx(event_name, font_big), y0 + 60), event_name,
              font=font_big, fill=(255, 80, 200))
    draw.text((cx(event_subtitle, font_med), y0 + 170), event_subtitle,
              font=font_med, fill=(0, 220, 255))

    dt = f"{event_date}  |  {event_time}"
    draw.text((cx(dt, font_small), y0 + 245), dt, font=font_small, fill=(255, 215, 0))

    venue_text = event_venue
    draw.text((cx(venue_text, font_small), y0 + 288), venue_text,
              font=font_small, fill=(180, 180, 200))


# ---------------------------------------------------------------------------
# PDF export
# ---------------------------------------------------------------------------
def _export_pdf(img: Image.Image, pdf_path: Path) -> None:
    buf = io.BytesIO()
    img.save(buf, format="PNG", dpi=(DPI, DPI))
    buf.seek(0)
    page_w, page_h = A5
    c = rlcanvas.Canvas(str(pdf_path), pagesize=A5)
    img_ratio = img.width / img.height
    page_ratio = page_w / page_h
    if img_ratio > page_ratio:
        draw_w, draw_h = page_w, page_w / img_ratio
    else:
        draw_h, draw_w = page_h, page_h * img_ratio
    c.drawImage(ImageReader(buf),
                (page_w - draw_w) / 2, (page_h - draw_h) / 2,
                draw_w, draw_h)
    c.showPage()
    c.save()


# ---------------------------------------------------------------------------
# Re-export serial helper so main.py can import it
# ---------------------------------------------------------------------------
def _serial_from_enrollment(utr_or_key: str) -> str:
    return _serial_from_utr(utr_or_key)
