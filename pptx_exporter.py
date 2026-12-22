"""PowerPoint (.pptx) deliverable generator for SybFuture GTM VSA – Inspección de Portafolio."""

from __future__ import annotations

import base64
import datetime as dt
import io
import re
from functools import lru_cache
from pathlib import Path
from typing import Any

import qrcode
from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "static" / "sybven-logo.png"
PPT_IMG_DIR = BASE_DIR / "PPT_IMG"

END_FIXED_SLIDES = ("7.jpg", "8.jpg")
PORTADA_BG_IMAGE = "1.jpg"
PURPOSE_BG_IMAGE = "2.jpg"
CORPORATE_BG_IMAGE = "3.jpg"
AGENDA_BG_IMAGE = "4.jpg"
INTERNAL_BG_IMAGE = "5.jpg"
SURVEY_BG_IMAGE = "6.jpg"

# Widescreen 16:9 dimensions
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# Sybven corporate palette
SYBVEN_BLUE = RGBColor(0x05, 0x54, 0x9D)
SYBVEN_DARK_BLUE = RGBColor(0x04, 0x41, 0x7A)
SYBVEN_SKY = RGBColor(0x66, 0xCC, 0xFF)
SYBVEN_AMETHYST = RGBColor(0x66, 0x00, 0x99)
SYBVEN_FUCHSIA = RGBColor(0xFF, 0x33, 0x99)
SYBVEN_TEAL = RGBColor(0x0E, 0x74, 0x90)
SYBVEN_ECLIPSE = RGBColor(0x37, 0x3A, 0x36)
TEXT_MUTED = RGBColor(0x5F, 0x68, 0x73)
BG_LIGHT = RGBColor(0xF3, 0xF6, 0xFA)
BG_HEADER_ALT = RGBColor(0xEB, 0xF3, 0xFB)
BORDER_LIGHT = RGBColor(0xDD, 0xE4, 0xED)
GREEN = RGBColor(0x0E, 0x9F, 0x6E)
GREEN_BG = RGBColor(0xD9, 0xFB, 0xF2)
AMBER = RGBColor(0xB4, 0x53, 0x09)
AMBER_BG = RGBColor(0xFE, 0xF9, 0xC3)
RED = RGBColor(0xC8, 0x1E, 0x6E)
RED_BG = RGBColor(0xFF, 0xE4, 0xF1)
ROW_ALT = RGBColor(0xF8, 0xFA, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_TITLE = "Arial Black"
FONT_BODY = "Arial"
FONT_FAMILY = FONT_BODY


def _decode_data_url(data_url: str) -> bytes:
    """Decode a base64 PNG data URL into raw image bytes."""
    if not data_url:
        raise ValueError("Imagen vacía en la solicitud de exportación.")
    if "," in data_url:
        _, b64_part = data_url.split(",", 1)
    else:
        b64_part = data_url
    return base64.b64decode(b64_part)


def _set_slide_bg(slide: Any, color: RGBColor) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_bg_image(slide: Any, img_name: str, fallback_color: RGBColor = BG_LIGHT) -> None:
    """Place a full-bleed 16:9 template image at the bottom layer of a slide."""
    img_path = PPT_IMG_DIR / img_name
    if img_path.exists():
        slide.shapes.add_picture(str(img_path), 0, 0, width=SLIDE_W, height=SLIDE_H)
    else:
        _set_slide_bg(slide, fallback_color)


def _add_rect(
    slide: Any,
    left: int,
    top: int,
    width: int,
    height: int,
    *,
    fill_color: RGBColor | None = None,
    line_color: RGBColor | None = None,
    line_width_pt: float = 1.0,
    rounded: bool = False,
) -> Any:
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if rounded:
        shape.adjustments[0] = 0.03
    if fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color is not None:
        shape.line.color.rgb = line_color
        shape.line.width = Pt(line_width_pt)
    else:
        shape.line.fill.background()
    return shape


def _add_textbox(
    slide: Any,
    left: int,
    top: int,
    width: int,
    height: int,
    text: str,
    *,
    font_size: float = 12,
    bold: bool = False,
    color: RGBColor = SYBVEN_ECLIPSE,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    font_name: str = FONT_BODY,
) -> Any:
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color
    return tb


def _add_logo(slide: Any, left: int, top: int, max_height: int) -> None:
    if not LOGO_PATH.exists():
        return
    with Image.open(LOGO_PATH) as img:
        w_px, h_px = img.size
    if h_px <= 0:
        return
    width = int(max_height * (w_px / h_px))
    slide.shapes.add_picture(str(LOGO_PATH), left, top, width=width, height=max_height)


def _add_picture_fitted(
    slide: Any,
    img_bytes: bytes,
    box_left: int,
    box_top: int,
    box_width: int,
    box_height: int,
) -> None:
    """Place a PNG inside the given bounding box preserving exact aspect ratio."""
    with Image.open(io.BytesIO(img_bytes)) as img:
        w_px, h_px = img.size
    if w_px <= 0 or h_px <= 0:
        return

    scale = min(box_width / w_px, box_height / h_px)
    target_w = int(w_px * scale)
    target_h = int(h_px * scale)
    offset_x = box_left + (box_width - target_w) // 2
    offset_y = box_top + (box_height - target_h) // 2

    slide.shapes.add_picture(
        io.BytesIO(img_bytes),
        offset_x,
        offset_y,
        width=target_w,
        height=target_h,
    )


PORTAFOLIO_SHORT_LABELS: dict[str, str] = {
    "clients": "Clients Projects",
    "sap": "SAP Projects",
    "staffing": "Staffing Services",
    "inhouse": "HH In-house Projects",
    "cell": "Cell Initiatives",
}
ALL_PORTAFOLIO_KEYS = tuple(PORTAFOLIO_SHORT_LABELS.keys())


def _parse_portafolio_keys(portafolio: str | list[str] | tuple[str, ...] | None) -> list[str] | None:
    """Return None for all portfolios, [] for none, or an ordered list of selected keys."""
    if portafolio is None:
        return None
    if isinstance(portafolio, str):
        raw = portafolio.strip()
        if not raw or raw == "__ALL__":
            return None
        if raw == "__NONE__":
            return []
        items = [part.strip() for part in raw.split(",") if part.strip()]
    else:
        items = [
            part.strip()
            for entry in portafolio
            for part in str(entry or "").split(",")
            if part.strip()
        ]
    deduped = list(dict.fromkeys(items))
    if "__ALL__" in deduped:
        return None
    deduped = [k for k in deduped if k != "__NONE__"]
    if not deduped:
        return []
    if len(deduped) == len(ALL_PORTAFOLIO_KEYS) and set(deduped) == set(ALL_PORTAFOLIO_KEYS):
        return None
    return deduped


def _format_portfolio_cover_name(portafolio: str | list[str]) -> str:
    keys = _parse_portafolio_keys(portafolio)
    if keys is None:
        return "Portafolio Completo"
    if not keys:
        return "Sin Portafolio"
    if len(keys) == 1:
        label = PORTAFOLIO_SHORT_LABELS.get(keys[0], keys[0])
        return f"Portafolio {label}"
    names = [PORTAFOLIO_SHORT_LABELS.get(k, k) for k in keys]
    return " + ".join(names)


def _format_purpose_portfolio_phrase(portafolio: str | list[str]) -> str:
    """Format the portfolio phrase for Slide 2 without duplicating 'Portafolio'."""
    cover_name = _format_portfolio_cover_name(portafolio)
    if cover_name == "Sin Portafolio":
        return "Portafolio"
    if cover_name.startswith("Portafolio "):
        return cover_name
    return f"Portafolio {cover_name}"


def _format_portfolio_list_label(portafolio: str | list[str]) -> str:
    keys = _parse_portafolio_keys(portafolio)
    if keys is None:
        return ", ".join(PORTAFOLIO_SHORT_LABELS.values())
    if not keys:
        return "Ninguno"
    return ", ".join(PORTAFOLIO_SHORT_LABELS.get(k, k) for k in keys)


def _format_estado_label(estado: str | list[str]) -> str:
    if isinstance(estado, (list, tuple)):
        return ", ".join(str(e) for e in estado if e) or "Ninguno"
    if estado == "__ALL__":
        return "Todos"
    if estado == "__NONE__":
        return "Ninguno"
    return str(estado)


def _format_tipo_label(tipo_trabajo: str) -> str:
    tipo_map = {
        "__DEFAULT__": "Todos",
        "__ALL__": "Todos",
        "Proyecto": "Proyecto",
        "Servicio": "Servicio",
    }
    return tipo_map.get(tipo_trabajo, str(tipo_trabajo))


def _format_estado_footer_label(estado: str | list[str]) -> str:
    if isinstance(estado, (list, tuple)):
        cleaned = [str(e).strip() for e in estado if str(e).strip()]
        if not cleaned:
            return "Sin estado"
        if "__ALL__" in cleaned:
            return "Todos los estados"
        cleaned = [e for e in cleaned if e != "__NONE__"]
        return ", ".join(cleaned) if cleaned else "Sin estado"
    raw = str(estado or "").strip()
    if not raw or raw == "__ALL__":
        return "Todos los estados"
    if raw == "__NONE__":
        return "Sin estado"
    return raw


def _format_source_footer(portafolio: str | list[str], estado: str | list[str]) -> str:
    """Format bottom-left source footer as 'Fuente: <Portafolio> - <Estado>'."""
    port_label = _format_portfolio_cover_name(portafolio)
    estado_label = _format_estado_footer_label(estado)
    return f"Fuente: {port_label} - {estado_label}"


_PORTFOLIO_PREFIX_RE = re.compile(
    r"\b0[1-5]\s+(Clients Projects|SAP Projects|Staffing Services|HH In-house Projects|Cell Initiatives)\b"
)
_TABLE_PART_RE = re.compile(r"\s*(\(Parte\s+\d+/\d+\))\s*$")


def _sanitize_internal_slide_title(title: str) -> str:
    """Remove portfolio numeric prefixes and parentheses from slide titles, keeping '(Parte X/Y)'."""
    raw = str(title or "").strip()
    part_suffix = ""
    part_match = _TABLE_PART_RE.search(raw)
    if part_match:
        part_suffix = f" {part_match.group(1)}"
        raw = raw[: part_match.start()].strip()
    raw = re.sub(r"\s*\([^)]*\)", "", raw)
    raw = _PORTFOLIO_PREFIX_RE.sub(r"\1", raw)
    raw = re.sub(r"\s{2,}", " ", raw).strip()
    return f"{raw}{part_suffix}".strip()


def _format_cover_date_dmy(label: str) -> str:
    """Extract YYYY-MM-DD from a period label and format it as DD/MM/YYYY."""
    raw = str(label or "").strip()
    match = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", raw)
    if match:
        year, month, day = match.groups()
        return f"{day}/{month}/{year}"
    return raw


def _format_cover_dates(prev_label: str, curr_label: str) -> str:
    """Format cover slide dates as 'Desde DD/MM/YYYY Hasta DD/MM/YYYY' without 'Fuente:'."""
    curr_fmt = _format_cover_date_dmy(curr_label)
    if prev_label and prev_label != "Sin anterior":
        prev_fmt = _format_cover_date_dmy(prev_label)
        return f"Desde {prev_fmt} Hasta {curr_fmt}"
    return f"Corte {curr_fmt}"


def _format_filter_summary(
    estado: str | list[str],
    tipo_trabajo: str,
    mode: str,
    portafolio: str | list[str] = "__ALL__",
) -> str:
    keys = _parse_portafolio_keys(portafolio)
    port_label = "Todos" if keys is None else _format_portfolio_list_label(portafolio)
    est_label = _format_estado_label(estado)
    tipo_map = {
        "__DEFAULT__": "Todos",
        "__ALL__": "Todos",
        "Proyecto": "Solo proyectos",
        "Servicio": "Solo servicios",
    }
    tipo_label = tipo_map.get(tipo_trabajo, str(tipo_trabajo))
    mode_map = {
        "personalizada": "Personalizada",
        "semanal": "Semanal",
        "quincenal": "Quincenal",
        "mensual": "Mensual",
        "bimestral": "Bimestral",
        "trimestral": "Trimestral",
        "cuatrimestral": "Cuatrimestral",
        "semestral": "Semestral",
        "anual": "Anual",
    }
    return f"Visor: {port_label} · {mode_map.get(mode, mode)} · Estado: {est_label} · Tipo: {tipo_label}"


def _add_fixed_image_slide(prs: Presentation, img_name: str) -> None:
    """Append a slide containing only a full-bleed fixed template image."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, img_name, fallback_color=WHITE)


def _add_title_cover_slide(
    prs: Presentation,
    *,
    portafolio: str | list[str],
    prev_label: str,
    curr_label: str,
) -> None:
    """Render Slide 1 over 1.jpg with left-aligned title, portfolio name (36pt), and Desde/Hasta dates."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, PORTADA_BG_IMAGE, fallback_color=SYBVEN_DARK_BLUE)

    left_x = Inches(0.75)

    _add_textbox(
        slide,
        left_x,
        Inches(2.05),
        Inches(7.50),
        Inches(0.38),
        "Inspección de Portafolios",
        font_size=14,
        bold=False,
        color=WHITE,
        align=PP_ALIGN.LEFT,
        font_name=FONT_TITLE,
    )

    port_title = _format_portfolio_cover_name(portafolio)
    _add_textbox(
        slide,
        left_x,
        Inches(2.44),
        Inches(9.50),
        Inches(1.50),
        port_title,
        font_size=36,
        bold=False,
        color=WHITE,
        align=PP_ALIGN.LEFT,
        font_name=FONT_TITLE,
    )

    _add_textbox(
        slide,
        left_x,
        Inches(5.05),
        Inches(7.50),
        Inches(0.45),
        _format_cover_dates(prev_label, curr_label),
        font_size=13,
        bold=True,
        color=WHITE,
        align=PP_ALIGN.LEFT,
        font_name=FONT_BODY,
    )


PURPOSE_BULLETS: tuple[str, ...] = (
    "Entregar valor al negocio de forma continua y oportuna, mitigando acciones como silos operacionales.",
    "Actuar como un único equipo estratégico para tomar decisiones informadas con base a la salud de los servicios, programas y proyectos; teniendo en consideración que, gestionamos servicios como proyectos.",
    "Concientizar dónde estamos colocando nuestro capital intelectual y recursos materiales clave.",
    "Optimizar el flujo y liberar la capacidad de los servicios que no nos acercan a nuestros objetivos estratégicos, ni nos generan la rentabilidad planificada.",
    "Tomar decisiones audaces de re-priorización y re-alineación para mantener enfoque en la satisfacción de nuestra base de clientes instalada.",
)


def _apply_bullet_style(paragraph: Any, indent_inches: float = 0.24) -> None:
    """Apply a clean PowerPoint bullet character and hanging indent to a paragraph."""
    pPr = paragraph._p.get_or_add_pPr()
    indent_emu = int(Inches(indent_inches))
    pPr.set("marL", str(indent_emu))
    pPr.set("indent", str(-indent_emu))
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        existing = pPr.find(qn(tag))
        if existing is not None:
            pPr.remove(existing)
    bu_char = etree.SubElement(pPr, qn("a:buChar"))
    bu_char.set("char", "•")


def _add_purpose_slide(prs: Presentation, *, portafolio: str | list[str]) -> None:
    """Render Slide 2 over 2.jpg with '¿Para qué?' (Arial Black 28) and dynamic portfolio copy (Arial 14)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, PURPOSE_BG_IMAGE, fallback_color=SYBVEN_DARK_BLUE)

    left_x = Inches(0.45)
    col_w = Inches(5.15)

    _add_textbox(
        slide,
        left_x,
        Inches(0.38),
        col_w,
        Inches(0.55),
        "¿Para qué?",
        font_size=28,
        bold=False,
        color=WHITE,
        align=PP_ALIGN.LEFT,
        font_name=FONT_TITLE,
    )

    body_box = slide.shapes.add_textbox(left_x, Inches(1.02), col_w, Inches(5.55))
    tf = body_box.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0

    port_phrase = _format_purpose_portfolio_phrase(portafolio)
    intro_p = tf.paragraphs[0]
    intro_p.alignment = PP_ALIGN.LEFT
    intro_p.line_spacing = 1.15
    intro_p.space_after = Pt(10)
    intro_run = intro_p.add_run()
    intro_run.text = f"Fortalecer nuestra visión de dueño en el {port_phrase}, mientras aseguramos:"
    intro_run.font.name = FONT_BODY
    intro_run.font.size = Pt(14)
    intro_run.font.bold = False
    intro_run.font.color.rgb = WHITE

    for idx, item in enumerate(PURPOSE_BULLETS):
        p = tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = 1.15
        p.space_after = Pt(0 if idx == len(PURPOSE_BULLETS) - 1 else 8)
        _apply_bullet_style(p)
        run = p.add_run()
        run.text = item
        run.font.name = FONT_BODY
        run.font.size = Pt(14)
        run.font.bold = False
        run.font.color.rgb = WHITE


def _add_corporate_slide(prs: Presentation) -> None:
    """Render Slide 3 over 3.jpg with centered Arial 21 text above Corporate Services Evolution."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, CORPORATE_BG_IMAGE, fallback_color=SYBVEN_DARK_BLUE)

    _add_textbox(
        slide,
        Inches(1.333),
        Inches(0.98),
        Inches(10.667),
        Inches(0.95),
        "Hacemos equipo, afrontamos los retos de nuestra organización,\n"
        "juntos construimos su éxito y el nuestro propio",
        font_size=21,
        bold=True,
        color=WHITE,
        align=PP_ALIGN.CENTER,
        font_name=FONT_BODY,
    )


AGENDA_TEXT_COLOR = RGBColor(0x24, 0x26, 0x27)


def _add_agenda_slide(prs: Presentation, *, portafolio: str | list[str]) -> None:
    """Render Slide 4 over 4.jpg with 'Agenda' title and 4 icon-aligned labels (Arial 14 bold)."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, AGENDA_BG_IMAGE, fallback_color=BG_LIGHT)

    _add_textbox(
        slide,
        Inches(5.085),
        Inches(0.54),
        Inches(4.00),
        Inches(0.65),
        "Agenda",
        font_size=36,
        bold=False,
        color=SYBVEN_BLUE,
        align=PP_ALIGN.CENTER,
        font_name=FONT_TITLE,
    )

    agenda_items: tuple[tuple[float, float, str], ...] = (
        (2.719, 2.50, f"Métricas actuales\n{_format_purpose_portfolio_phrase(portafolio)}"),
        (5.236, 2.40, "Exposición de Briefings"),
        (7.746, 2.20, "Preguntas y\nRespuestas"),
        (10.236, 2.20, "Próximos Pasos"),
    )
    for center_x, col_w, label in agenda_items:
        _add_textbox(
            slide,
            Inches(center_x - col_w / 2),
            Inches(3.26),
            Inches(col_w),
            Inches(0.95),
            label,
            font_size=14,
            bold=True,
            color=AGENDA_TEXT_COLOR,
            align=PP_ALIGN.CENTER,
            font_name=FONT_BODY,
        )


@lru_cache(maxsize=1)
def _get_arial_black_17_font() -> Any:
    """Load Arial Black at 170pt (10x scale) for accurate single-line width measurement."""
    for candidate in (
        r"C:\Windows\Fonts\ariblk.ttf",
        "/usr/share/fonts/truetype/msttcorefonts/ariblk.ttf",
    ):
        if Path(candidate).exists():
            try:
                return ImageFont.truetype(candidate, 170)
            except OSError:
                pass
    return None


def _title_wraps_two_lines(title: str, max_width_in: float = 12.25) -> bool:
    """Return True only when an Arial Black 17pt title genuinely wraps onto two lines."""
    font = _get_arial_black_17_font()
    if font is not None:
        return float(font.getlength(title)) > max_width_in * 720.0
    return len(title) > 96


def _add_internal_chrome(
    slide: Any,
    *,
    title: str,
    subtitle: str,
    source_footer: str,
) -> None:
    """Render 5.jpg background with unified Arial Black 17 title + Arial subtitle header and source footer."""
    _add_bg_image(slide, INTERNAL_BG_IMAGE, fallback_color=BG_LIGHT)

    clean_title = _sanitize_internal_slide_title(title)
    is_two_line_title = _title_wraps_two_lines(clean_title)
    header_tb = slide.shapes.add_textbox(
        Inches(0.50),
        Inches(0.22 if is_two_line_title else 0.34),
        Inches(12.33),
        Inches(0.92 if is_two_line_title else 0.78),
    )
    tf = header_tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    p_title = tf.paragraphs[0]
    p_title.alignment = PP_ALIGN.LEFT
    p_title.space_after = Pt(4 if subtitle else 0)
    r_title = p_title.add_run()
    r_title.text = clean_title
    r_title.font.name = FONT_TITLE
    r_title.font.size = Pt(17)
    r_title.font.bold = False
    r_title.font.color.rgb = SYBVEN_BLUE

    if subtitle:
        p_sub = tf.add_paragraph()
        p_sub.alignment = PP_ALIGN.LEFT
        p_sub.space_before = Pt(0)
        p_sub.space_after = Pt(0)
        r_sub = p_sub.add_run()
        r_sub.text = subtitle
        r_sub.font.name = FONT_BODY
        r_sub.font.size = Pt(10)
        r_sub.font.bold = False
        r_sub.font.color.rgb = TEXT_MUTED

    _add_textbox(
        slide,
        Inches(0.50),
        Inches(6.80),
        Inches(10.20),
        Inches(0.32),
        source_footer,
        font_size=9,
        color=TEXT_MUTED,
        font_name=FONT_BODY,
    )


def _add_kpi_cover_slide(
    prs: Presentation,
    *,
    prev_label: str,
    curr_label: str,
    portafolio: str | list[str],
    estado: str | list[str],
    tipo_trabajo: str,
    kpis: dict[str, Any],
    generated_at: str,
    source_footer: str,
) -> None:
    """Render the KPI inspection summary slide over the 5.jpg corporate background."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, INTERNAL_BG_IMAGE, fallback_color=BG_LIGHT)

    _add_textbox(
        slide,
        Inches(0.85),
        Inches(0.45),
        Inches(11.8),
        Inches(0.95),
        "SybFuture GTM VSA – Inspección de Portafolio",
        font_size=26,
        bold=False,
        color=SYBVEN_BLUE,
        font_name=FONT_TITLE,
    )

    # Comparison metadata pill card
    _add_rect(
        slide,
        Inches(0.85),
        Inches(1.70),
        Inches(11.6),
        Inches(0.96),
        fill_color=ROW_ALT,
        line_color=BORDER_LIGHT,
        rounded=True,
    )
    comp_text = (
        f"Comparativa: {prev_label}  vs  {curr_label}"
        if prev_label and prev_label != "Sin anterior"
        else f"Corte analizado: {curr_label}"
    )
    _add_textbox(
        slide,
        Inches(1.08),
        Inches(1.78),
        Inches(11.1),
        Inches(0.32),
        comp_text,
        font_size=13,
        bold=True,
        color=SYBVEN_DARK_BLUE,
        font_name=FONT_BODY,
    )
    meta_line = (
        f"Portafolio: {_format_portfolio_list_label(portafolio)}"
        f" · Estado: {_format_estado_label(estado)}"
        f" · Tipo de Trabajo: {_format_tipo_label(tipo_trabajo)}"
        f" · Generado el {generated_at}"
    )
    _add_textbox(
        slide,
        Inches(1.08),
        Inches(2.12),
        Inches(11.1),
        Inches(0.46),
        meta_line,
        font_size=9.5,
        color=TEXT_MUTED,
        font_name=FONT_BODY,
    )

    # 4 KPI Cards
    clientes_delta = int(kpis.get("clientes_delta", 0) or 0)
    spp_delta = int(kpis.get("spp_delta", 0) or 0)
    spp_proy = int(kpis.get("spp_proyectos", 0) or 0)
    spp_serv = int(kpis.get("spp_servicios", 0) or 0)
    spp_proy_pct = kpis.get("spp_proyectos_pct", 0)
    spp_serv_pct = kpis.get("spp_servicios_pct", 0)
    cumplimiento_pct = float(kpis.get("cumplimiento_pct", 0) or 0)
    meta_cumplida = cumplimiento_pct >= 75.0

    def _fmt_pct(val: Any) -> str:
        num = float(val or 0)
        return str(int(num)) if num.is_integer() else f"{num:.1f}"

    spp_split_txt = f"P. {spp_proy} ({_fmt_pct(spp_proy_pct)}%) / S. {spp_serv} ({_fmt_pct(spp_serv_pct)}%)"

    def fmt_delta(val: int) -> str:
        return f"+{val}" if val > 0 else str(val)

    kpi_items = [
        (
            "Clientes Activos",
            str(kpis.get("clientes_activos", 0)),
            f"Δ {fmt_delta(clientes_delta)} vs periodo anterior" if prev_label != "Sin anterior" else "Periodo actual",
            SYBVEN_BLUE,
            TEXT_MUTED,
            False,
        ),
        (
            "Proyectos y Servicios (SPP)",
            str(kpis.get("spp_activos", 0)),
            f"Δ {fmt_delta(spp_delta)} · {spp_split_txt}" if prev_label != "Sin anterior" else f"Recuento {spp_split_txt}",
            SYBVEN_SKY,
            TEXT_MUTED,
            False,
        ),
        (
            "Países con Presencia",
            str(kpis.get("paises", 0)),
            "Áreas geográficas activas",
            SYBVEN_AMETHYST,
            TEXT_MUTED,
            False,
        ),
        (
            "En Cumplimiento",
            f"{kpis.get('cumplimiento_pct', 0)}%",
            "Meta 75%",
            SYBVEN_TEAL,
            GREEN if meta_cumplida else RED,
            True,
        ),
    ]

    card_w = Inches(2.72)
    card_h = Inches(1.85)
    gap = Inches(0.24)
    start_x = Inches(0.85)
    top_y = Inches(2.95)

    for idx, (label, value, sub, accent, sub_color, sub_bold) in enumerate(kpi_items):
        cx = start_x + idx * (card_w + gap)
        _add_rect(
            slide,
            cx,
            top_y,
            card_w,
            card_h,
            fill_color=WHITE,
            line_color=BORDER_LIGHT,
            rounded=True,
        )
        _add_rect(slide, cx, top_y, card_w, Inches(0.08), fill_color=accent)
        _add_textbox(
            slide,
            cx + Inches(0.16),
            top_y + Inches(0.20),
            card_w - Inches(0.32),
            Inches(0.34),
            label,
            font_size=10.5,
            bold=True,
            color=TEXT_MUTED,
            font_name=FONT_BODY,
        )
        _add_textbox(
            slide,
            cx + Inches(0.16),
            top_y + Inches(0.58),
            card_w - Inches(0.32),
            Inches(0.72),
            value,
            font_size=30,
            bold=True,
            color=SYBVEN_ECLIPSE,
            font_name=FONT_BODY,
        )
        _add_textbox(
            slide,
            cx + Inches(0.16),
            top_y + Inches(1.34),
            card_w - Inches(0.32),
            Inches(0.42),
            sub,
            font_size=9.0,
            bold=sub_bold,
            color=sub_color,
            font_name=FONT_BODY,
        )

    _add_textbox(
        slide,
        Inches(0.85),
        Inches(6.80),
        Inches(9.50),
        Inches(0.32),
        source_footer,
        font_size=9.0,
        color=TEXT_MUTED,
        font_name=FONT_BODY,
    )


def _add_chart_slide(
    prs: Presentation,
    *,
    slide_spec: dict[str, Any],
    source_footer: str,
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_internal_chrome(
        slide,
        title=slide_spec.get("chart_title") or slide_spec.get("title", "Vista GTM"),
        subtitle=slide_spec.get("subtitle", ""),
        source_footer=source_footer,
    )

    images = slide_spec.get("images") or []
    layout = slide_spec.get("layout", "single")

    body_left = Inches(0.50)
    body_top = Inches(1.16)
    body_w = Inches(12.33)
    body_h = Inches(5.38)

    if layout == "estado_general" and len(images) >= 3:
        # Left card: two fulfillment pies stacked or side-by-side; Right card: estados_inversion
        gap = Inches(0.22)
        left_w = Inches(6.10)
        right_w = body_w - left_w - gap
        right_x = body_left + left_w + gap

        _add_rect(
            slide, body_left, body_top, left_w, body_h,
            fill_color=WHITE, line_color=BORDER_LIGHT, rounded=True,
        )
        _add_rect(
            slide, right_x, body_top, right_w, body_h,
            fill_color=WHITE, line_color=BORDER_LIGHT, rounded=True,
        )

        # Left sub-captions & 2 pies side-by-side inside left card
        pie_gap = Inches(0.10)
        pie_w = (left_w - Inches(0.30) - pie_gap) // 2
        pie_h = body_h - Inches(0.64)
        for idx in range(2):
            img_info = images[idx]
            px = body_left + Inches(0.15) + idx * (pie_w + pie_gap)
            cap = img_info.get("caption", "")
            if cap:
                _add_textbox(
                    slide, px, body_top + Inches(0.12), pie_w, Inches(0.30),
                    cap, font_size=10.5, bold=True, color=SYBVEN_ECLIPSE, align=PP_ALIGN.CENTER,
                )
            _add_picture_fitted(
                slide,
                _decode_data_url(img_info["data_url"]),
                px,
                body_top + Inches(0.46),
                pie_w,
                pie_h,
            )

        # Right card: 3rd image
        img3 = images[2]
        if img3.get("caption"):
            _add_textbox(
                slide, right_x + Inches(0.16), body_top + Inches(0.12), right_w - Inches(0.32), Inches(0.30),
                img3["caption"], font_size=11, bold=True, color=SYBVEN_ECLIPSE,
            )
        _add_picture_fitted(
            slide,
            _decode_data_url(img3["data_url"]),
            right_x + Inches(0.14),
            body_top + Inches(0.46),
            right_w - Inches(0.28),
            body_h - Inches(0.60),
        )
        return

    if (layout == "grid_2x2" or len(images) == 4) and len(images) >= 3:
        col_gap = Inches(0.20)
        row_gap = Inches(0.16)
        slot_w = (body_w - col_gap) // 2
        slot_h = (body_h - row_gap) // 2
        for idx, img_info in enumerate(images[:4]):
            row_idx = idx // 2
            col_idx = idx % 2
            sx = body_left + col_idx * (slot_w + col_gap)
            sy = body_top + row_idx * (slot_h + row_gap)
            _add_rect(
                slide, sx, sy, slot_w, slot_h,
                fill_color=WHITE, line_color=BORDER_LIGHT, rounded=True,
            )
            cap = img_info.get("caption", "")
            top_pad = Inches(0.36) if cap else Inches(0.12)
            if cap:
                _add_textbox(
                    slide, sx + Inches(0.14), sy + Inches(0.08), slot_w - Inches(0.28), Inches(0.26),
                    cap, font_size=10.0, bold=True, color=SYBVEN_ECLIPSE,
                )
            _add_picture_fitted(
                slide,
                _decode_data_url(img_info["data_url"]),
                sx + Inches(0.12),
                sy + top_pad,
                slot_w - Inches(0.24),
                slot_h - top_pad - Inches(0.10),
            )
        return

    if len(images) == 2:
        gap = Inches(0.22)
        slot_w = (body_w - gap) // 2
        for idx, img_info in enumerate(images):
            sx = body_left + idx * (slot_w + gap)
            _add_rect(
                slide, sx, body_top, slot_w, body_h,
                fill_color=WHITE, line_color=BORDER_LIGHT, rounded=True,
            )
            cap = img_info.get("caption", "")
            top_pad = Inches(0.46) if cap else Inches(0.16)
            if cap:
                _add_textbox(
                    slide, sx + Inches(0.16), body_top + Inches(0.12), slot_w - Inches(0.32), Inches(0.30),
                    cap, font_size=11, bold=True, color=SYBVEN_ECLIPSE,
                )
            _add_picture_fitted(
                slide,
                _decode_data_url(img_info["data_url"]),
                sx + Inches(0.14),
                body_top + top_pad,
                slot_w - Inches(0.28),
                body_h - top_pad - Inches(0.14),
            )
        return

    if len(images) >= 1:
        img_info = images[0]
        _add_rect(
            slide, body_left, body_top, body_w, body_h,
            fill_color=WHITE, line_color=BORDER_LIGHT, rounded=True,
        )
        cap = img_info.get("caption", "")
        top_pad = Inches(0.44) if cap else Inches(0.14)
        if cap:
            _add_textbox(
                slide, body_left + Inches(0.18), body_top + Inches(0.10), body_w - Inches(0.36), Inches(0.30),
                cap, font_size=11, bold=True, color=SYBVEN_ECLIPSE,
            )
        _add_picture_fitted(
            slide,
            _decode_data_url(img_info["data_url"]),
            body_left + Inches(0.16),
            body_top + top_pad,
            body_w - Inches(0.32),
            body_h - top_pad - Inches(0.14),
        )


def _resolve_col_widths(tbl_info: dict[str, Any], n_cols: int, tbl_w: int) -> list[int]:
    """Compute PowerPoint column widths in EMU."""
    pcts = tbl_info.get("col_widths_pct")
    if isinstance(pcts, list) and len(pcts) == n_cols and sum(pcts) > 0:
        total = float(sum(pcts))
        widths = [int(tbl_w * (float(p) / total)) for p in pcts]
        widths[-1] += tbl_w - sum(widths)
        return widths
    if n_cols > 1:
        label_w = int(tbl_w * 0.40)
        other_w = (tbl_w - label_w) // (n_cols - 1)
        widths = [label_w] + [other_w] * (n_cols - 1)
        widths[-1] += tbl_w - sum(widths)
        return widths
    return [tbl_w]


def _paginate_table_rows(tbl_info: dict[str, Any]) -> list[list[list[str]]]:
    """Split table rows into slide-sized chunks based on estimated wrapped line heights."""
    headers = tbl_info.get("headers") or []
    all_rows = tbl_info.get("rows") or []
    if not all_rows:
        return [[]]

    is_detail = tbl_info.get("kind") in ("estado_general_detail", "esfuerzo_detail")
    n_cols = len(headers)
    col_widths_emu = _resolve_col_widths(tbl_info, n_cols, Inches(12.33))
    chars_per_inch = 12.2 if is_detail else 11.0
    col_char_caps = [
        max(6, int((w / Inches(1)) * chars_per_inch))
        for w in col_widths_emu
    ]

    max_rows = 13
    max_body_pt = 345.0 if is_detail else 355.0
    chunks: list[list[list[str]]] = []
    current_chunk: list[list[str]] = []
    current_pt = 0.0

    for row_vals in all_rows:
        max_lines = 1
        for c_idx in range(n_cols):
            txt = str(row_vals[c_idx]) if c_idx < len(row_vals) else ""
            cap = col_char_caps[c_idx]
            lines = max(1, (len(txt) + cap - 1) // cap)
            if lines > max_lines:
                max_lines = lines
        row_pt = 7.0 + max_lines * (11.0 if is_detail else 12.0)

        if current_chunk and (len(current_chunk) >= max_rows or current_pt + row_pt > max_body_pt):
            chunks.append(current_chunk)
            current_chunk = []
            current_pt = 0.0

        current_chunk.append(row_vals)
        current_pt += row_pt

    if current_chunk:
        chunks.append(current_chunk)
    return chunks


def _add_table_slides_for_tables(
    prs: Presentation,
    *,
    tables: list[dict[str, Any]],
    view_title: str,
    source_footer: str,
) -> None:
    """Render one or more clean native PPTX table slides from structured table specs."""
    for tbl_info in tables:
        headers = tbl_info.get("headers") or []
        footer_row = tbl_info.get("footer") or []
        tbl_title = tbl_info.get("title") or view_title
        is_detail = tbl_info.get("kind") in ("estado_general_detail", "esfuerzo_detail")
        if not headers:
            continue

        chunks = _paginate_table_rows(tbl_info)
        n_cols = len(headers)
        tbl_left = Inches(0.50)
        tbl_top = Inches(1.16)
        tbl_w = Inches(12.33)
        col_widths = _resolve_col_widths(tbl_info, n_cols, tbl_w)

        eg_badge_styles = {
            "En cumplimiento": (GREEN_BG, GREEN),
            "En precaución": (AMBER_BG, AMBER),
            "En incumplimiento": (RED_BG, RED),
            "Sin informe de estado": (BORDER_LIGHT, SYBVEN_ECLIPSE),
            "No presente": (ROW_ALT, TEXT_MUTED),
        }
        cambio_badge_styles = {
            "🌱 Nuevo": (RGBColor(0xE0, 0xF4, 0xFF), SYBVEN_BLUE),
            "↗ Mejoró": (GREEN_BG, GREEN),
            "↘ Empeoró": (RED_BG, RED),
            "🚦 Cambió": (AMBER_BG, AMBER),
            "🔄 Cambió": (AMBER_BG, AMBER),
            "📤 Salió": (BORDER_LIGHT, TEXT_MUTED),
            "➖ Sin cambio": (ROW_ALT, TEXT_MUTED),
            "➖ No presente": (ROW_ALT, TEXT_MUTED),
            "—": (ROW_ALT, TEXT_MUTED),
        }
        status_cols = set(tbl_info.get("status_cols") or ([1] if tbl_info.get("kind") == "estado_general_detail" else []))
        change_col = tbl_info.get("change_col")
        informe_col = tbl_info.get("informe_col")
        restante_col = tbl_info.get("restante_col")
        num_cols = set(tbl_info.get("num_cols") or [])

        for chunk_idx, chunk in enumerate(chunks):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            suffix = f" (Parte {chunk_idx + 1}/{len(chunks)})" if len(chunks) > 1 else ""
            header_tag = "Detalle" if is_detail else "Tabla"
            _add_internal_chrome(
                slide,
                title=f"{view_title} · {header_tag}{suffix}",
                subtitle=tbl_title,
                source_footer=source_footer,
            )

            is_last_chunk = chunk_idx == len(chunks) - 1
            include_footer = is_last_chunk and bool(footer_row)
            n_rows = 1 + len(chunk) + (1 if include_footer else 0)

            row_h = Inches(0.30) if is_detail else Inches(0.34)
            tbl_h = min(Inches(5.35), row_h * n_rows)

            graphic_frame = slide.shapes.add_table(n_rows, n_cols, tbl_left, tbl_top, tbl_w, tbl_h)
            table = graphic_frame.table

            for c_idx, width in enumerate(col_widths):
                table.columns[c_idx].width = width

            def style_cell(
                cell: Any,
                text: str,
                *,
                is_header: bool = False,
                is_total: bool = False,
                is_alt: bool = False,
                col_idx: int = 0,
            ) -> None:
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = Inches(0.06 if is_detail else 0.08)
                cell.margin_right = Inches(0.06 if is_detail else 0.08)
                cell.margin_top = Inches(0.025 if is_detail else 0.03)
                cell.margin_bottom = Inches(0.025 if is_detail else 0.03)
                cell.fill.solid()

                text_str = str(text)
                custom_eg = (
                    is_detail
                    and not is_header
                    and not is_total
                    and col_idx in status_cols
                    and text_str in eg_badge_styles
                )
                custom_cambio = (
                    is_detail
                    and not is_header
                    and not is_total
                    and change_col is not None
                    and col_idx == change_col
                    and text_str in cambio_badge_styles
                )
                informe_style: tuple[RGBColor, RGBColor] | None = None
                if (
                    is_detail
                    and not is_header
                    and not is_total
                    and informe_col is not None
                    and col_idx == informe_col
                ):
                    has_desc_warn = "⚠" in text_str and "⚠️" not in text_str
                    if text_str in ("Sin fecha", "No aplica"):
                        informe_style = (BORDER_LIGHT, TEXT_MUTED)
                    elif text_str.startswith("⚠️") or text_str.startswith(">31"):
                        informe_style = (RED_BG, RED)
                    elif text_str.startswith("✓") or text_str.startswith("Al día"):
                        informe_style = (AMBER_BG, AMBER) if has_desc_warn else (GREEN_BG, GREEN)
                    elif text_str.startswith("Sin fecha"):
                        informe_style = (AMBER_BG, AMBER) if has_desc_warn else (BORDER_LIGHT, TEXT_MUTED)
                    else:
                        head_num = text_str.split(" ", 1)[0]
                        try:
                            dias_val = int(head_num)
                            if dias_val > 31:
                                informe_style = (RED_BG, RED)
                            elif has_desc_warn:
                                informe_style = (AMBER_BG, AMBER)
                            else:
                                informe_style = (GREEN_BG, GREEN)
                        except ValueError:
                            if has_desc_warn:
                                informe_style = (AMBER_BG, AMBER)

                restante_style: tuple[RGBColor, RGBColor] | None = None
                if (
                    is_detail
                    and not is_header
                    and not is_total
                    and restante_col is not None
                    and col_idx == restante_col
                ):
                    if "> Presupuesto" in text_str or text_str in ("0 h restantes", "0,00 h restantes", "0.00 h restantes"):
                        restante_style = (RED_BG, RED)
                    elif text_str.endswith("restantes"):
                        restante_style = (GREEN_BG, GREEN)

                if is_header:
                    cell.fill.fore_color.rgb = SYBVEN_BLUE
                elif is_total:
                    cell.fill.fore_color.rgb = BG_HEADER_ALT
                elif custom_eg:
                    cell.fill.fore_color.rgb = eg_badge_styles[text_str][0]
                elif custom_cambio:
                    cell.fill.fore_color.rgb = cambio_badge_styles[text_str][0]
                elif informe_style is not None:
                    cell.fill.fore_color.rgb = informe_style[0]
                elif restante_style is not None:
                    cell.fill.fore_color.rgb = restante_style[0]
                elif is_alt:
                    cell.fill.fore_color.rgb = ROW_ALT
                else:
                    cell.fill.fore_color.rgb = WHITE

                p = cell.text_frame.paragraphs[0]
                if num_cols:
                    p.alignment = PP_ALIGN.RIGHT if col_idx in num_cols else PP_ALIGN.LEFT
                elif is_detail:
                    p.alignment = PP_ALIGN.RIGHT if col_idx == 0 else PP_ALIGN.LEFT
                else:
                    p.alignment = PP_ALIGN.LEFT if col_idx == 0 else PP_ALIGN.RIGHT

                run = p.add_run()
                run.text = text_str
                run.font.name = FONT_FAMILY
                base_pt = 8.0 if (is_detail and n_cols >= 7) else (8.5 if is_detail else 9.5)
                run.font.size = Pt(9.5 if is_header or is_total else base_pt)
                run.font.bold = (
                    is_header
                    or is_total
                    or custom_eg
                    or custom_cambio
                    or (informe_style is not None)
                    or (restante_style is not None)
                )
                if is_header:
                    run.font.color.rgb = WHITE
                elif is_total:
                    run.font.color.rgb = SYBVEN_BLUE
                elif custom_eg:
                    run.font.color.rgb = eg_badge_styles[text_str][1]
                elif custom_cambio:
                    run.font.color.rgb = cambio_badge_styles[text_str][1]
                elif informe_style is not None:
                    run.font.color.rgb = informe_style[1]
                elif restante_style is not None:
                    run.font.color.rgb = restante_style[1]
                else:
                    run.font.color.rgb = SYBVEN_ECLIPSE

            for c_idx, h_text in enumerate(headers):
                style_cell(table.cell(0, c_idx), h_text, is_header=True, col_idx=c_idx)

            for r_idx, row_vals in enumerate(chunk, start=1):
                alt_row = (r_idx % 2) == 0
                for c_idx in range(n_cols):
                    val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                    style_cell(table.cell(r_idx, c_idx), val, is_alt=alt_row, col_idx=c_idx)

            if include_footer:
                f_row_idx = n_rows - 1
                for c_idx in range(n_cols):
                    val = footer_row[c_idx] if c_idx < len(footer_row) else ""
                    style_cell(table.cell(f_row_idx, c_idx), val, is_total=True, col_idx=c_idx)


def _count_table_slides(tables: list[dict[str, Any]]) -> int:
    count = 0
    for tbl in tables:
        if not tbl.get("headers"):
            continue
        count += len(_paginate_table_rows(tbl))
    return count


def _generate_qr_png_bytes(url: str) -> bytes:
    """Render a crisp square QR code with white quiet-zone border as PNG bytes."""
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=12,
        border=3,
    )
    qr.add_data(url)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _add_survey_slide(
    prs: Presentation,
    *,
    portafolio: str | list[str],
    survey_url: str,
) -> None:
    """Render Slide 6 over clean 6.jpg with portfolio title, clickable URL, and dynamic QR code."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_bg_image(slide, SURVEY_BG_IMAGE, fallback_color=SYBVEN_DARK_BLUE)

    port_label = _format_portfolio_cover_name(portafolio)
    title_text = f"Medición del Nivel de Satisfacción {port_label}"
    _add_textbox(
        slide,
        Inches(0.45),
        Inches(0.70),
        Inches(12.43),
        Inches(1.15),
        title_text,
        font_size=28,
        bold=False,
        color=WHITE,
        align=PP_ALIGN.CENTER,
        font_name=FONT_TITLE,
    )

    clean_url = (survey_url or "").strip()
    tb = slide.shapes.add_textbox(Inches(0.65), Inches(1.95), Inches(12.03), Inches(1.25))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)

    if clean_url:
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = "A continuación, enlace y código QR para el registro de la valoración respecto a la"
        r1.font.name = FONT_BODY
        r1.font.size = Pt(18)
        r1.font.color.rgb = WHITE

        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2_prefix = p2.add_run()
        r2_prefix.text = "sesión: "
        r2_prefix.font.name = FONT_BODY
        r2_prefix.font.size = Pt(18)
        r2_prefix.font.color.rgb = WHITE

        r2_url = p2.add_run()
        r2_url.text = clean_url
        r2_url.font.name = FONT_BODY
        r2_url.font.size = Pt(15 if len(clean_url) > 95 else 18)
        r2_url.font.underline = True
        r2_url.font.color.rgb = WHITE
        r2_url.hyperlink.address = clean_url

        qr_bytes = _generate_qr_png_bytes(clean_url)
        qr_size = Inches(2.56)
        qr_left = (SLIDE_W - qr_size) // 2
        qr_top = Inches(3.40)
        slide.shapes.add_picture(
            io.BytesIO(qr_bytes),
            qr_left,
            qr_top,
            width=qr_size,
            height=qr_size,
        )
    else:
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = "Aún no se ha configurado un enlace de encuesta para este portafolio."
        r1.font.name = FONT_BODY
        r1.font.size = Pt(18)
        r1.font.color.rgb = WHITE

        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = "Configúralo desde el ícono de engranaje (⚙) para generar el enlace y código QR automáticamente."
        r2.font.name = FONT_BODY
        r2.font.size = Pt(15)
        r2.font.color.rgb = WHITE


def _set_theme_hyperlink_white(prs: Presentation) -> None:
    """Set theme hyperlink colors (hlink and folHlink) to white (#FFFFFF) so URLs stay white."""
    for master in prs.slide_masters:
        try:
            theme_part = master.part.part_related_by(RT.THEME)
        except KeyError:
            continue
        root = etree.fromstring(theme_part.blob)
        changed = False
        for tag in (qn("a:hlink"), qn("a:folHlink")):
            el = root.find(f".//{tag}")
            if el is not None:
                for child in list(el):
                    el.remove(child)
                srgb = etree.SubElement(el, qn("a:srgbClr"))
                srgb.set("val", "FFFFFF")
                changed = True
        if changed:
            theme_part._blob = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )


def build_pptx_bytes(payload: dict[str, Any]) -> bytes:
    """Build a corporate 16:9 PowerPoint presentation using PPT_IMG templates and exported view images."""
    slides_data = payload.get("slides") or []
    if not slides_data:
        raise ValueError("Debes seleccionar al menos una vista para exportar.")

    include_cover = bool(payload.get("include_cover", True))
    include_tables = bool(payload.get("include_tables", False))
    prev_label = str(payload.get("prev_label") or "Sin anterior")
    curr_label = str(payload.get("curr_label") or "")
    raw_estado = payload.get("estado")
    estado: str | list[str] = raw_estado if isinstance(raw_estado, list) else str(raw_estado or "__ALL__")
    tipo_trabajo = str(payload.get("tipo_trabajo") or "__ALL__")
    raw_port = payload.get("portafolio")
    portafolio: str | list[str] = raw_port if isinstance(raw_port, list) else str(raw_port or "__ALL__")
    survey_url = str(payload.get("survey_url") or "")
    kpis = payload.get("kpis") or {}

    generated_at = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    source_footer = _format_source_footer(portafolio, estado)

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    _set_theme_hyperlink_white(prs)

    # Opening slides: 1.jpg (cover), 2.jpg (¿Para qué?), 3.jpg (Corporate), 4.jpg (Agenda)
    _add_title_cover_slide(
        prs,
        portafolio=portafolio,
        prev_label=prev_label,
        curr_label=curr_label,
    )
    _add_purpose_slide(prs, portafolio=portafolio)
    _add_corporate_slide(prs)
    _add_agenda_slide(prs, portafolio=portafolio)

    if include_cover:
        _add_kpi_cover_slide(
            prs,
            prev_label=prev_label,
            curr_label=curr_label,
            portafolio=portafolio,
            estado=estado,
            tipo_trabajo=tipo_trabajo,
            kpis=kpis,
            generated_at=generated_at,
            source_footer=source_footer,
        )

    for slide_spec in slides_data:
        view_title = slide_spec.get("title", "Vista")
        _add_chart_slide(
            prs,
            slide_spec=slide_spec,
            source_footer=source_footer,
        )
        if include_tables:
            _add_table_slides_for_tables(
                prs,
                tables=slide_spec.get("tables") or [],
                view_title=view_title,
                source_footer=source_footer,
            )
        detail_tables = slide_spec.get("detail_tables") or []
        if detail_tables:
            _add_table_slides_for_tables(
                prs,
                tables=detail_tables,
                view_title=view_title,
                source_footer=source_footer,
            )

    # Closing slides: 6.jpg (dynamic survey link + QR), then 7.jpg, 8.jpg
    _add_survey_slide(
        prs,
        portafolio=portafolio,
        survey_url=survey_url,
    )
    for img_name in END_FIXED_SLIDES:
        _add_fixed_image_slide(prs, img_name)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.getvalue()
