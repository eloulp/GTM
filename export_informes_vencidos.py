"""Standalone generator for overdue status report Excel (.xlsx) and optional PDF from vsa.db cuts."""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import html
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import db
from analytics import build_dashboard_payload

BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "static" / "sybven-logo.png"

BROWSER_CANDIDATES = (
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
)


def _find_headless_browser() -> str:
    """Locate Chrome or Edge executable for optional HTML-to-PDF rendering."""
    for exe in ("chrome", "msedge", "google-chrome"):
        found = shutil.which(exe)
        if found:
            return found
    for candidate in BROWSER_CANDIDATES:
        if Path(candidate).exists():
            return candidate
    raise FileNotFoundError(
        "No se encontró Google Chrome ni Microsoft Edge para generar el PDF."
    )


def _logo_data_uri() -> str:
    if not LOGO_PATH.exists():
        return ""
    b64 = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
    return f"data:image/png;base64,{b64}"


def query_overdue_rows(
    *,
    fecha_corte: str | None = None,
    estado: str = "Ejecutando",
    portafolio: str = "__ALL__",
    db_path: Path | None = None,
) -> tuple[dict[str, Any], list[dict[str, Any]], dict[str, int]]:
    """Fetch overdue report items (>31 days) sorted descending by days overdue."""
    cortes = db.list_cortes(db_path)
    if not cortes:
        raise ValueError("No hay cortes cargados en la base de datos.")

    curr_key: str | None = None
    if fecha_corte:
        match = next((c for c in cortes if c["fecha_corte"] == fecha_corte), None)
        if match is None:
            avail = ", ".join(c["fecha_corte"] for c in cortes)
            raise ValueError(
                f"No existe un corte con fecha '{fecha_corte}'. Disponibles: {avail}"
            )
        curr_key = str(match["id"])

    payload = build_dashboard_payload(
        mode="personalizada",
        prev_key="__NONE__",
        curr_key=curr_key,
        estado=estado,
        tipo_trabajo_override="__ALL__",
        portafolio=portafolio,
        db_path=db_path,
    )
    if not payload.get("has_data"):
        raise ValueError("El corte seleccionado no contiene datos.")

    all_items = payload["views"]["estado_general"]["detalle"]["items"]
    overdue = [r for r in all_items if r.get("informe_estado") == "vencido"]
    overdue.sort(
        key=lambda r: (
            -(r.get("dias_ultimo_informe") or 0),
            (r.get("cliente") or "").lower(),
            (r.get("proyecto") or "").lower(),
        )
    )

    stats = {
        "total_estado": len(all_items),
        "vencidos": len(overdue),
        "al_dia": sum(1 for r in all_items if r.get("informe_estado") == "al_dia"),
        "sin_fecha": sum(1 for r in all_items if r.get("informe_estado") == "sin_fecha"),
    }
    return payload["curr_period"], overdue, stats


def generate_overdue_xlsx(
    output_path: Path,
    *,
    fecha_corte: str | None = None,
    estado: str = "Ejecutando",
    portafolio: str = "__ALL__",
    db_path: Path | None = None,
) -> tuple[Path, dict[str, Any], list[dict[str, Any]], dict[str, int]]:
    """Generate formatted corporate Excel (.xlsx) ready for quick copy and filtering."""
    curr_period, rows, stats = query_overdue_rows(
        fecha_corte=fecha_corte,
        estado=estado,
        portafolio=portafolio,
        db_path=db_path,
    )
    fecha = curr_period.get("fecha_corte", "")
    port_label = (
        "Todos (sin filtro de portafolio)"
        if portafolio == "__ALL__"
        else portafolio.upper()
    )
    max_dias = max((r.get("dias_ultimo_informe") or 0 for r in rows), default=0)
    min_dias = min((r.get("dias_ultimo_informe") or 0 for r in rows), default=0)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Vencidos {fecha}"
    ws.views.sheetView[0].showGridLines = True

    thin_side = Side(style="thin", color="E2E8F0")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_kpi = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    border_kpi_alert = Border(
        left=Side(style="thin", color="FECDD3"),
        right=Side(style="thin", color="FECDD3"),
        top=Side(style="thin", color="FECDD3"),
        bottom=Side(style="thin", color="FECDD3"),
    )

    # Top title and KPI summary (without Fuente)
    ws.merge_cells("A1:F1")
    ws["A1"] = f"Informes Vencidos (> 31 días) · Corte {fecha}"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="05549D")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:F2")
    ws["A2"] = (
        f"Estado: {estado} · Portafolio: {port_label} · "
        "Ordenado de mayor a menor días vencidos"
    )
    ws["A2"].font = Font(name="Calibri", size=9.5, color="475569")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 18

    kpi_specs = [
        ("G", "INFORMES VENCIDOS", stats["vencidos"], "FFF1F2", "BE123C", border_kpi_alert),
        ("H", f"TOTAL {estado.upper()}", stats["total_estado"], "F8FAFC", "0F172A", border_kpi),
        ("I", "RANGO VENCIDO", f"{max_dias}d → {min_dias}d", "F8FAFC", "0F172A", border_kpi),
    ]
    for col_letter, lbl, val, bg_hex, fg_hex, bdr in kpi_specs:
        c_lbl = ws[f"{col_letter}1"]
        c_val = ws[f"{col_letter}2"]
        c_lbl.value = lbl
        c_lbl.font = Font(name="Calibri", size=8, bold=True, color=fg_hex)
        c_lbl.fill = PatternFill("solid", fgColor=bg_hex)
        c_lbl.alignment = Alignment(horizontal="center", vertical="center")
        c_lbl.border = bdr

        c_val.value = val
        c_val.font = Font(name="Calibri", size=11, bold=True, color=fg_hex)
        c_val.fill = PatternFill("solid", fgColor=bg_hex)
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.border = bdr

    ws.row_dimensions[3].height = 8

    # Table headers at row 4
    headers = [
        "#",
        "País",
        "Cliente",
        "Segmento",
        "Proyecto / Servicio",
        "Tipo",
        "Categoría",
        "Líder / PL",
        "Días vencidos",
    ]
    header_row = 4
    ws.row_dimensions[header_row].height = 24
    header_fill = PatternFill("solid", fgColor="05549D")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    header_border = Border(
        left=Side(style="thin", color="04417A"),
        right=Side(style="thin", color="04417A"),
        top=Side(style="thin", color="04417A"),
        bottom=Side(style="thin", color="04417A"),
    )

    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h_text)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = header_border
        if col_idx in (1, 9):
            horiz = "right"
        elif col_idx in (2, 6):
            horiz = "center"
        else:
            horiz = "left"
        cell.alignment = Alignment(horizontal=horiz, vertical="center")

    # Data rows
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_alt = PatternFill("solid", fgColor="F8FAFC")
    fill_iso = PatternFill("solid", fgColor="EFF6FF")
    fill_proy = PatternFill("solid", fgColor="DBEAFE")
    fill_serv = PatternFill("solid", fgColor="E0F2FE")
    fill_days = PatternFill("solid", fgColor="FFE4F1")

    font_base = Font(name="Calibri", size=10, color="1E293B")
    font_proj = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_iso = Font(name="Calibri", size=9.5, bold=True, color="05549D")
    font_proy = Font(name="Calibri", size=9.5, bold=True, color="05549D")
    font_serv = Font(name="Calibri", size=9.5, bold=True, color="0E7490")
    font_days = Font(name="Calibri", size=10, bold=True, color="C81E6E")

    for idx, r in enumerate(rows, start=1):
        row_num = header_row + idx
        row_fill = fill_alt if idx % 2 == 0 else fill_white
        pais_code = r.get("pais_iso2") or r.get("pais_iso3") or "—"
        tipo = r.get("tipo_trabajo") or "—"
        dias = int(r.get("dias_ultimo_informe") or 0)

        values = [
            idx,
            pais_code,
            r.get("cliente") or "—",
            r.get("segmento") or "—",
            r.get("proyecto") or "",
            tipo,
            r.get("categoria") or "—",
            r.get("project_manager") or "—",
            dias,
        ]
        ws.row_dimensions[row_num].height = 20

        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.border = border_cell
            cell.fill = row_fill
            cell.font = font_base

            if col_idx == 1:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 2:
                cell.fill = fill_iso
                cell.font = font_iso
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 5:
                cell.font = font_proj
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_idx == 6:
                cell.fill = fill_proy if tipo == "Proyecto" else fill_serv
                cell.font = font_proy if tipo == "Proyecto" else font_serv
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 9:
                cell.fill = fill_days
                cell.font = font_days
                cell.number_format = '0" días"'
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = f"A{header_row}:I{header_row + len(rows)}"

    col_widths = [6, 8, 28, 20, 48, 13, 34, 24, 16]
    for col_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path, curr_period, rows, stats


def _build_html_document(
    curr_period: dict[str, Any],
    rows: list[dict[str, Any]],
    stats: dict[str, int],
    *,
    estado: str,
    portafolio: str,
) -> str:
    """Build landscape print-ready HTML document without source filename line."""
    fecha_corte = curr_period.get("fecha_corte", "")
    generated_at = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    port_label = (
        "Todos (sin filtro de portafolio)"
        if portafolio == "__ALL__"
        else portafolio.upper()
    )
    max_dias = max((r.get("dias_ultimo_informe") or 0 for r in rows), default=0)
    min_dias = min((r.get("dias_ultimo_informe") or 0 for r in rows), default=0)
    logo_uri = _logo_data_uri()
    logo_img = f'<img src="{logo_uri}" alt="Sybven" class="logo" />' if logo_uri else ""

    row_html_parts: list[str] = []
    for idx, r in enumerate(rows, start=1):
        dias = r.get("dias_ultimo_informe")
        dias_txt = f"{dias} días" if dias is not None else "—"
        tipo = r.get("tipo_trabajo") or "—"
        tipo_cls = "tipo-proy" if tipo == "Proyecto" else "tipo-serv"
        pais_code = r.get("pais_iso2") or r.get("pais_iso3") or "—"
        row_html_parts.append(
            f"""
            <tr>
              <td class="num">{idx}</td>
              <td class="center"><span class="iso-pill">{html.escape(pais_code)}</span></td>
              <td>{html.escape(r.get("cliente") or "—")}</td>
              <td>{html.escape(r.get("segmento") or "—")}</td>
              <td class="proj"><strong>{html.escape(r.get("proyecto") or "")}</strong></td>
              <td class="center"><span class="tipo-pill {tipo_cls}">{html.escape(tipo)}</span></td>
              <td>{html.escape(r.get("categoria") or "—")}</td>
              <td>{html.escape(r.get("project_manager") or "—")}</td>
              <td class="num"><span class="days-pill">{html.escape(dias_txt)}</span></td>
            </tr>
            """
        )

    tbody_html = "\n".join(row_html_parts) if row_html_parts else (
        '<tr><td colspan="9" class="empty">No hay informes vencidos para este filtro.</td></tr>'
    )

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <title>Informes Vencidos (&gt;31 días) · Corte {html.escape(fecha_corte)}</title>
  <style>
    @page {{ size: letter landscape; margin: 11mm 11mm 13mm 11mm; }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0; font-family: "Segoe UI", "Open Sans", Arial, sans-serif;
      color: #1e293b; font-size: 9.2pt; line-height: 1.32;
      -webkit-print-color-adjust: exact; print-color-adjust: exact;
    }}
    .header {{
      display: flex; align-items: center; justify-content: space-between; gap: 16px;
      padding-bottom: 8px; margin-bottom: 10px; border-bottom: 2.5px solid #05549D;
    }}
    .header-left {{ display: flex; align-items: center; gap: 12px; }}
    .logo {{ height: 30px; width: auto; object-fit: contain; }}
    .divider {{ width: 1px; height: 28px; background: #cbd5e1; }}
    h1 {{ margin: 0; font-size: 14pt; color: #05549D; font-weight: 700; }}
    .sub {{ margin: 2px 0 0; font-size: 8.5pt; color: #475569; }}
    .kpis {{ display: flex; gap: 8px; align-items: center; flex-wrap: nowrap; flex-shrink: 0; }}
    .kpi {{
      padding: 5px 10px; border-radius: 7px; background: #f8fafc;
      border: 1px solid #cbd5e1; text-align: center; white-space: nowrap;
    }}
    .kpi.alert {{ background: #fff1f2; border-color: #fecdd3; }}
    .kpi-label {{ font-size: 7pt; text-transform: uppercase; letter-spacing: 0.4px; color: #64748b; font-weight: 700; }}
    .kpi.alert .kpi-label {{ color: #be123c; }}
    .kpi-val {{ font-size: 11.5pt; font-weight: 800; color: #0f172a; }}
    .kpi.alert .kpi-val {{ color: #be123c; }}
    table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
    thead {{ display: table-header-group; }}
    tr {{ break-inside: avoid; page-break-inside: avoid; }}
    th {{ background: #05549D; color: #fff; font-size: 8pt; font-weight: 700; text-align: left; padding: 6px; border: 1px solid #04417a; }}
    td {{ padding: 5px 6px; border: 1px solid #e2e8f0; vertical-align: middle; font-size: 8pt; word-wrap: break-word; overflow-wrap: break-word; }}
    tbody tr:nth-child(even) {{ background: #f8fafc; }}
    .num {{ text-align: right; font-variant-numeric: tabular-nums; }}
    .center {{ text-align: center; }}
    th.num {{ text-align: right; }}
    th.center {{ text-align: center; }}
    .iso-pill {{ display: inline-block; padding: 1px 6px; border-radius: 4px; background: #eff6ff; border: 1px solid #bfdbfe; color: #05549D; font-weight: 700; font-size: 7.5pt; }}
    .tipo-pill {{ display: inline-block; padding: 1px 6px; border-radius: 999px; font-size: 7.3pt; font-weight: 700; }}
    .tipo-proy {{ background: #dbeafe; color: #05549D; }}
    .tipo-serv {{ background: #e0f2fe; color: #0e7490; }}
    .days-pill {{ display: inline-block; padding: 1px 6px; border-radius: 999px; background: #ffe4f1; border: 1px solid #fbcfe8; color: #c81e6e; font-weight: 800; font-size: 7.8pt; white-space: nowrap; }}
    .footer {{ margin-top: 8px; font-size: 7.5pt; color: #64748b; display: flex; justify-content: space-between; }}
    .empty {{ text-align: center; padding: 20px; color: #64748b; }}
  </style>
</head>
<body>
  <header class="header">
    <div class="header-left">
      {logo_img}
      <div class="divider"></div>
      <div>
        <h1>Informes Vencidos (&gt; 31 días) · Corte {html.escape(fecha_corte)}</h1>
        <p class="sub">Estado: <strong>{html.escape(estado)}</strong> · Portafolio: <strong>{html.escape(port_label)}</strong> · Ordenado de mayor a menor días vencidos</p>
      </div>
    </div>
    <div class="kpis">
      <div class="kpi alert"><div class="kpi-label">Informes Vencidos</div><div class="kpi-val">{stats["vencidos"]}</div></div>
      <div class="kpi"><div class="kpi-label">Total {html.escape(estado)}</div><div class="kpi-val">{stats["total_estado"]}</div></div>
      <div class="kpi"><div class="kpi-label">Rango Vencido</div><div class="kpi-val">{max_dias}d → {min_dias}d</div></div>
    </div>
  </header>
  <table>
    <colgroup>
      <col style="width:3.2%;" /><col style="width:4.6%;" /><col style="width:13.2%;" />
      <col style="width:11.6%;" /><col style="width:23.0%;" /><col style="width:7.4%;" />
      <col style="width:14.5%;" /><col style="width:13.5%;" /><col style="width:9.0%;" />
    </colgroup>
    <thead>
      <tr>
        <th class="num">#</th><th class="center">País</th><th>Cliente</th><th>Segmento</th>
        <th>Proyecto / Servicio</th><th class="center">Tipo</th><th>Categoría</th>
        <th>Líder / PL</th><th class="num">Días vencidos</th>
      </tr>
    </thead>
    <tbody>{tbody_html}</tbody>
  </table>
  <div class="footer">
    <span>Sybven · SybFuture VSA · Listado de seguimiento de informes vencidos (&gt;31 días desde Fecha Último Informe)</span>
    <span>Generado el {html.escape(generated_at)}</span>
  </div>
</body>
</html>
"""


def generate_overdue_pdf(
    output_path: Path,
    *,
    fecha_corte: str | None = None,
    estado: str = "Ejecutando",
    portafolio: str = "__ALL__",
    db_path: Path | None = None,
) -> tuple[Path, dict[str, Any], list[dict[str, Any]], dict[str, int]]:
    """Optional PDF export of the exact same overdue status report list."""
    curr_period, rows, stats = query_overdue_rows(
        fecha_corte=fecha_corte,
        estado=estado,
        portafolio=portafolio,
        db_path=db_path,
    )
    html_text = _build_html_document(
        curr_period, rows, stats, estado=estado, portafolio=portafolio
    )
    browser = _find_headless_browser()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".html", encoding="utf-8", delete=False
    ) as tmp_html:
        tmp_html.write(html_text)
        tmp_html_path = Path(tmp_html.name)

    try:
        subprocess.run(
            [
                browser,
                "--headless",
                "--disable-gpu",
                "--no-pdf-header-footer",
                f"--print-to-pdf={output_path.resolve()}",
                tmp_html_path.resolve().as_uri(),
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    finally:
        tmp_html_path.unlink(missing_ok=True)

    return output_path, curr_period, rows, stats


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera el Excel (.xlsx) de informes vencidos (>31 días) para un corte de Talaia en vsa.db."
    )
    parser.add_argument(
        "--fecha",
        default=None,
        help="Fecha de corte YYYY-MM-DD (por defecto toma el último corte cargado).",
    )
    parser.add_argument(
        "--estado",
        default="Ejecutando",
        help="Estado de inversión a filtrar (por defecto: Ejecutando).",
    )
    parser.add_argument(
        "--portafolio",
        default="__ALL__",
        choices=("__ALL__", "clients", "sap", "inhouse"),
        help="Portafolio a filtrar (por defecto: __ALL__ sin filtro).",
    )
    parser.add_argument(
        "--out",
        default=None,
        help="Ruta de salida del Excel (.xlsx).",
    )
    parser.add_argument(
        "--pdf",
        action="store_true",
        help="Generar adicionalmente una copia en PDF junto al Excel.",
    )
    args = parser.parse_args()

    cortes = db.list_cortes()
    if not cortes:
        raise SystemExit("No hay cortes en data/vsa.db.")
    target_fecha = args.fecha or cortes[0]["fecha_corte"]
    safe_estado = "".join(ch if ch.isalnum() else "_" for ch in args.estado).strip("_")
    default_xlsx = BASE_DIR / f"Informes_Vencidos_{safe_estado}_{target_fecha}.xlsx"
    out_xlsx = Path(args.out) if args.out else default_xlsx

    xlsx_path, period, rows, stats = generate_overdue_xlsx(
        out_xlsx,
        fecha_corte=args.fecha,
        estado=args.estado,
        portafolio=args.portafolio,
    )
    print(
        f"Excel generado: {xlsx_path} | Corte: {period['fecha_corte']} | "
        f"Vencidos (>31d): {stats['vencidos']} de {stats['total_estado']}"
    )

    if args.pdf:
        pdf_path = xlsx_path.with_suffix(".pdf")
        generate_overdue_pdf(
            pdf_path,
            fecha_corte=args.fecha,
            estado=args.estado,
            portafolio=args.portafolio,
        )
        print(f"PDF generado: {pdf_path}")


if __name__ == "__main__":
    main()
