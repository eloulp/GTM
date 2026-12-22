"""Flexible CSV and XLSX importer for Talaia weekly exports."""

from __future__ import annotations

import csv
import datetime as dt
import io
import unicodedata
from pathlib import Path
from typing import Any

import openpyxl

CANONICAL_FIELDS: dict[str, list[str]] = {
    "proyecto": ["Proyecto"],
    "cliente": ["Cliente"],
    "tipo_cliente": ["Tipo de Cliente"],
    "categoria": ["Categoría", "Categoria"],
    "area_geografica": ["Área Geográfica", "Area Geografica"],
    "tipo_contratacion": ["Tipo de Contratación", "Tipo de Contratacion"],
    "embajador": ["Embajador"],
    "responsable_funcional": ["Responsable Funcional"],
    "project_manager": ["Project Manager"],
    "estado": ["Estado"],
    "estado_general": ["Estado General"],
    "tipo_trabajo": ["Tipo de trabajo", "Tipo de Trabajo"],
    "programa": ["Programa", "Programas"],
}

REQUIRED_MINIMUM = ["Proyecto", "Cliente", "Estado"]


def _norm(text: str) -> str:
    """Normalize header strings for accent- and case-insensitive matching."""
    cleaned = " ".join(str(text).strip().split()).lower()
    nfkd = unicodedata.normalize("NFKD", cleaned)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def _clean_val(val: Any) -> Any:
    """Convert raw cell values into JSON-safe Python primitives."""
    if val is None:
        return None
    if isinstance(val, (dt.datetime, dt.date)):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        s = val.strip()
        return s if s != "" else None
    return val


def _clean_text(val: Any) -> str | None:
    v = _clean_val(val)
    if v is None:
        return None
    return str(v).strip() or None


def _decode_csv_bytes(raw_bytes: bytes) -> tuple[str, str]:
    """Try common Spanish/UTF-8 encodings and return decoded text + encoding name."""
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw_bytes.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("latin-1", errors="replace"), "latin-1"


def _detect_delimiter(text: str) -> str:
    """Detect CSV delimiter among ';', ',', '\\t', '|'."""
    sample_lines = [line for line in text.splitlines()[:15] if line.strip()]
    sample = "\n".join(sample_lines)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=";\t,|")
        return dialect.delimiter
    except csv.Error:
        pass
    counts = {d: sum(line.count(d) for line in sample_lines[:5]) for d in (";", ",", "\t", "|")}
    best = max(counts, key=lambda k: counts[k])
    return best if counts[best] > 0 else ";"


def parse_tabular_bytes(
    raw_bytes: bytes,
    filename: str,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    """Parse CSV or XLSX bytes into normalized headers and row dicts."""
    ext = Path(filename).suffix.lower()
    meta: dict[str, Any] = {"formato": ext.lstrip(".") or "csv", "encoding": "utf-8", "delimitador": None, "hoja": None}

    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        try:
            chosen = sheet_name
            if not chosen or chosen not in wb.sheetnames:
                chosen = "CSV SEMANA ACTUAL" if "CSV SEMANA ACTUAL" in wb.sheetnames else wb.sheetnames[0]
            meta["hoja"] = chosen
            meta["hojas_disponibles"] = list(wb.sheetnames)
            ws = wb[chosen]
            all_rows = list(ws.iter_rows(values_only=True))
        finally:
            wb.close()
        if not all_rows:
            raise ValueError("La hoja seleccionada está vacía.")
        raw_headers = [str(h).strip() if h is not None else "" for h in all_rows[0]]
        data_rows = all_rows[1:]
    else:
        text, enc = _decode_csv_bytes(raw_bytes)
        delim = _detect_delimiter(text)
        meta["encoding"] = enc
        meta["delimitador"] = delim
        reader = csv.reader(io.StringIO(text), delimiter=delim)
        all_rows = list(reader)
        if not all_rows:
            raise ValueError("El archivo CSV está vacío.")
        raw_headers = [str(h).strip() for h in all_rows[0]]
        data_rows = all_rows[1:]

    # Deduplicate/filter blank trailing headers
    headers: list[str] = []
    valid_indices: list[int] = []
    seen: dict[str, int] = {}
    for idx, h in enumerate(raw_headers):
        if not h:
            continue
        if h in seen:
            seen[h] += 1
            unique_h = f"{h} ({seen[h]})"
        else:
            seen[h] = 1
            unique_h = h
        headers.append(unique_h)
        valid_indices.append(idx)

    if not headers:
        raise ValueError("No se encontraron encabezados válidos en la primera fila.")

    norm_to_header = {_norm(h): h for h in headers}

    # Resolve canonical field mapping
    field_map: dict[str, str | None] = {}
    for canonical_key, aliases in CANONICAL_FIELDS.items():
        matched = None
        for alias in aliases:
            if _norm(alias) in norm_to_header:
                matched = norm_to_header[_norm(alias)]
                break
        field_map[canonical_key] = matched

    # Identify dynamic AC / CSM specialist columns
    ac_csm_cols = [
        h for h in headers if h.startswith("AC ") or h.startswith("CSM ")
    ]

    missing_required = [
        req for req in REQUIRED_MINIMUM if _norm(req) not in norm_to_header
    ]

    registros: list[dict[str, Any]] = []
    for raw_row in data_rows:
        if not any(v is not None and str(v).strip() != "" for v in raw_row):
            continue
        datos: dict[str, Any] = {}
        for pos, col_name in zip(valid_indices, headers):
            val = raw_row[pos] if pos < len(raw_row) else None
            datos[col_name] = _clean_val(val)

        ac_csm_values: dict[str, str] = {}
        for col_name in ac_csm_cols:
            v = _clean_text(datos.get(col_name))
            if v is not None:
                ac_csm_values[col_name] = v

        record = {
            "proyecto": _clean_text(datos.get(field_map["proyecto"])) if field_map["proyecto"] else None,
            "cliente": _clean_text(datos.get(field_map["cliente"])) if field_map["cliente"] else None,
            "tipo_cliente": _clean_text(datos.get(field_map["tipo_cliente"])) if field_map["tipo_cliente"] else None,
            "categoria": _clean_text(datos.get(field_map["categoria"])) if field_map["categoria"] else None,
            "area_geografica": _clean_text(datos.get(field_map["area_geografica"])) if field_map["area_geografica"] else None,
            "tipo_contratacion": _clean_text(datos.get(field_map["tipo_contratacion"])) if field_map["tipo_contratacion"] else None,
            "embajador": _clean_text(datos.get(field_map["embajador"])) if field_map["embajador"] else None,
            "responsable_funcional": _clean_text(datos.get(field_map["responsable_funcional"])) if field_map["responsable_funcional"] else None,
            "project_manager": _clean_text(datos.get(field_map["project_manager"])) if field_map["project_manager"] else None,
            "estado": _clean_text(datos.get(field_map["estado"])) if field_map["estado"] else None,
            "estado_general": _clean_text(datos.get(field_map["estado_general"])) if field_map["estado_general"] else None,
            "tipo_trabajo": _clean_text(datos.get(field_map["tipo_trabajo"])) if field_map["tipo_trabajo"] else None,
            "programa": _clean_text(datos.get(field_map["programa"])) if field_map["programa"] else None,
            "ac_csm": ac_csm_values,
            "datos": datos,
        }
        registros.append(record)

    if not registros:
        raise ValueError("El archivo no contiene filas de datos.")

    return {
        "meta": meta,
        "headers": headers,
        "ac_csm_cols": ac_csm_cols,
        "missing_required": missing_required,
        "registros": registros,
    }
