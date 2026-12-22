"""Pivot analytics engine replicating all 12 GTM Excel report views."""

from __future__ import annotations

import datetime as dt
import json
import re
from collections import defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from db import DB_PATH, db_session, list_cortes
from iso_countries import (
    COUNTRY_ISO2,
    COUNTRY_ISO3,
    resolve_country_codes,
    resolve_country_iso2,
    resolve_country_iso3,
)

ESTADO_GENERAL_LABELS: dict[str, str] = {
    "N": "En cumplimiento",
    "M": "En precaución",
    "H": "En incumplimiento",
    "": "Sin informe de estado",
}
ESTADO_GENERAL_ORDER = [
    "En cumplimiento",
    "En precaución",
    "En incumplimiento",
    "Sin informe de estado",
]
ESTADO_GENERAL_RANK = {label: idx for idx, label in enumerate(ESTADO_GENERAL_ORDER)}


PORTAFOLIO_OPTIONS: tuple[dict[str, str], ...] = (
    {"key": "clients", "label": "01 Clients Projects"},
    {"key": "sap", "label": "02 SAP Projects"},
    {"key": "staffing", "label": "03 Staffing Services"},
    {"key": "inhouse", "label": "04 HH In-house Projects"},
    {"key": "cell", "label": "05 Cell Initiatives"},
)
PORTAFOLIO_KEYS: tuple[str, ...] = tuple(opt["key"] for opt in PORTAFOLIO_OPTIONS)

INTERNAL_PROGRAM_PREFIXES = ("sybven", "sybfuture")
SAP_INCLUDED_CAT_PREFIXES = ("csi", "sap ies")
INHOUSE_INCLUDED_PROGRAMS = (
    "sybfuture business evolution",
    "sybfuture digital evolution",
    "sybfuture organizational evolution",
)
STAFFING_CONTRACT_PREFIX = "staffing"

PULSO_VALOR_AXES: tuple[tuple[str, str, str], ...] = (
    ("General", "Color General", "Descripción General"),
    ("Riesgo", "Color Riesgo", "Descripción Riesgo"),
    ("Cronograma", "Color Cronograma", "Descripción Cronograma"),
    ("Coste", "Color Coste", "Descripción Coste"),
    ("Incidencias", "Color de las Incidencias", "Descripción de las Incidencias"),
)

_PULSO_JSON_KEYS: tuple[str, ...] = tuple(
    col for _, c_col, d_col in PULSO_VALOR_AXES for col in (c_col, d_col)
)


def _parse_number_safe(val: Any) -> float:
    """Parse Spanish/English formatted numbers or numeric primitives into float."""
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    raw = str(val).strip()
    if not raw:
        return 0.0
    cleaned = raw.replace("%", "").replace("h", "").replace(" ", "")
    if "," in cleaned and ("." not in cleaned or cleaned.rfind(",") > cleaned.rfind(".")):
        cleaned = cleaned.replace(".", "").replace(",", ".")
    else:
        cleaned = cleaned.replace(",", "")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def _load_corte_rows(corte_id: int | None, db_path: Path | None = None) -> list[dict[str, Any]]:
    if corte_id is None:
        return []
    pulso_selects = ",\n                   ".join(
        f"json_extract(datos_json, '$.\"{col}\"') AS \"{col}\""
        for col in _PULSO_JSON_KEYS
    )
    with db_session(db_path) as conn:
        rows = conn.execute(
            f"""
            SELECT proyecto, cliente, tipo_cliente, categoria,
                   area_geografica, tipo_contratacion, embajador,
                   responsable_funcional, project_manager, estado,
                   estado_general, tipo_trabajo, programa,
                   COALESCE(
                       json_extract(datos_json, '$."Fecha Ultimo Informe de Estado"'),
                       json_extract(datos_json, '$."Fecha Último Informe de Estado"'),
                       ''
                   ) AS fecha_ultimo_informe,
                   COALESCE(
                       json_extract(datos_json, '$."Horas APP3"'),
                       json_extract(datos_json, '$."Horas App3"'),
                       json_extract(datos_json, '$."Esfuerzo Invertido"'),
                       0
                   ) AS horas_app3_raw,
                   COALESCE(
                       json_extract(datos_json, '$."Presupuesto"'),
                       0
                   ) AS presupuesto_raw,
                   {pulso_selects},
                   ac_csm_json
            FROM registros
            WHERE corte_id = ?
            """,
            (corte_id,),
        ).fetchall()
    out: list[dict[str, Any]] = []
    for r in rows:
        item = dict(r)
        item["horas_app3"] = _parse_number_safe(item.pop("horas_app3_raw", 0))
        item["presupuesto"] = _parse_number_safe(item.pop("presupuesto_raw", 0))
        item["ac_csm"] = json.loads(item.pop("ac_csm_json"))
        out.append(item)
    return out


GRANULARITY_MODES: tuple[str, ...] = (
    "personalizada",
    "semanal",
    "quincenal",
    "mensual",
    "bimestral",
    "trimestral",
    "cuatrimestral",
    "semestral",
    "anual",
)


def _period_bucket(fecha_corte: str, mode: str) -> str:
    """Compute chronological bucket key for grouped granularity modes."""
    d = dt.date.fromisoformat(fecha_corte[:10])
    if mode == "semanal":
        iso_year, iso_week, _ = d.isocalendar()
        return f"{iso_year}-W{iso_week:02d}"
    if mode == "quincenal":
        quincena = 1 if d.day <= 15 else 2
        return f"{d.year}-{d.month:02d}-Q{quincena}"
    if mode == "mensual":
        return f"{d.year}-{d.month:02d}"
    if mode == "bimestral":
        bimestre = (d.month - 1) // 2 + 1
        return f"{d.year}-B{bimestre}"
    if mode == "trimestral":
        trimestre = (d.month - 1) // 3 + 1
        return f"{d.year}-T{trimestre}"
    if mode == "cuatrimestral":
        cuatrimestre = (d.month - 1) // 4 + 1
        return f"{d.year}-C{cuatrimestre}"
    if mode == "semestral":
        semestre = (d.month - 1) // 6 + 1
        return f"{d.year}-S{semestre}"
    return f"{d.year}"


def select_periods(
    cortes: list[dict[str, Any]],
    mode: str = "personalizada",
) -> list[dict[str, Any]]:
    """Return available comparison periods for the requested granularity mode.

    In 'personalizada' mode, every uploaded cut is returned 1-to-1 ordered
    chronologically without date grouping. All other modes group cuts into
    calendar buckets and keep the latest cut in each bucket.
    """
    ordered = sorted(cortes, key=lambda c: (c["fecha_corte"], c["id"]))
    if mode == "personalizada":
        return [
            {
                "key": str(c["id"]),
                "corte_id": c["id"],
                "fecha_corte": c["fecha_corte"],
                "label": c["fecha_corte"],
                "nombre_archivo": c["nombre_archivo"],
            }
            for c in ordered
        ]

    grouped: dict[str, dict[str, Any]] = {}
    for c in ordered:
        bucket = _period_bucket(c["fecha_corte"], mode)
        grouped[bucket] = c  # ordered ASC -> overwrites with MAX(fecha_corte) in bucket

    return [
        {
            "key": bucket,
            "corte_id": c["id"],
            "fecha_corte": c["fecha_corte"],
            "label": f"{bucket} (corte {c['fecha_corte']})",
            "nombre_archivo": c["nombre_archivo"],
        }
        for bucket, c in sorted(grouped.items())
    ]


def _matches_single_portafolio(row: dict[str, Any], portafolio: str) -> bool:
    """Return True if a row belongs to a single specific portfolio key."""
    prog = " ".join((row.get("programa") or "").lower().split())
    cat = " ".join((row.get("categoria") or "").lower().split())
    contrato = " ".join((row.get("tipo_contratacion") or "").lower().split())
    is_internal_prog = prog.startswith(INTERNAL_PROGRAM_PREFIXES)
    is_sap_cat = cat.startswith(SAP_INCLUDED_CAT_PREFIXES)
    is_staffing = contrato.startswith(STAFFING_CONTRACT_PREFIX)

    if portafolio == "clients":
        return (not is_internal_prog) and (not is_sap_cat) and (not is_staffing)
    if portafolio == "sap":
        return (not is_internal_prog) and is_sap_cat and (not is_staffing)
    if portafolio == "staffing":
        return (not is_internal_prog) and is_staffing
    if portafolio == "inhouse":
        return prog.startswith(INHOUSE_INCLUDED_PROGRAMS)
    if portafolio == "cell":
        return prog.startswith("sybven")
    return True


def _normalize_multi_param(
    raw_value: str | list[str] | tuple[str, ...] | set[str] | None,
) -> tuple[str, list[str] | None]:
    """Normalize single/multi filter into (display_key, selected_list_or_None)."""
    if raw_value is None:
        return "__ALL__", None
    if isinstance(raw_value, str):
        raw = raw_value.strip()
        if not raw or raw == "__ALL__":
            return "__ALL__", None
        if raw == "__NONE__":
            return "__NONE__", []
        items = [part.strip() for part in raw.split(",") if part.strip()]
    else:
        items = []
        for entry in raw_value:
            for part in str(entry or "").split(","):
                cleaned = part.strip()
                if cleaned:
                    items.append(cleaned)

    deduped = list(dict.fromkeys(items))
    if "__ALL__" in deduped:
        return "__ALL__", None
    deduped = [item for item in deduped if item != "__NONE__"]
    if not deduped:
        return "__NONE__", []
    return ", ".join(deduped), deduped


def _normalize_portafolio_param(
    portafolio: str | list[str] | tuple[str, ...] | set[str] | None,
) -> tuple[str, list[str] | None]:
    """Normalize single/multi portfolio filter into (display_key, selected_list_or_None)."""
    display_key, selected = _normalize_multi_param(portafolio)
    if selected is not None and len(selected) == len(PORTAFOLIO_KEYS) and set(selected) == set(PORTAFOLIO_KEYS):
        return "__ALL__", None
    return display_key, selected


def _matches_portafolio(
    row: dict[str, Any],
    portafolio: str | list[str] | tuple[str, ...] | set[str] | None,
) -> bool:
    """Return True if a row belongs to the requested single or combined portfolio filter."""
    _, selected = _normalize_portafolio_param(portafolio)
    if selected is None:
        return True
    if not selected:
        return False
    return any(_matches_single_portafolio(row, key) for key in selected)


def _normalize_estado_param(
    estado: str | list[str] | tuple[str, ...] | set[str] | None,
) -> tuple[str, list[str] | None]:
    """Normalize single/multi estado filter into (display_key, selected_list_or_None)."""
    return _normalize_multi_param(estado)


def _filter_rows(
    rows: list[dict[str, Any]],
    estado: str | list[str] | tuple[str, ...] | set[str] | None,
    tipo_trabajo: str | None,
    portafolio: str | list[str] | tuple[str, ...] | set[str] | None = "__ALL__",
) -> list[dict[str, Any]]:
    result = rows
    _, selected_portafolios = _normalize_portafolio_param(portafolio)
    if selected_portafolios is not None:
        if not selected_portafolios:
            return []
        result = [
            r for r in result
            if any(_matches_single_portafolio(r, key) for key in selected_portafolios)
        ]
    _, selected_estados = _normalize_estado_param(estado)
    if selected_estados is not None:
        allowed = set(selected_estados)
        result = [r for r in result if (r.get("estado") or "") in allowed]
    if tipo_trabajo and tipo_trabajo != "__ALL__":
        result = [r for r in result if (r.get("tipo_trabajo") or "") == tipo_trabajo]
    return result


def _distinct_pivot(
    rows: list[dict[str, Any]],
    group_field: str,
    target_field: str,
    *,
    label_mapper: dict[str, str] | None = None,
    include_blank_group: bool = False,
) -> tuple[dict[str, int], int]:
    """Compute COUNT(DISTINCT target_field) per group_field and true overall distinct count."""
    buckets: dict[str, set[str]] = defaultdict(set)
    overall: set[str] = set()

    for r in rows:
        target_val = r.get(target_field)
        if not target_val:
            continue
        raw_group = r.get(group_field) or ""
        if label_mapper is not None:
            group_val = label_mapper.get(raw_group, raw_group or "Sin clasificar")
        else:
            group_val = raw_group
        if not group_val and not include_blank_group:
            continue
        if not group_val:
            group_val = "(En blanco)"
        buckets[group_val].add(target_val)
        overall.add(target_val)

    return {k: len(v) for k, v in buckets.items()}, len(overall)


def _to_decimal(val: Any) -> Decimal:
    """Convert numeric primitives into exact Decimal without binary float artifacts."""
    if val is None or isinstance(val, bool):
        return Decimal("0")
    try:
        return Decimal(str(val))
    except InvalidOperation:
        return Decimal("0")


def _sum_pivot(
    rows: list[dict[str, Any]],
    group_field: str,
    value_field: str,
    *,
    include_blank_group: bool = False,
) -> tuple[dict[str, float], float]:
    """Sum numeric value_field per group_field and compute true exact overall total."""
    buckets: dict[str, Decimal] = defaultdict(Decimal)
    overall = Decimal("0")

    for r in rows:
        if not r.get("proyecto"):
            continue
        group_val = r.get(group_field) or ""
        if not group_val and not include_blank_group:
            continue
        if not group_val:
            group_val = "(En blanco)"
        val = _to_decimal(r.get(value_field))
        buckets[group_val] += val
        overall += val

    return {k: float(v) for k, v in buckets.items()}, float(overall)


def _merge_comparison(
    prev_counts: dict[str, int | float],
    curr_counts: dict[str, int | float],
    prev_total: int | float,
    curr_total: int | float,
    *,
    sort_by: str = "curr_desc",
    fixed_order: list[str] | None = None,
    extra_col_fn: Any = None,
    round_decimals: int | None = None,
) -> dict[str, Any]:
    """Align previous and current dictionaries into parallel arrays and table rows."""
    if fixed_order is not None:
        all_keys = list(fixed_order)
        for k in sorted(set(prev_counts) | set(curr_counts)):
            if k not in all_keys:
                all_keys.append(k)
    else:
        keys = set(prev_counts) | set(curr_counts)
        if sort_by == "alpha":
            all_keys = sorted(keys)
        else:
            all_keys = sorted(
                keys,
                key=lambda k: (-curr_counts.get(k, 0), -prev_counts.get(k, 0), k),
            )

    def _fmt(v: int | float) -> int | float:
        return float(_to_decimal(v)) if round_decimals is not None else v

    table_rows: list[dict[str, Any]] = []
    for k in all_keys:
        pv = _fmt(prev_counts.get(k, 0))
        cv = _fmt(curr_counts.get(k, 0))
        delta = float(_to_decimal(cv) - _to_decimal(pv)) if round_decimals is not None else (cv - pv)
        pct = round((delta / pv) * 100, 1) if pv > 0 else (100.0 if cv > 0 else 0.0)
        row = {
            "label": k,
            "prev": pv,
            "curr": cv,
            "delta": delta,
            "delta_pct": pct,
        }
        if extra_col_fn:
            row.update(extra_col_fn(k))
        table_rows.append(row)

    prev_total_fmt = _fmt(prev_total)
    curr_total_fmt = _fmt(curr_total)
    total_delta = (
        float(_to_decimal(curr_total_fmt) - _to_decimal(prev_total_fmt))
        if round_decimals is not None
        else (curr_total_fmt - prev_total_fmt)
    )
    total_pct = round((total_delta / prev_total_fmt) * 100, 1) if prev_total_fmt > 0 else 0.0

    return {
        "labels": [r["label"] for r in table_rows],
        "prev_values": [r["prev"] for r in table_rows],
        "curr_values": [r["curr"] for r in table_rows],
        "rows": table_rows,
        "prev_total": prev_total_fmt,
        "curr_total": curr_total_fmt,
        "total_delta": total_delta,
        "total_delta_pct": total_pct,
    }


ESTADO_GENERAL_SEVERITY = {
    "Sin informe de estado": 0,
    "En cumplimiento": 1,
    "En precaución": 2,
    "En incumplimiento": 3,
}


def _parse_date_safe(raw: Any) -> dt.date | None:
    """Parse YYYY-MM-DD or DD/MM/YYYY date strings into a date object."""
    if not raw:
        return None
    txt = str(raw).strip()
    if not txt:
        return None
    head = txt[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(head, fmt).date()
        except ValueError:
            continue
    return None


def _clean_pulso_desc(raw: Any) -> str:
    """Normalize line endings and collapse excessive blank lines in descriptions."""
    if not raw:
        return ""
    txt = str(raw).replace("\r\n", "\n").replace("\r", "\n").strip()
    return re.sub(r"\n{3,}", "\n\n", txt)


def _extract_pulso_valor(row: dict[str, Any]) -> list[dict[str, str]]:
    """Build the 5-row Pulso de Valor breakdown for a single project row."""
    return [
        {
            "tipo": axis_label,
            "color": str(row.get(color_col) or "").strip(),
            "descripcion": _clean_pulso_desc(row.get(desc_col)),
        }
        for axis_label, color_col, desc_col in PULSO_VALOR_AXES
    ]


MIN_DESC_GENERAL_CHARS = 100
_PLACEHOLDER_DESC_TEXTS = {
    "", "n/a", "na", "-", "--", "—", "ninguna", "ninguno",
    "sin descripcion", "sin descripción", "no aplica",
}


def _clean_desc_len(text: Any) -> int:
    """Return normalized character count of Descripción General, treating placeholders as 0."""
    cleaned = " ".join(str(text or "").split())
    if cleaned.lower() in _PLACEHOLDER_DESC_TEXTS:
        return 0
    return len(cleaned)


def _estado_general_by_project(
    rows: list[dict[str, Any]],
    ref_fecha_corte: str | None = None,
    include_pulso: bool = False,
) -> dict[str, dict[str, Any]]:
    """Build distinct project map resolving Estado General (preferring higher severity on duplicates)."""
    ref_date = _parse_date_safe(ref_fecha_corte)
    by_project: dict[str, dict[str, Any]] = {}
    for r in rows:
        proj = r.get("proyecto")
        if not proj:
            continue
        raw_eg = r.get("estado_general") or ""
        label = ESTADO_GENERAL_LABELS.get(raw_eg, raw_eg or "Sin informe de estado")
        sev = ESTADO_GENERAL_SEVERITY.get(label, 1)
        parsed_inf = _parse_date_safe(r.get("fecha_ultimo_informe"))
        row_desc_len = _clean_desc_len(r.get("Descripción General"))
        row_ac_csm = sorted(sp for sp, val in (r.get("ac_csm") or {}).items() if val)
        existing = by_project.get(proj)
        if existing is not None:
            prev_inf = existing.get("_parsed_informe")
            if parsed_inf and (prev_inf is None or parsed_inf > prev_inf):
                existing["_parsed_informe"] = parsed_inf
            if row_desc_len > existing.get("desc_general_len", 0):
                existing["desc_general_len"] = row_desc_len
            if row_ac_csm:
                existing["ac_csm"] = sorted(set(existing.get("ac_csm") or []) | set(row_ac_csm))
            prev_sev = ESTADO_GENERAL_SEVERITY.get(existing["estado_general"], 1)
            if sev <= prev_sev:
                continue
            parsed_inf = existing.get("_parsed_informe") or parsed_inf
            row_desc_len = max(row_desc_len, existing.get("desc_general_len", 0))
            row_ac_csm = existing.get("ac_csm") or row_ac_csm
        pais_iso2, pais_iso3 = resolve_country_codes(r.get("area_geografica"))
        entry: dict[str, Any] = {
            "proyecto": proj,
            "pais": (r.get("area_geografica") or "").strip(),
            "pais_iso2": pais_iso2,
            "pais_iso3": pais_iso3,
            "cliente": r.get("cliente") or "",
            "segmento": (r.get("tipo_cliente") or "").strip(),
            "tipo_trabajo": r.get("tipo_trabajo") or "",
            "tipo_contratacion": (r.get("tipo_contratacion") or "").strip(),
            "embajador": (r.get("embajador") or "").strip(),
            "responsable_funcional": (r.get("responsable_funcional") or "").strip(),
            "ac_csm": row_ac_csm,
            "estado_inversion": (r.get("estado") or "").strip(),
            "estado_general": label,
            "project_manager": r.get("project_manager") or "",
            "categoria": r.get("categoria") or "",
            "desc_general_len": row_desc_len,
            "_parsed_informe": parsed_inf,
        }
        if include_pulso:
            entry["pulso_valor"] = _extract_pulso_valor(r)
        by_project[proj] = entry

    for item in by_project.values():
        inf_date = item.pop("_parsed_informe", None)
        if inf_date is not None:
            item["fecha_ultimo_informe"] = inf_date.isoformat()
            if ref_date is not None:
                dias = (ref_date - inf_date).days
                item["dias_ultimo_informe"] = dias
                item["informe_estado"] = "vencido" if dias > 31 else "al_dia"
            else:
                item["dias_ultimo_informe"] = None
                item["informe_estado"] = "al_dia"
        else:
            item["fecha_ultimo_informe"] = None
            item["dias_ultimo_informe"] = None
            item["informe_estado"] = "sin_fecha"

    return by_project


def _informe_aplica(
    est_prev: str | None,
    est_curr: str | None,
    has_prev: bool,
) -> bool:
    """Return True when 31-day report tracking applies: Ejecutando, or Ejecutando -> Cerrado / En Espera."""
    curr = (est_curr or "").strip()
    prev = (est_prev or "").strip()
    if curr == "Ejecutando":
        return True
    if has_prev and prev == "Ejecutando" and curr in ("Cerrado", "En Espera"):
        return True
    return False


def _apply_informe_eligibility(
    item: dict[str, Any],
    est_prev: str | None,
    est_curr: str | None,
    has_prev: bool,
) -> dict[str, Any]:
    """Attach informe_aplica and evaluate 31-day + 100-char Descripción General status."""
    aplica = _informe_aplica(est_prev, est_curr, has_prev)
    item["informe_aplica"] = aplica
    desc_len = int(item.get("desc_general_len") or 0)
    if aplica:
        item["desc_general_estado"] = "clara" if desc_len >= MIN_DESC_GENERAL_CHARS else "imprecisa"
    else:
        item["informe_estado"] = "no_aplica"
        item["dias_ultimo_informe"] = None
        item["desc_general_estado"] = "no_aplica"
    return item


def _compute_cambio_meta(
    prev_eg: str | None,
    curr_eg: str,
    has_prev: bool,
    present_in_prev: bool,
) -> tuple[str | None, str, str]:
    """Compute Estado General transition metadata between prev and curr."""
    if not has_prev:
        return None, "sin_anterior", ""
    if not present_in_prev or prev_eg is None:
        return "No presente", "nuevo", "—"
    if prev_eg == curr_eg:
        return prev_eg, "sin_cambio", "➖ Sin cambio"
    prev_rank = ESTADO_GENERAL_RANK.get(prev_eg, 99)
    curr_rank = ESTADO_GENERAL_RANK.get(curr_eg, 99)
    if prev_rank < 3 and curr_rank < 3:
        if curr_rank < prev_rank:
            return prev_eg, "mejoro", "↗ Mejoró"
        return prev_eg, "empeoro", "↘ Empeoró"
    return prev_eg, "cambio", "🚦 Cambió"


def _estado_general_detail(
    curr_rows: list[dict[str, Any]],
    prev_rows: list[dict[str, Any]] | None = None,
    has_prev: bool = False,
    curr_fecha_corte: str | None = None,
    curr_all_rows: list[dict[str, Any]] | None = None,
    prev_all_rows: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Build unified comparative Estado General detail across curr and prev periods."""
    curr_map = _estado_general_by_project(
        curr_rows, ref_fecha_corte=curr_fecha_corte, include_pulso=True
    )
    prev_map = (
        _estado_general_by_project(prev_rows or [], ref_fecha_corte=curr_fecha_corte)
        if has_prev
        else {}
    )

    if curr_all_rows is not None:
        curr_all_inv_map = _estado_general_by_project(
            curr_all_rows, ref_fecha_corte=curr_fecha_corte, include_pulso=True
        )
    else:
        curr_all_inv_map = curr_map

    if has_prev and prev_all_rows is not None:
        prev_all_inv_map = _estado_general_by_project(
            prev_all_rows, ref_fecha_corte=curr_fecha_corte
        )
    else:
        prev_all_inv_map = prev_map

    items: list[dict[str, Any]] = []
    for proj, item in curr_map.items():
        curr_eg = item["estado_general"]
        prev_eg, cambio, cambio_label = _compute_cambio_meta(
            prev_map[proj]["estado_general"] if proj in prev_map else None,
            curr_eg,
            has_prev=has_prev,
            present_in_prev=(proj in prev_map),
        )
        est_curr = item.get("estado_inversion") or ""
        if has_prev:
            est_prev = (
                prev_all_inv_map[proj].get("estado_inversion") or "Sin estado"
                if proj in prev_all_inv_map
                else "No presente"
            )
        else:
            est_prev = None

        items.append(
            _apply_informe_eligibility(
                {
                    **item,
                    "estado_anterior": prev_eg,
                    "cambio": cambio,
                    "cambio_label": cambio_label,
                    "estado_inv_anterior": est_prev,
                    "estado_inv_actual": est_curr,
                },
                est_prev,
                est_curr,
                has_prev,
            )
        )

    items.sort(
        key=lambda row: (
            ESTADO_GENERAL_RANK.get(row["estado_general"], 99),
            row["cliente"].lower(),
            row["proyecto"].lower(),
        )
    )

    salieron: list[dict[str, Any]] = []
    if has_prev:
        for proj, prev_item in prev_map.items():
            if proj in curr_map:
                continue
            est_prev = prev_item.get("estado_inversion") or "Sin estado"
            est_curr = (
                curr_all_inv_map[proj].get("estado_inversion") or "Sin estado"
                if proj in curr_all_inv_map
                else "No presente"
            )
            curr_ref = curr_all_inv_map.get(proj)
            src_inf = curr_ref if curr_ref is not None else prev_item
            salieron.append(
                _apply_informe_eligibility(
                    {
                        "proyecto": proj,
                        "pais": prev_item.get("pais", ""),
                        "pais_iso2": prev_item.get("pais_iso2", ""),
                        "pais_iso3": prev_item.get("pais_iso3", ""),
                        "cliente": prev_item["cliente"],
                        "segmento": prev_item.get("segmento", ""),
                        "tipo_trabajo": prev_item["tipo_trabajo"],
                        "tipo_contratacion": prev_item.get("tipo_contratacion", ""),
                        "embajador": prev_item.get("embajador", ""),
                        "responsable_funcional": prev_item.get("responsable_funcional", ""),
                        "ac_csm": prev_item.get("ac_csm", []),
                        "estado_anterior": prev_item["estado_general"],
                        "estado_general": "No presente",
                        "cambio": "salio",
                        "cambio_label": "—",
                        "estado_inv_anterior": est_prev,
                        "estado_inv_actual": est_curr,
                        "project_manager": prev_item["project_manager"],
                        "categoria": prev_item["categoria"],
                        "fecha_ultimo_informe": src_inf.get("fecha_ultimo_informe"),
                        "dias_ultimo_informe": src_inf.get("dias_ultimo_informe"),
                        "informe_estado": src_inf.get("informe_estado", "sin_fecha"),
                        "desc_general_len": src_inf.get("desc_general_len", 0),
                    },
                    est_prev,
                    est_curr,
                    True,
                )
            )
        salieron.sort(
            key=lambda row: (
                ESTADO_GENERAL_RANK.get(row["estado_anterior"], 99),
                row["cliente"].lower(),
                row["proyecto"].lower(),
            )
        )

    transiciones_estado: list[dict[str, Any]] = []
    if has_prev:
        for proj in sorted(set(prev_all_inv_map) | set(curr_all_inv_map), key=lambda p: p.lower()):
            prev_it = prev_all_inv_map.get(proj)
            curr_it = curr_all_inv_map.get(proj)
            est_prev = (prev_it.get("estado_inversion") or "Sin estado") if prev_it else "No presente"
            est_curr = (curr_it.get("estado_inversion") or "Sin estado") if curr_it else "No presente"
            if est_prev == est_curr:
                continue

            if curr_it is not None:
                prev_eg, cambio, cambio_label = _compute_cambio_meta(
                    prev_it["estado_general"] if prev_it else None,
                    curr_it["estado_general"],
                    has_prev=True,
                    present_in_prev=(prev_it is not None),
                )
                transiciones_estado.append(
                    _apply_informe_eligibility(
                        {
                            **curr_it,
                            "estado_anterior": prev_eg,
                            "cambio": cambio,
                            "cambio_label": cambio_label,
                            "estado_inv_anterior": est_prev,
                            "estado_inv_actual": est_curr,
                        },
                        est_prev,
                        est_curr,
                        True,
                    )
                )
            elif prev_it is not None:
                transiciones_estado.append(
                    _apply_informe_eligibility(
                        {
                            "proyecto": proj,
                            "pais": prev_it.get("pais", ""),
                            "pais_iso2": prev_it.get("pais_iso2", ""),
                            "pais_iso3": prev_it.get("pais_iso3", ""),
                            "cliente": prev_it["cliente"],
                            "segmento": prev_it.get("segmento", ""),
                            "tipo_trabajo": prev_it["tipo_trabajo"],
                            "tipo_contratacion": prev_it.get("tipo_contratacion", ""),
                            "embajador": prev_it.get("embajador", ""),
                            "responsable_funcional": prev_it.get("responsable_funcional", ""),
                            "ac_csm": prev_it.get("ac_csm", []),
                            "estado_anterior": prev_it["estado_general"],
                            "estado_general": "No presente",
                            "cambio": "salio",
                            "cambio_label": "—",
                            "estado_inv_anterior": est_prev,
                            "estado_inv_actual": "No presente",
                            "project_manager": prev_it["project_manager"],
                            "categoria": prev_it["categoria"],
                            "fecha_ultimo_informe": prev_it.get("fecha_ultimo_informe"),
                            "dias_ultimo_informe": prev_it.get("dias_ultimo_informe"),
                            "informe_estado": prev_it.get("informe_estado", "sin_fecha"),
                            "desc_general_len": prev_it.get("desc_general_len", 0),
                        },
                        est_prev,
                        "No presente",
                        True,
                    )
                )
        transiciones_estado.sort(
            key=lambda row: (
                row["cliente"].lower(),
                row["proyecto"].lower(),
            )
        )

    all_estado_items: list[dict[str, Any]] = []
    for proj, item in curr_all_inv_map.items():
        prev_it = prev_all_inv_map.get(proj) if has_prev else None
        prev_eg, cambio, cambio_label = _compute_cambio_meta(
            prev_it["estado_general"] if prev_it else None,
            item["estado_general"],
            has_prev=has_prev,
            present_in_prev=(prev_it is not None),
        )
        est_curr = item.get("estado_inversion") or ""
        est_prev = (
            (prev_it.get("estado_inversion") or "Sin estado")
            if prev_it
            else ("No presente" if has_prev else None)
        )
        all_estado_items.append(
            _apply_informe_eligibility(
                {
                    **item,
                    "estado_anterior": prev_eg,
                    "cambio": cambio,
                    "cambio_label": cambio_label,
                    "estado_inv_anterior": est_prev,
                    "estado_inv_actual": est_curr,
                },
                est_prev,
                est_curr,
                has_prev,
            )
        )
    all_estado_items.sort(
        key=lambda row: (
            ESTADO_GENERAL_RANK.get(row["estado_general"], 99),
            row["cliente"].lower(),
            row["proyecto"].lower(),
        )
    )

    return {
        "has_prev": has_prev,
        "items": items,
        "salieron": salieron,
        "transiciones_estado": transiciones_estado,
        "all_estado_items": all_estado_items,
    }


def _valor_agregado_counts(
    rows: list[dict[str, Any]],
    specialists: list[str],
) -> tuple[dict[str, int], int, list[dict[str, Any]]]:
    """Count distinct projects per AC/CSM specialist column plus project matrix."""
    counts: dict[str, set[str]] = {sp: set() for sp in specialists}
    matrix_map: dict[str, set[str]] = defaultdict(set)
    overall: set[str] = set()

    for r in rows:
        proj = r.get("proyecto")
        if not proj:
            continue
        assigned = r.get("ac_csm") or {}
        has_any = False
        for sp, val in assigned.items():
            if val:
                counts.setdefault(sp, set()).add(proj)
                matrix_map[proj].add(sp)
                has_any = True
        if has_any:
            overall.add(proj)

    matrix_rows = [
        {
            "proyecto": proj,
            "especialistas": sorted(sps),
            "asignaciones": {sp: (1 if sp in sps else 0) for sp in specialists},
        }
        for proj, sps in sorted(matrix_map.items())
    ]
    return {sp: len(s) for sp, s in counts.items()}, len(overall), matrix_rows


GRANULARITY_META: dict[str, tuple[str, str, str]] = {
    "personalizada": ("periodo", "periodos", "Personalizada"),
    "semanal": ("semana", "semanas", "Semanal"),
    "quincenal": ("quincena", "quincenas", "Quincenal"),
    "mensual": ("mes", "meses", "Mensual"),
    "bimestral": ("bimestre", "bimestres", "Bimestral"),
    "trimestral": ("trimestre", "trimestres", "Trimestral"),
    "cuatrimestral": ("cuatrimestre", "cuatrimestres", "Cuatrimestral"),
    "semestral": ("semestre", "semestres", "Semestral"),
    "anual": ("año", "años", "Anual"),
}


def _aggregate_esfuerzo_by_project(rows: list[dict[str, Any]]) -> dict[tuple[str, str], dict[str, Any]]:
    """Aggregate Horas APP3 (Esfuerzo Invertido) and Presupuesto per (proyecto, cliente)."""
    by_key: dict[tuple[str, str], dict[str, Any]] = {}
    for r in rows:
        proj = (r.get("proyecto") or "").strip()
        if not proj:
            continue
        cli = (r.get("cliente") or "").strip()
        key = (proj, cli)
        horas = _to_decimal(r.get("horas_app3"))
        presup = _to_decimal(r.get("presupuesto"))
        existing = by_key.get(key)
        if existing is None:
            pais_iso2, pais_iso3 = resolve_country_codes(r.get("area_geografica"))
            by_key[key] = {
                "proyecto": proj,
                "cliente": cli,
                "pais": (r.get("area_geografica") or "").strip(),
                "pais_iso2": pais_iso2,
                "pais_iso3": pais_iso3,
                "segmento": (r.get("tipo_cliente") or "").strip(),
                "categoria": (r.get("categoria") or "").strip(),
                "tipo_trabajo": (r.get("tipo_trabajo") or "").strip(),
                "tipo_contratacion": (r.get("tipo_contratacion") or "").strip(),
                "embajador": (r.get("embajador") or "").strip(),
                "responsable_funcional": (r.get("responsable_funcional") or "").strip(),
                "project_manager": (r.get("project_manager") or "").strip(),
                "estado": (r.get("estado") or "").strip(),
                "ac_csm": sorted(sp for sp, val in (r.get("ac_csm") or {}).items() if val),
                "horas_app3": float(horas),
                "presupuesto": float(presup),
            }
        else:
            existing["horas_app3"] = float(_to_decimal(existing["horas_app3"]) + horas)
            existing["presupuesto"] = float(_to_decimal(existing["presupuesto"]) + presup)
            if r.get("estado") and r.get("estado") not in existing["estado"]:
                existing["estado"] = f"{existing['estado']}, {r['estado']}" if existing["estado"] else r["estado"]
    return by_key


def _summarize_esfuerzo_group(items: list[dict[str, Any]]) -> dict[str, Any]:
    """Build sorted ranking and summary stats for a Proyectos or Servicios slice."""
    items_sorted = sorted(
        items,
        key=lambda x: (-x["delta_horas"], -x["horas_curr"], x["proyecto"].lower()),
    )
    total_inc_pos = float(sum((_to_decimal(x["delta_horas"]) for x in items_sorted if x["delta_horas"] > 0), Decimal("0")))
    for idx, item in enumerate(items_sorted):
        item["rank"] = idx + 1
        item["en_top_10"] = idx < 10 and item["delta_horas"] > 0
        item["pct_del_incremento"] = (
            round((item["delta_horas"] / total_inc_pos) * 100, 1)
            if item["delta_horas"] > 0 and total_inc_pos > 0
            else 0.0
        )

    return {
        "items": items_sorted,
        "total_count": len(items_sorted),
        "con_incremento_count": sum(1 for x in items_sorted if x["delta_horas"] > 0),
        "sin_incremento_count": sum(1 for x in items_sorted if x["delta_horas"] == 0),
        "decremento_count": sum(1 for x in items_sorted if x["delta_horas"] < 0),
        "total_delta_horas": float(sum((_to_decimal(x["delta_horas"]) for x in items_sorted), Decimal("0"))),
        "total_incremento_positivo": total_inc_pos,
        "total_horas_prev": float(sum((_to_decimal(x["horas_prev"]) for x in items_sorted), Decimal("0"))),
        "total_horas_curr": float(sum((_to_decimal(x["horas_curr"]) for x in items_sorted), Decimal("0"))),
    }


def _build_esfuerzo_invertido_view(
    *,
    c_rows: list[dict[str, Any]],
    p_rows: list[dict[str, Any]],
    prev_all_filtered_portafolio: list[dict[str, Any]],
    has_prev: bool,
    mode: str,
    prev_period: dict[str, Any] | None,
    curr_period: dict[str, Any],
) -> dict[str, Any]:
    """Build View 19 payload: Esfuerzo Invertido (Horas APP3) split by Proyecto vs Servicio."""
    unit_singular, unit_plural, mode_label = GRANULARITY_META.get(
        mode, ("periodo", "periodos", mode.capitalize())
    )
    prev_fecha = prev_period.get("fecha_corte") if prev_period else None
    curr_fecha = curr_period.get("fecha_corte")
    prev_d = _parse_date_safe(prev_fecha)
    curr_d = _parse_date_safe(curr_fecha)
    dias_entre = (curr_d - prev_d).days if (prev_d and curr_d) else None

    periodo_info = {
        "mode": mode,
        "mode_label": mode_label,
        "unit_singular": unit_singular,
        "unit_plural": unit_plural,
        "prev_fecha": prev_fecha,
        "curr_fecha": curr_fecha,
        "dias_entre_cortes": dias_entre,
        "has_prev": has_prev,
    }

    curr_map = _aggregate_esfuerzo_by_project(c_rows)
    if not has_prev:
        acum_proy: list[dict[str, Any]] = []
        acum_serv: list[dict[str, Any]] = []
        for entry in curr_map.values():
            h_curr_dec = _to_decimal(entry["horas_app3"])
            presup_dec = _to_decimal(entry["presupuesto"])
            h_curr = float(h_curr_dec)
            presup = float(presup_dec)
            pct_presup = round((h_curr / presup) * 100, 1) if presup > 0 else None
            horas_rest = float(presup_dec - h_curr_dec) if presup > 0 else None
            row_item = {
                **entry,
                "horas_prev": 0.0,
                "horas_curr": h_curr,
                "delta_horas": h_curr,
                "presupuesto": presup,
                "pct_presupuesto": pct_presup,
                "horas_restantes": horas_rest,
                "periodos_restantes": None,
                "en_top_10": False,
                "pct_del_incremento": 0.0,
            }
            if entry["tipo_trabajo"] == "Proyecto":
                acum_proy.append(row_item)
            elif entry["tipo_trabajo"] == "Servicio":
                acum_serv.append(row_item)
        return {
            "has_prev": False,
            "periodo_info": periodo_info,
            "proyectos": _summarize_esfuerzo_group(acum_proy),
            "servicios": _summarize_esfuerzo_group(acum_serv),
            "sin_base_previa": {"proyectos": [], "servicios": [], "total": 0},
        }

    prev_map = _aggregate_esfuerzo_by_project(p_rows)
    prev_all_map = _aggregate_esfuerzo_by_project(prev_all_filtered_portafolio)

    proy_items: list[dict[str, Any]] = []
    serv_items: list[dict[str, Any]] = []
    new_proy: list[dict[str, Any]] = []
    new_serv: list[dict[str, Any]] = []

    for key, curr_entry in curr_map.items():
        h_curr_dec = _to_decimal(curr_entry["horas_app3"])
        presup_dec = _to_decimal(curr_entry["presupuesto"])
        h_curr = float(h_curr_dec)
        presup = float(presup_dec)
        pct_presup = round((h_curr / presup) * 100, 1) if presup > 0 else None
        prev_entry = prev_map.get(key)

        if prev_entry is None:
            prev_unfiltered = prev_all_map.get(key)
            if prev_unfiltered is not None:
                motivo = f"Ingreso al filtro ({prev_unfiltered.get('estado') or 'Sin estado'} → {curr_entry.get('estado') or 'Sin estado'})"
                h_prev_ref = float(_to_decimal(prev_unfiltered["horas_app3"]))
            else:
                motivo = "Nuevo en el corte"
                h_prev_ref = 0.0

            new_item = {
                **curr_entry,
                "horas_curr": h_curr,
                "horas_prev_ref": h_prev_ref,
                "presupuesto": presup,
                "pct_presupuesto": pct_presup,
                "motivo": motivo,
            }
            if curr_entry["tipo_trabajo"] == "Proyecto":
                new_proy.append(new_item)
            elif curr_entry["tipo_trabajo"] == "Servicio":
                new_serv.append(new_item)
            continue

        h_prev_dec = _to_decimal(prev_entry["horas_app3"])
        h_prev = float(h_prev_dec)
        delta_h_dec = h_curr_dec - h_prev_dec
        delta_h = float(delta_h_dec)
        horas_rest: float | None = float(presup_dec - h_curr_dec) if presup > 0 else None
        periodos_rest: float | None = None
        if presup > 0 and delta_h > 0:
            restante = presup - h_curr
            periodos_rest = round(restante / delta_h, 1) if restante > 0 else 0.0

        item = {
            **curr_entry,
            "horas_prev": h_prev,
            "horas_curr": h_curr,
            "delta_horas": delta_h,
            "presupuesto": presup,
            "pct_presupuesto": pct_presup,
            "horas_restantes": horas_rest,
            "periodos_restantes": periodos_rest,
        }
        if curr_entry["tipo_trabajo"] == "Proyecto":
            proy_items.append(item)
        elif curr_entry["tipo_trabajo"] == "Servicio":
            serv_items.append(item)

    new_proy.sort(key=lambda x: (-x["horas_curr"], x["proyecto"].lower()))
    new_serv.sort(key=lambda x: (-x["horas_curr"], x["proyecto"].lower()))

    return {
        "has_prev": True,
        "periodo_info": periodo_info,
        "proyectos": _summarize_esfuerzo_group(proy_items),
        "servicios": _summarize_esfuerzo_group(serv_items),
        "sin_base_previa": {
            "proyectos": new_proy,
            "servicios": new_serv,
            "total": len(new_proy) + len(new_serv),
        },
    }


def _resolve_periods(
    cortes: list[dict[str, Any]],
    mode: str = "personalizada",
    prev_key: str | None = None,
    curr_key: str | None = None,
) -> tuple[list[dict[str, Any]], dict[str, Any] | None, dict[str, Any] | None]:
    """Resolve available periods plus active current and previous comparison periods."""
    periods = select_periods(cortes, mode=mode)
    if not periods:
        return [], None, None

    period_by_key = {p["key"]: p for p in periods}
    curr_period = period_by_key.get(curr_key or "") or periods[-1]

    if prev_key == "__NONE__":
        prev_period = None
    elif prev_key and prev_key in period_by_key:
        prev_period = period_by_key[prev_key]
    else:
        curr_idx = periods.index(curr_period)
        prev_period = periods[curr_idx - 1] if curr_idx > 0 else None

    return periods, prev_period, curr_period


def build_dashboard_payload(
    *,
    mode: str = "personalizada",
    prev_key: str | None = None,
    curr_key: str | None = None,
    estado: str | list[str] | tuple[str, ...] | None = "__ALL__",
    tipo_trabajo_override: str = "__ALL__",
    portafolio: str | list[str] | tuple[str, ...] | set[str] | None = "__ALL__",
    db_path: Path | None = None,
) -> dict[str, Any]:
    """Compute full comparison payload for all 12 Excel-aligned views."""
    cortes = list_cortes(db_path)
    periods, prev_period, curr_period = _resolve_periods(
        cortes, mode=mode, prev_key=prev_key, curr_key=curr_key
    )

    if not periods or curr_period is None:
        return {"has_data": False, "periods": [], "cortes": cortes}

    curr_all = _load_corte_rows(curr_period["corte_id"], db_path)
    prev_all = _load_corte_rows(prev_period["corte_id"], db_path) if prev_period else []

    # Collect available filter values across compared cuts
    estados_disp = sorted({r["estado"] for r in (curr_all + prev_all) if r.get("estado")})
    estado_display, selected_estados = _normalize_estado_param(estado)
    if selected_estados is None:
        estados_seleccionados = list(estados_disp)
    else:
        estados_seleccionados = selected_estados

    portafolio_display, selected_portafolios = _normalize_portafolio_param(portafolio)
    portafolios_seleccionados = (
        list(PORTAFOLIO_KEYS) if selected_portafolios is None else selected_portafolios
    )

    normalized_tipo = (
        "__ALL__"
        if tipo_trabajo_override in ("__DEFAULT__", "__ALL__", "")
        else tipo_trabajo_override
    )

    def apply_filters(rows: list[dict[str, Any]], default_tipo: str = "__ALL__") -> list[dict[str, Any]]:
        eff_tipo = default_tipo if normalized_tipo == "__ALL__" else normalized_tipo
        return _filter_rows(rows, estado, eff_tipo, portafolio)

    # 1. PAIS (Clientes por País)
    p_rows, c_rows = apply_filters(prev_all), apply_filters(curr_all)
    pais_p, pais_pt = _distinct_pivot(p_rows, "area_geografica", "cliente")
    pais_c, pais_ct = _distinct_pivot(c_rows, "area_geografica", "cliente")
    v_pais = _merge_comparison(
        pais_p,
        pais_c,
        pais_pt,
        pais_ct,
        extra_col_fn=lambda k: {
            "iso3": COUNTRY_ISO3.get(k, ""),
            "iso2": resolve_country_iso2(k),
        },
    )

    # 2. SPP PAIS (Proyectos/Servicios por País)
    spp_pais_p, spp_pais_pt = _distinct_pivot(p_rows, "area_geografica", "proyecto")
    spp_pais_c, spp_pais_ct = _distinct_pivot(c_rows, "area_geografica", "proyecto")
    v_spp_pais = _merge_comparison(
        spp_pais_p,
        spp_pais_c,
        spp_pais_pt,
        spp_pais_ct,
        extra_col_fn=lambda k: {
            "iso3": COUNTRY_ISO3.get(k, ""),
            "iso2": resolve_country_iso2(k),
        },
    )

    # 3. SEGMENTOS (Clientes por Tipo de Cliente)
    seg_p, seg_pt = _distinct_pivot(p_rows, "tipo_cliente", "cliente")
    seg_c, seg_ct = _distinct_pivot(c_rows, "tipo_cliente", "cliente")
    v_segmentos = _merge_comparison(seg_p, seg_c, seg_pt, seg_ct)

    # 4. TIPO DE CONTRATACION (SPP count + Esfuerzo Invertido en horas)
    tc_p, tc_pt = _distinct_pivot(p_rows, "tipo_contratacion", "proyecto")
    tc_c, tc_ct = _distinct_pivot(c_rows, "tipo_contratacion", "proyecto")
    tc_esf_p, tc_esf_pt = _sum_pivot(p_rows, "tipo_contratacion", "horas_app3")
    tc_esf_c, tc_esf_ct = _sum_pivot(c_rows, "tipo_contratacion", "horas_app3")
    v_tc_esfuerzo = _merge_comparison(
        tc_esf_p, tc_esf_c, tc_esf_pt, tc_esf_ct, round_decimals=2
    )
    esf_row_by_label = {r["label"]: r for r in v_tc_esfuerzo["rows"]}
    v_tipo_contratacion = _merge_comparison(
        tc_p,
        tc_c,
        tc_pt,
        tc_ct,
        extra_col_fn=lambda k: {
            "esfuerzo_prev": esf_row_by_label.get(k, {}).get("prev", 0.0),
            "esfuerzo_curr": esf_row_by_label.get(k, {}).get("curr", 0.0),
            "esfuerzo_delta": esf_row_by_label.get(k, {}).get("delta", 0.0),
            "esfuerzo_delta_pct": esf_row_by_label.get(k, {}).get("delta_pct", 0.0),
        },
    )
    v_tipo_contratacion["esfuerzo"] = v_tc_esfuerzo

    # 5. CATEGORIAS (Categorías distintas por Cliente)
    cat_p, cat_pt = _distinct_pivot(p_rows, "cliente", "categoria")
    cat_c, cat_ct = _distinct_pivot(c_rows, "cliente", "categoria")
    v_categorias = _merge_comparison(cat_p, cat_c, cat_pt, cat_ct)

    # 6. CLIENTES (Clientes distintos por Categoría)
    cli_p, cli_pt = _distinct_pivot(p_rows, "categoria", "cliente")
    cli_c, cli_ct = _distinct_pivot(c_rows, "categoria", "cliente")
    v_clientes = _merge_comparison(cli_p, cli_c, cli_pt, cli_ct)

    # Helper for split Proyecto / Servicio views (7, 8, 9, 10)
    def split_proyecto_servicio(group_field: str) -> dict[str, Any]:
        p_proy = apply_filters(prev_all, "Proyecto")
        c_proy = apply_filters(curr_all, "Proyecto")
        p_serv = apply_filters(prev_all, "Servicio")
        c_serv = apply_filters(curr_all, "Servicio")

        gp_p, gp_pt = _distinct_pivot(p_proy, group_field, "proyecto")
        gp_c, gp_ct = _distinct_pivot(c_proy, group_field, "proyecto")
        gs_p, gs_pt = _distinct_pivot(p_serv, group_field, "proyecto")
        gs_c, gs_ct = _distinct_pivot(c_serv, group_field, "proyecto")

        return {
            "proyectos": _merge_comparison(gp_p, gp_c, gp_pt, gp_ct),
            "servicios": _merge_comparison(gs_p, gs_c, gs_pt, gs_ct),
        }

    # 7. SPP CATEGORIAS
    v_spp_categorias = split_proyecto_servicio("categoria")
    # 8. EMBAJADORES
    v_embajadores = split_proyecto_servicio("embajador")
    # 9. RESPONSABLES FUNCIONALES
    v_responsables = split_proyecto_servicio("responsable_funcional")
    # 10. LIDERES DE PROYECTOS (Project Manager)
    v_lideres = split_proyecto_servicio("project_manager")

    # 11. VALOR AGREGADO (dynamic AC / CSM columns)
    corte_map = {c["id"]: c for c in cortes}
    curr_cols = corte_map.get(curr_period["corte_id"], {}).get("ac_csm_cols", [])
    prev_cols = (
        corte_map.get(prev_period["corte_id"], {}).get("ac_csm_cols", [])
        if prev_period
        else []
    )
    all_specialists = sorted(
        set(curr_cols)
        | set(prev_cols)
        | {sp for r in (curr_all + prev_all) for sp in (r.get("ac_csm") or {}).keys()}
    )

    p_proy_va = apply_filters(prev_all, "Proyecto")
    c_proy_va = apply_filters(curr_all, "Proyecto")
    p_serv_va = apply_filters(prev_all, "Servicio")
    c_serv_va = apply_filters(curr_all, "Servicio")

    vap_p, vap_pt, _ = _valor_agregado_counts(p_proy_va, all_specialists)
    vap_c, vap_ct, vap_matrix_curr = _valor_agregado_counts(c_proy_va, all_specialists)
    vas_p, vas_pt, _ = _valor_agregado_counts(p_serv_va, all_specialists)
    vas_c, vas_ct, vas_matrix_curr = _valor_agregado_counts(c_serv_va, all_specialists)

    v_valor_agregado = {
        "specialists": all_specialists,
        "proyectos": _merge_comparison(vap_p, vap_c, vap_pt, vap_ct),
        "servicios": _merge_comparison(vas_p, vas_c, vas_pt, vas_ct),
        "detalle_proyectos_actual": vap_matrix_curr,
        "detalle_servicios_actual": vas_matrix_curr,
    }

    # 12. ESTADO GENERAL (mapped N/M/H/blank) + Estado de inversión (unfiltered by Estado)
    eg_p, eg_pt = _distinct_pivot(
        p_rows,
        "estado_general",
        "proyecto",
        label_mapper=ESTADO_GENERAL_LABELS,
        include_blank_group=True,
    )
    eg_c, eg_ct = _distinct_pivot(
        c_rows,
        "estado_general",
        "proyecto",
        label_mapper=ESTADO_GENERAL_LABELS,
        include_blank_group=True,
    )
    v_estado_general = _merge_comparison(
        eg_p, eg_c, eg_pt, eg_ct, fixed_order=ESTADO_GENERAL_ORDER
    )

    eff_tipo_all = normalized_tipo
    est_p_rows = _filter_rows(prev_all, "__ALL__", eff_tipo_all, portafolio)
    est_c_rows = _filter_rows(curr_all, "__ALL__", eff_tipo_all, portafolio)
    ei_p, ei_pt = _distinct_pivot(est_p_rows, "estado", "proyecto")
    ei_c, ei_ct = _distinct_pivot(est_c_rows, "estado", "proyecto")
    v_estado_inversion = _merge_comparison(ei_p, ei_c, ei_pt, ei_ct)

    v_estado_general_detalle = _estado_general_detail(
        c_rows,
        p_rows,
        has_prev=(prev_period is not None),
        curr_fecha_corte=curr_period.get("fecha_corte"),
        curr_all_rows=est_c_rows,
        prev_all_rows=est_p_rows,
    )

    # 13 / Vista 19. ESFUERZO INVERTIDO POR PERIODO (Proyectos vs Servicios + Ingresos sin base previa)
    v_esfuerzo_invertido = _build_esfuerzo_invertido_view(
        c_rows=c_rows,
        p_rows=p_rows,
        prev_all_filtered_portafolio=est_p_rows,
        has_prev=(prev_period is not None),
        mode=mode,
        prev_period=prev_period,
        curr_period=curr_period,
    )

    cumplimiento_curr = eg_c.get("En cumplimiento", 0)
    cumplimiento_pct = round((cumplimiento_curr / eg_ct) * 100, 1) if eg_ct > 0 else 0.0

    tipo_counts, _ = _distinct_pivot(c_rows, "tipo_trabajo", "proyecto")
    spp_proyectos = tipo_counts.get("Proyecto", 0)
    spp_servicios = tipo_counts.get("Servicio", 0)
    spp_split_total = spp_proyectos + spp_servicios
    spp_proyectos_pct = round((spp_proyectos / spp_split_total) * 100, 1) if spp_split_total > 0 else 0.0
    spp_servicios_pct = (
        round(100.0 - spp_proyectos_pct, 1) if spp_split_total > 0 and spp_servicios > 0 else 0.0
    )

    return {
        "has_data": True,
        "mode": mode,
        "periods": periods,
        "prev_period": prev_period,
        "curr_period": curr_period,
        "filters": {
            "portafolio": portafolio_display,
            "portafolios_seleccionados": portafolios_seleccionados,
            "portafolios_disponibles": list(PORTAFOLIO_OPTIONS),
            "estado": estado_display,
            "estados_seleccionados": estados_seleccionados,
            "tipo_trabajo": normalized_tipo,
            "estados_disponibles": estados_disp,
        },
        "kpis": {
            "clientes_activos": pais_ct,
            "clientes_delta": pais_ct - pais_pt,
            "spp_activos": spp_pais_ct,
            "spp_delta": spp_pais_ct - spp_pais_pt,
            "spp_proyectos": spp_proyectos,
            "spp_servicios": spp_servicios,
            "spp_proyectos_pct": spp_proyectos_pct,
            "spp_servicios_pct": spp_servicios_pct,
            "paises": len([v for v in pais_c.values() if v > 0]),
            "cumplimiento_pct": cumplimiento_pct,
            "en_incumplimiento": eg_c.get("En incumplimiento", 0),
        },
        "views": {
            "pais": v_pais,
            "spp_pais": v_spp_pais,
            "segmentos": v_segmentos,
            "tipo_contratacion": v_tipo_contratacion,
            "categorias": v_categorias,
            "clientes": v_clientes,
            "spp_categorias": v_spp_categorias,
            "embajadores": v_embajadores,
            "responsables_funcionales": v_responsables,
            "lideres_proyectos": v_lideres,
            "valor_agregado": v_valor_agregado,
            "estado_general": {
                "cumplimiento": v_estado_general,
                "estados_inversion": v_estado_inversion,
                "detalle": v_estado_general_detalle,
            },
            "esfuerzo_invertido": v_esfuerzo_invertido,
        },
    }
