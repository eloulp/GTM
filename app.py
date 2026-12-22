"""Flask web server for SybFuture GTM VSA – Inspección de Portafolio."""

from __future__ import annotations

import datetime as dt
import io
import socket
import threading
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory

from analytics import GRANULARITY_MODES, PORTAFOLIO_KEYS, build_dashboard_payload
from db import (
    delete_corte,
    delete_latest_corte,
    get_corte_by_fecha,
    get_survey_links,
    get_survey_url_for_portfolio,
    init_db,
    insert_corte_with_rows,
    list_cortes,
    update_corte_fecha,
    upsert_survey_links,
)
from importer import parse_tabular_bytes
from pptx_exporter import build_pptx_bytes

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"

app = Flask(__name__, static_folder=str(STATIC_DIR), static_url_path="/static")
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB max upload


@app.route("/", methods=["GET"])
def index():
    return send_from_directory(str(STATIC_DIR), "index.html")


@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


@app.route("/api/cortes", methods=["GET"])
def api_list_cortes():
    return jsonify({"cortes": list_cortes()})


@app.route("/api/cortes/preview", methods=["POST"])
def api_preview_corte():
    archivo = request.files.get("archivo")
    if not archivo:
        return jsonify({"detail": "Debes adjuntar un archivo."}), 400
    raw = archivo.read()
    if not raw:
        return jsonify({"detail": "El archivo está vacío."}), 400

    fecha_corte = (request.form.get("fecha_corte") or "").strip()
    sheet_name = request.form.get("sheet_name") or None

    try:
        parsed = parse_tabular_bytes(
            raw, archivo.filename or "datos.csv", sheet_name=sheet_name
        )
    except Exception as exc:
        return jsonify({"detail": f"No se pudo leer el archivo: {exc}"}), 400

    existing = get_corte_by_fecha(fecha_corte) if fecha_corte else None
    cortes = list_cortes()
    prev_cols: set[str] = set(cortes[0]["columnas"]) if cortes else set()
    curr_cols = set(parsed["headers"])

    nuevas_cols = sorted(curr_cols - prev_cols) if prev_cols else []
    ausentes_cols = sorted(prev_cols - curr_cols) if prev_cols else []

    return jsonify(
        {
            "filename": archivo.filename,
            "total_filas": len(parsed["registros"]),
            "total_columnas": len(parsed["headers"]),
            "meta": parsed["meta"],
            "ac_csm_cols": parsed["ac_csm_cols"],
            "missing_required": parsed["missing_required"],
            "nuevas_cols_vs_ultimo": nuevas_cols,
            "ausentes_cols_vs_ultimo": ausentes_cols,
            "fecha_existe": existing is not None,
            "corte_existente": existing,
        }
    )


@app.route("/api/cortes", methods=["POST"])
def api_upload_corte():
    archivo = request.files.get("archivo")
    if not archivo:
        return jsonify({"detail": "Debes adjuntar un archivo."}), 400

    fecha_corte = (request.form.get("fecha_corte") or "").strip()
    if not fecha_corte:
        return jsonify({"detail": "Debes indicar una fecha de corte."}), 400
    try:
        dt.date.fromisoformat(fecha_corte)
    except ValueError:
        return jsonify({"detail": "Formato de fecha inválido (usa YYYY-MM-DD)."}), 400

    reemplazar = (request.form.get("reemplazar") or "").lower() in ("true", "1", "yes", "si")
    sheet_name = request.form.get("sheet_name") or None

    raw = archivo.read()
    if not raw:
        return jsonify({"detail": "El archivo está vacío."}), 400

    try:
        parsed = parse_tabular_bytes(
            raw, archivo.filename or "datos.csv", sheet_name=sheet_name
        )
    except Exception as exc:
        return jsonify({"detail": f"Error al procesar el archivo: {exc}"}), 400

    if parsed["missing_required"]:
        return (
            jsonify(
                {
                    "detail": f"Faltan columnas obligatorias: {', '.join(parsed['missing_required'])}"
                }
            ),
            400,
        )

    now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        corte_id = insert_corte_with_rows(
            fecha_corte=fecha_corte,
            nombre_archivo=archivo.filename or "datos.csv",
            fecha_subida=now_iso,
            columnas=parsed["headers"],
            ac_csm_cols=parsed["ac_csm_cols"],
            registros=parsed["registros"],
            reemplazar=reemplazar,
        )
    except ValueError as exc:
        return jsonify({"detail": str(exc)}), 409

    return jsonify(
        {
            "ok": True,
            "corte_id": corte_id,
            "fecha_corte": fecha_corte,
            "total_filas": len(parsed["registros"]),
            "total_columnas": len(parsed["headers"]),
            "ac_csm_cols": parsed["ac_csm_cols"],
        }
    )


@app.route("/api/cortes/ultimo", methods=["DELETE"])
def api_delete_latest():
    deleted = delete_latest_corte()
    if not deleted:
        return jsonify({"detail": "No hay cortes registrados para eliminar."}), 404
    return jsonify({"ok": True, "deleted": deleted})


@app.route("/api/cortes/<int:corte_id>", methods=["PATCH", "PUT"])
def api_update_corte(corte_id: int):
    payload = request.get_json(silent=True) or {}
    nueva_fecha = (payload.get("fecha_corte") or "").strip()
    if not nueva_fecha:
        return jsonify({"detail": "Debes indicar una fecha de corte."}), 400
    try:
        dt.date.fromisoformat(nueva_fecha)
    except ValueError:
        return jsonify({"detail": "Formato de fecha inválido (usa YYYY-MM-DD)."}), 400

    try:
        updated = update_corte_fecha(corte_id, nueva_fecha)
    except ValueError as exc:
        return jsonify({"detail": str(exc)}), 409

    if not updated:
        return jsonify({"detail": "Corte no encontrado."}), 404
    return jsonify({"ok": True, "corte": updated})


@app.route("/api/cortes/<int:corte_id>", methods=["DELETE"])
def api_delete_corte(corte_id: int):
    deleted = delete_corte(corte_id)
    if not deleted:
        return jsonify({"detail": "Corte no encontrado."}), 404
    return jsonify({"ok": True, "deleted": deleted})


def _parse_dashboard_filter_args() -> tuple[dict[str, object], tuple[str, int] | None]:
    """Validate and extract common dashboard query parameters."""
    mode = request.args.get("mode", "personalizada")
    if mode not in GRANULARITY_MODES:
        return {}, ("Modo inválido.", 400)

    prev_key = request.args.get("prev_key") or None
    curr_key = request.args.get("curr_key") or None
    estado_list = request.args.getlist("estado")
    if not estado_list:
        estado: str | list[str] = "__ALL__"
    elif len(estado_list) == 1:
        estado = estado_list[0]
    else:
        estado = estado_list
    tipo_trabajo_override = request.args.get("tipo_trabajo_override", "__ALL__")
    portafolio_list = request.args.getlist("portafolio")
    allowed_portafolios = set(PORTAFOLIO_KEYS) | {"__ALL__", "__NONE__"}
    if not portafolio_list:
        portafolio: str | list[str] = "__ALL__"
    else:
        parsed_ports: list[str] = []
        for entry in portafolio_list:
            for part in entry.split(","):
                cleaned = part.strip()
                if cleaned:
                    if cleaned not in allowed_portafolios:
                        return {}, ("Portafolio inválido.", 400)
                    parsed_ports.append(cleaned)
        if not parsed_ports:
            portafolio = "__ALL__"
        elif len(parsed_ports) == 1:
            portafolio = parsed_ports[0]
        else:
            portafolio = parsed_ports

    return {
        "mode": mode,
        "prev_key": prev_key,
        "curr_key": curr_key,
        "estado": estado,
        "tipo_trabajo_override": tipo_trabajo_override,
        "portafolio": portafolio,
    }, None


@app.route("/api/dashboard", methods=["GET"])
def api_dashboard():
    kwargs, err = _parse_dashboard_filter_args()
    if err:
        return jsonify({"detail": err[0]}), err[1]
    payload = build_dashboard_payload(**kwargs)  # type: ignore[arg-type]
    return jsonify(payload)


@app.route("/api/survey-links", methods=["GET"])
def api_get_survey_links():
    return jsonify({"links": get_survey_links()})


@app.route("/api/survey-links", methods=["PUT"])
def api_save_survey_links():
    body = request.get_json(silent=True)
    if not body or not isinstance(body, dict):
        return jsonify({"detail": "Solicitud JSON inválida."}), 400
    links_payload = body.get("links") if isinstance(body.get("links"), dict) else body
    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        updated = upsert_survey_links(links_payload, updated_at=now_str)
    except ValueError as exc:
        return jsonify({"detail": str(exc)}), 400
    return jsonify({"status": "ok", "links": updated})


@app.route("/api/export/pptx", methods=["POST"])
def api_export_pptx():
    payload = request.get_json(silent=True)
    if not payload or not isinstance(payload, dict):
        return jsonify({"detail": "Solicitud JSON inválida."}), 400

    if not payload.get("survey_url"):
        raw_port = payload.get("portafolio") or "__ALL__"
        payload = {
            **payload,
            "survey_url": get_survey_url_for_portfolio(raw_port),
        }

    try:
        pptx_bytes = build_pptx_bytes(payload)
    except ValueError as exc:
        return jsonify({"detail": str(exc)}), 400
    except Exception as exc:
        return jsonify({"detail": f"Error al generar PowerPoint: {exc}"}), 500

    raw_name = (payload.get("filename") or "Reporte_GTM").strip()
    safe_name = "".join(ch if ch.isalnum() or ch in ("-", "_", ".") else "_" for ch in raw_name)
    if not safe_name.lower().endswith(".pptx"):
        safe_name = f"{safe_name}.pptx"

    return send_file(
        io.BytesIO(pptx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        as_attachment=True,
        download_name=safe_name,
    )


def _find_open_port(preferred: int = 8050) -> int:
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(("127.0.0.1", port)) != 0:
                return port
    return preferred


def main() -> None:
    import sys

    init_db()
    port = _find_open_port(8050)
    url = f"http://127.0.0.1:{port}"
    print("\n==========================================")
    print(f"  SybFuture GTM VSA – Inspección de Portafolio activo en: {url}")
    print("  Cierra esta ventana para detener el servidor.")
    print("==========================================\n")

    if "--no-browser" not in sys.argv:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    app.run(host="127.0.0.1", port=port, debug=False, threaded=True)


if __name__ == "__main__":
    main()
