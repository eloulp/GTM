"""End-to-end verification against SQLite DB cuts, CSV inputs, analytics, and Flask routes."""

from __future__ import annotations

import csv
import io
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pptx import Presentation

import analytics
import app as web_app
import db
from analytics import build_dashboard_payload
from importer import parse_tabular_bytes


class EvaluadorGTMTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.test_db = Path(self.tmpdir.name) / "test.db"
        db.init_db(self.test_db)
        self._orig_db = db.DB_PATH
        self._orig_analytics_db = analytics.DB_PATH
        db.DB_PATH = self.test_db
        analytics.DB_PATH = self.test_db

    def tearDown(self) -> None:
        db.DB_PATH = self._orig_db
        analytics.DB_PATH = self._orig_analytics_db
        self.tmpdir.cleanup()

    def test_spanish_csv_with_semicolons_and_extra_column(self) -> None:
        buf1 = io.StringIO()
        w1 = csv.writer(buf1, delimiter=";")
        w1.writerow(["Proyecto", "Cliente", "Estado", "Categoría", "Área Geográfica", "Tipo de trabajo", "AC Ana"])
        w1.writerow(["P1", "Banco A", "Ejecutando", "Cat1", "Perú", "Proyecto", "AC Ana"])
        w1.writerow(["P2", "Banco B", "Cerrado", "Cat2", "Panamá", "Servicio", ""])
        p1 = parse_tabular_bytes(buf1.getvalue().encode("cp1252"), "sem1.csv")

        buf2 = io.StringIO()
        w2 = csv.writer(buf2, delimiter=";")
        w2.writerow(["Proyecto", "Cliente", "Estado", "Categoría", "Área Geográfica", "Tipo de trabajo", "AC Ana", "AC Nuevo", "Columna Nueva"])
        w2.writerow(["P1", "Banco A", "Ejecutando", "Cat1", "Perú", "Proyecto", "AC Ana", "AC Nuevo", "Extra"])
        p2 = parse_tabular_bytes(buf2.getvalue().encode("utf-8-sig"), "sem2.csv")

        db.insert_corte_with_rows(
            fecha_corte="2026-10-19",
            nombre_archivo="sem1.csv",
            fecha_subida="2026-10-19 10:00:00",
            columnas=p1["headers"],
            ac_csm_cols=p1["ac_csm_cols"],
            registros=p1["registros"],
            db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-02",
            nombre_archivo="sem2.csv",
            fecha_subida="2026-11-02 10:00:00",
            columnas=p2["headers"],
            ac_csm_cols=p2["ac_csm_cols"],
            registros=p2["registros"],
            db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-09",
            nombre_archivo="bad.csv",
            fecha_subida="2026-11-09 10:00:00",
            columnas=p2["headers"],
            ac_csm_cols=p2["ac_csm_cols"],
            registros=p2["registros"],
            db_path=self.test_db,
        )
        deleted = db.delete_latest_corte(self.test_db)
        self.assertIsNotNone(deleted)
        self.assertEqual(deleted["fecha_corte"], "2026-11-09")

        cortes = db.list_cortes(self.test_db)
        self.assertEqual(len(cortes), 2)

        dash_p = build_dashboard_payload(mode="personalizada", db_path=self.test_db)
        self.assertTrue(dash_p["has_data"])
        self.assertEqual(len(dash_p["periods"]), 2)
        self.assertEqual(dash_p["prev_period"]["fecha_corte"], "2026-10-19")
        self.assertEqual(dash_p["curr_period"]["fecha_corte"], "2026-11-02")

        dash_q = build_dashboard_payload(mode="quincenal", db_path=self.test_db)
        self.assertTrue(dash_q["has_data"])
        self.assertEqual(len(dash_q["periods"]), 2)
        self.assertEqual(dash_q["prev_period"]["fecha_corte"], "2026-10-19")
        self.assertEqual(dash_q["curr_period"]["fecha_corte"], "2026-11-02")

        dash = build_dashboard_payload(mode="mensual", db_path=self.test_db)
        self.assertTrue(dash["has_data"])
        self.assertEqual(dash["prev_period"]["fecha_corte"], "2026-10-19")
        self.assertEqual(dash["curr_period"]["fecha_corte"], "2026-11-02")
        self.assertIn("AC Nuevo", dash["views"]["valor_agregado"]["specialists"])

    def test_real_sqlite_db_cuts_and_all_filters(self) -> None:
        real_db = self._orig_db
        if not real_db.exists():
            self.skipTest("Base de datos data/vsa.db no disponible")
        cortes = db.list_cortes(db_path=real_db)
        if not cortes:
            self.skipTest("La base de datos data/vsa.db no tiene cortes cargados")

        expected_views = {
            "pais", "spp_pais", "segmentos", "tipo_contratacion",
            "categorias", "clientes", "spp_categorias", "embajadores",
            "responsables_funcionales", "lideres_proyectos", "valor_agregado",
            "estado_general", "esfuerzo_invertido",
        }
        all_totals: dict[str, int] = {}
        for port in ("__ALL__", "clients", "sap", "inhouse"):
            dash = build_dashboard_payload(
                mode="personalizada",
                portafolio=port,
                estado="__ALL__",
                tipo_trabajo_override="__ALL__",
                db_path=real_db,
            )
            self.assertTrue(dash["has_data"])
            self.assertEqual(set(dash["views"].keys()), expected_views)
            eg = dash["views"]["estado_general"]
            det = eg["detalle"]
            self.assertEqual(len(det["items"]), eg["cumplimiento"]["curr_total"])
            self.assertEqual(len(det["all_estado_items"]), len(det["items"]))
            all_totals[port] = len(det["items"])

            for item in det["items"]:
                if item.get("pais"):
                    self.assertTrue(item.get("pais_iso3"))
                    self.assertEqual(len(item.get("pais_iso2") or ""), 2)
                self.assertIn("segmento", item)
                self.assertIn("tipo_contratacion", item)
                self.assertIn("embajador", item)
                self.assertIn("responsable_funcional", item)
                self.assertIsInstance(item.get("ac_csm"), list)
                self.assertIn(item.get("informe_estado"), {"al_dia", "vencido", "sin_fecha", "no_aplica"})
                self.assertEqual(len(item.get("pulso_valor") or []), 5)

        self.assertGreaterEqual(
            all_totals["__ALL__"],
            max(all_totals["clients"], all_totals["sap"], all_totals["inhouse"]),
        )

        dash_exec = build_dashboard_payload(
            mode="personalizada",
            portafolio="__ALL__",
            estado="Ejecutando",
            db_path=real_db,
        )
        det_exec = dash_exec["views"]["estado_general"]["detalle"]
        self.assertLessEqual(len(det_exec["items"]), all_totals["__ALL__"])
        self.assertEqual(len(det_exec["all_estado_items"]), all_totals["__ALL__"])

    def test_flask_endpoints_flow(self) -> None:
        client = web_app.app.test_client()
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Proyecto", "Cliente", "Estado", "Tipo de trabajo", "Área Geográfica"])
        w.writerow(["Proyecto X", "Cliente 1", "Ejecutando", "Proyecto", "Perú"])
        csv_bytes = buf.getvalue().encode("utf-8")

        r_prev = client.post(
            "/api/cortes/preview",
            data={"archivo": (io.BytesIO(csv_bytes), "corte1.csv"), "fecha_corte": "2026-11-27"},
            content_type="multipart/form-data",
        )
        self.assertEqual(r_prev.status_code, 200)
        self.assertEqual(r_prev.get_json()["total_filas"], 1)

        r_up = client.post(
            "/api/cortes",
            data={
                "archivo": (io.BytesIO(csv_bytes), "corte1.csv"),
                "fecha_corte": "2026-11-27",
                "reemplazar": "false",
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(r_up.status_code, 200)
        corte_id = r_up.get_json()["corte_id"]

        r_patch_bad = client.patch(f"/api/cortes/{corte_id}", json={"fecha_corte": "invalida"})
        self.assertEqual(r_patch_bad.status_code, 400)

        r_patch_ok = client.patch(f"/api/cortes/{corte_id}", json={"fecha_corte": "2026-11-28"})
        self.assertEqual(r_patch_ok.status_code, 200)
        self.assertEqual(r_patch_ok.get_json()["corte"]["fecha_corte"], "2026-11-28")

        r_patch_404 = client.patch("/api/cortes/99999", json={"fecha_corte": "2026-11-29"})
        self.assertEqual(r_patch_404.status_code, 404)

        r_default_mode = client.get("/api/dashboard?estado=Ejecutando")
        self.assertEqual(r_default_mode.status_code, 200)
        self.assertEqual(r_default_mode.get_json()["mode"], "personalizada")

        r_dash = client.get("/api/dashboard?mode=quincenal&estado=Ejecutando")
        self.assertEqual(r_dash.status_code, 200)
        self.assertTrue(r_dash.get_json()["has_data"])

        r_bad_mode = client.get("/api/dashboard?mode=diario")
        self.assertEqual(r_bad_mode.status_code, 400)

        r_bad_port = client.get("/api/dashboard?mode=quincenal&portafolio=otro")
        self.assertEqual(r_bad_port.status_code, 400)

        r_del = client.delete("/api/cortes/ultimo")
        self.assertEqual(r_del.status_code, 200)
        self.assertEqual(client.get("/api/cortes").get_json()["cortes"], [])

    def test_portafolio_clients_and_sap_filters(self) -> None:
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Proyecto", "Cliente", "Estado", "Programa", "Categoría", "Tipo de contratación", "Tipo de trabajo", "Área Geográfica"])
        # 01 Clients Projects: non-Sybfuture/Sybven program + non-CSI/SAP IES category + non-Staffing contract
        w.writerow(["P_CLI_1", "Banco A", "Ejecutando", "BANPRO Grupo Promérica", "ADI-Implementación", "Full Scope", "Proyecto", "Perú"])
        w.writerow(["P_CLI_2", "Banco B", "Ejecutando", "Mercantil Panama", "CSM Customer Success Management", "Mantenimiento", "Servicio", "Panamá"])
        # 02 SAP Projects: non-Sybfuture/Sybven program + CSI or SAP IES category + non-Staffing contract
        w.writerow(["P_SAP_1", "Banco C", "Ejecutando", "Banco Exterior", "SAP IES SAP Services Center", "Mantenimiento", "Servicio", "Venezuela"])
        w.writerow(["P_SAP_2", "Banco D", "Ejecutando", "Corporación Digitel", "CSI Enterprise Support", "Full Scope", "Proyecto", "Venezuela"])
        # 03 Staffing Services: non-Sybfuture/Sybven program + any category + Staffing contract
        w.writerow(["P_STF_1", "Banco E", "Ejecutando", "Banco Exterior", "SAP IES Enterprise Resource Planning", "Staffing (Rol como servicio)", "Servicio", "Venezuela"])
        w.writerow(["P_STF_2", "Banco F", "Ejecutando", "BANPRO Grupo Promérica", "Top Tech Stack Talents", "Staffing (Rol como servicio)", "Servicio", "Perú"])
        # 04 HH In-house Projects: Sybfuture Business/Digital/Organizational Evolution + any category + any contract
        w.writerow(["P_INT_2", "Sybven", "Ejecutando", "Sybfuture Digital Evolution", "ADI-Implementación", "Inhouse Projects", "Proyecto", "Venezuela"])
        w.writerow(["P_INT_3", "Sybven", "Ejecutando", "Sybfuture Business Evolution", "ADI AI-Boost Experience", "Staffing (Rol como servicio)", "Proyecto", "Venezuela"])
        w.writerow(["P_INT_4", "Sybven", "Ejecutando", "Sybfuture Organizational Evolution", "GTM Agile Working Mentoring", "Inhouse Projects", "Servicio", "Venezuela"])
        # 05 Cell Initiatives: Sybven* program + any category + any contract
        w.writerow(["P_CELL_1", "Sybven", "Ejecutando", "Sybven SAP Intelligent Enterprise Services", "SAP-Implementación", "Inhouse Projects", "Proyecto", "Venezuela"])

        parsed = parse_tabular_bytes(buf.getvalue().encode("utf-8"), "portafolios.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30",
            nombre_archivo="portafolios.csv",
            fecha_subida="2026-11-30 10:00:00",
            columnas=parsed["headers"],
            ac_csm_cols=parsed["ac_csm_cols"],
            registros=parsed["registros"],
            db_path=self.test_db,
        )

        dash_all = build_dashboard_payload(mode="quincenal", portafolio="__ALL__", estado="Ejecutando", db_path=self.test_db)
        self.assertEqual(dash_all["kpis"]["spp_activos"], 10)

        dash_clients = build_dashboard_payload(mode="quincenal", portafolio="clients", estado="Ejecutando", db_path=self.test_db)
        self.assertEqual(dash_clients["kpis"]["spp_activos"], 2)
        self.assertEqual(dash_clients["kpis"]["clientes_activos"], 2)
        self.assertEqual(dash_clients["views"]["spp_categorias"]["proyectos"]["curr_total"], 1)
        self.assertEqual(dash_clients["views"]["spp_categorias"]["servicios"]["curr_total"], 1)

        dash_sap = build_dashboard_payload(mode="quincenal", portafolio="sap", estado="Ejecutando", db_path=self.test_db)
        self.assertEqual(dash_sap["kpis"]["spp_activos"], 2)
        self.assertEqual(dash_sap["kpis"]["clientes_activos"], 2)

        dash_staffing = build_dashboard_payload(mode="quincenal", portafolio="staffing", estado="Ejecutando", db_path=self.test_db)
        self.assertEqual(dash_staffing["kpis"]["spp_activos"], 2)
        self.assertEqual(dash_staffing["kpis"]["clientes_activos"], 2)

        dash_inhouse = build_dashboard_payload(mode="quincenal", portafolio="inhouse", estado="Ejecutando", db_path=self.test_db)
        self.assertEqual(dash_inhouse["kpis"]["spp_activos"], 3)
        self.assertEqual(dash_inhouse["kpis"]["spp_proyectos"], 2)
        self.assertEqual(dash_inhouse["kpis"]["spp_servicios"], 1)
        self.assertEqual(dash_inhouse["kpis"]["spp_proyectos_pct"], 66.7)
        self.assertEqual(dash_inhouse["kpis"]["spp_servicios_pct"], 33.3)
        self.assertEqual(dash_inhouse["kpis"]["clientes_activos"], 1)

        dash_cell = build_dashboard_payload(mode="quincenal", portafolio="cell", estado="Ejecutando", db_path=self.test_db)
        self.assertEqual(dash_cell["kpis"]["spp_activos"], 1)

        # Combined multi-portfolio selection via list and repeated HTTP query params
        dash_combo = build_dashboard_payload(
            mode="quincenal",
            portafolio=["clients", "staffing"],
            estado="Ejecutando",
            db_path=self.test_db,
        )
        self.assertEqual(dash_combo["kpis"]["spp_activos"], 4)

        client = web_app.app.test_client()
        r_combo = client.get("/api/dashboard?mode=quincenal&portafolio=sap&portafolio=cell&estado=Ejecutando")
        self.assertEqual(r_combo.status_code, 200)
        self.assertEqual(r_combo.get_json()["kpis"]["spp_activos"], 3)
        self.assertEqual(r_combo.get_json()["filters"]["portafolios_seleccionados"], ["sap", "cell"])

        r_none_port = client.get("/api/dashboard?mode=quincenal&portafolio=__NONE__&estado=Ejecutando")
        self.assertEqual(r_none_port.status_code, 200)
        self.assertEqual(r_none_port.get_json()["kpis"]["spp_activos"], 0)

    def test_all_granularity_modes(self) -> None:
        cortes = [
            {"id": 1, "fecha_corte": "2026-01-05", "nombre_archivo": "c1.csv"},
            {"id": 2, "fecha_corte": "2026-01-09", "nombre_archivo": "c2.csv"},  # misma semana + Q1
            {"id": 3, "fecha_corte": "2026-01-20", "nombre_archivo": "c3.csv"},  # Q2 enero
            {"id": 4, "fecha_corte": "2026-03-10", "nombre_archivo": "c4.csv"},  # T1 / C1 / S1
            {"id": 5, "fecha_corte": "2026-05-20", "nombre_archivo": "c5.csv"},  # T2 / C2 / S1
            {"id": 6, "fecha_corte": "2026-09-14", "nombre_archivo": "c6.csv"},  # T3 / C3 / S2
            {"id": 7, "fecha_corte": "2026-11-25", "nombre_archivo": "c7.csv"},  # T4 / C3 / S2
        ]

        p_pers = analytics.select_periods(cortes, mode="personalizada")
        self.assertEqual(len(p_pers), 7)
        self.assertEqual([p["key"] for p in p_pers], ["1", "2", "3", "4", "5", "6", "7"])

        p_sem = analytics.select_periods(cortes, mode="semanal")
        self.assertEqual([p["fecha_corte"] for p in p_sem], ["2026-01-09", "2026-01-20", "2026-03-10", "2026-05-20", "2026-09-14", "2026-11-25"])

        p_quin = analytics.select_periods(cortes, mode="quincenal")
        self.assertEqual([p["key"] for p in p_quin], ["2026-01-Q1", "2026-01-Q2", "2026-03-Q1", "2026-05-Q2", "2026-09-Q1", "2026-11-Q2"])
        self.assertEqual(p_quin[0]["fecha_corte"], "2026-01-09")

        p_men = analytics.select_periods(cortes, mode="mensual")
        self.assertEqual([p["key"] for p in p_men], ["2026-01", "2026-03", "2026-05", "2026-09", "2026-11"])
        self.assertEqual(p_men[0]["fecha_corte"], "2026-01-20")

        p_bim = analytics.select_periods(cortes, mode="bimestral")
        self.assertEqual([p["key"] for p in p_bim], ["2026-B1", "2026-B2", "2026-B3", "2026-B5", "2026-B6"])
        self.assertEqual([p["fecha_corte"] for p in p_bim], ["2026-01-20", "2026-03-10", "2026-05-20", "2026-09-14", "2026-11-25"])

        p_tri = analytics.select_periods(cortes, mode="trimestral")
        self.assertEqual([p["key"] for p in p_tri], ["2026-T1", "2026-T2", "2026-T3", "2026-T4"])
        self.assertEqual([p["fecha_corte"] for p in p_tri], ["2026-03-10", "2026-05-20", "2026-09-14", "2026-11-25"])

        p_cua = analytics.select_periods(cortes, mode="cuatrimestral")
        self.assertEqual([p["key"] for p in p_cua], ["2026-C1", "2026-C2", "2026-C3"])
        self.assertEqual([p["fecha_corte"] for p in p_cua], ["2026-03-10", "2026-05-20", "2026-11-25"])

        p_semest = analytics.select_periods(cortes, mode="semestral")
        self.assertEqual([p["key"] for p in p_semest], ["2026-S1", "2026-S2"])
        self.assertEqual([p["fecha_corte"] for p in p_semest], ["2026-05-20", "2026-11-25"])

        p_anu = analytics.select_periods(cortes, mode="anual")
        self.assertEqual([p["key"] for p in p_anu], ["2026"])
        self.assertEqual(p_anu[0]["fecha_corte"], "2026-11-25")

    def test_estado_general_detail_split_and_order(self) -> None:
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Tipo de trabajo", "Project Manager"])
        w.writerow(["Proy Incumplido", "Cli B", "Ejecutando", "H", "Proyecto", "PM 1"])
        w.writerow(["Proy Cumplimiento", "Cli A", "Ejecutando", "N", "Proyecto", "PM 2"])
        w.writerow(["Proy Precaucion", "Cli C", "Ejecutando", "M", "Proyecto", "PM 3"])
        w.writerow(["Serv Precaucion", "Cli D", "Ejecutando", "M", "Servicio", "PM 4"])
        w.writerow(["Serv Cumplimiento", "Cli A", "Ejecutando", "N", "Servicio", "PM 5"])

        parsed = parse_tabular_bytes(buf.getvalue().encode("utf-8"), "detalle.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30",
            nombre_archivo="detalle.csv",
            fecha_subida="2026-11-30 11:25:00",
            columnas=parsed["headers"],
            ac_csm_cols=parsed["ac_csm_cols"],
            registros=parsed["registros"],
            db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="quincenal", estado="Ejecutando", db_path=self.test_db)
        detalle = dash["views"]["estado_general"]["detalle"]
        self.assertFalse(detalle["has_prev"])
        self.assertEqual(len(detalle["items"]), 5)
        self.assertEqual(
            [r["estado_general"] for r in detalle["items"]],
            [
                "En cumplimiento",
                "En cumplimiento",
                "En precaución",
                "En precaución",
                "En incumplimiento",
            ],
        )
        self.assertEqual(detalle["items"][0]["tipo_trabajo"], "Proyecto")
        self.assertEqual(detalle["items"][1]["tipo_trabajo"], "Servicio")

        # Now insert a second cut to verify prev vs curr comparison (mejoro, empeoro, sin_cambio, nuevo, salio)
        buf2 = io.StringIO()
        w2 = csv.writer(buf2, delimiter=";")
        w2.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Tipo de trabajo", "Project Manager"])
        w2.writerow(["Proy Incumplido", "Cli B", "Ejecutando", "M", "Proyecto", "PM 1"])      # H -> M (mejoro)
        w2.writerow(["Proy Cumplimiento", "Cli A", "Ejecutando", "H", "Proyecto", "PM 2"])    # N -> H (empeoro)
        w2.writerow(["Proy Precaucion", "Cli C", "Ejecutando", "M", "Proyecto", "PM 3"])     # M -> M (sin_cambio)
        w2.writerow(["Serv Nuevo", "Cli E", "Ejecutando", "N", "Servicio", "PM 6"])           # nuevo
        # Serv Precaucion and Serv Cumplimiento exited

        p2 = parse_tabular_bytes(buf2.getvalue().encode("utf-8"), "detalle2.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-12-15",
            nombre_archivo="detalle2.csv",
            fecha_subida="2026-12-15 11:25:00",
            columnas=p2["headers"],
            ac_csm_cols=p2["ac_csm_cols"],
            registros=p2["registros"],
            db_path=self.test_db,
        )

        dash2 = build_dashboard_payload(mode="quincenal", estado="Ejecutando", db_path=self.test_db)
        det2 = dash2["views"]["estado_general"]["detalle"]
        self.assertTrue(det2["has_prev"])
        by_proj = {r["proyecto"]: r for r in det2["items"]}
        self.assertEqual(by_proj["Proy Incumplido"]["cambio"], "mejoro")
        self.assertEqual(by_proj["Proy Cumplimiento"]["cambio"], "empeoro")
        self.assertEqual(by_proj["Proy Precaucion"]["cambio"], "sin_cambio")
        self.assertEqual(by_proj["Serv Nuevo"]["cambio"], "nuevo")
        self.assertEqual(by_proj["Serv Nuevo"]["cambio_label"], "—")
        self.assertEqual(
            {r["proyecto"] for r in det2["salieron"]},
            {"Serv Precaucion", "Serv Cumplimiento"},
        )

    def test_export_pptx_endpoint_builds_valid_presentation(self) -> None:
        import base64

        img_buf = io.BytesIO()
        Image.new("RGB", (400, 300), color=(5, 84, 157)).save(img_buf, format="PNG")
        data_url = "data:image/png;base64," + base64.b64encode(img_buf.getvalue()).decode("ascii")

        client = web_app.app.test_client()

        r_bad = client.post("/api/export/pptx", json={"slides": []})
        self.assertEqual(r_bad.status_code, 400)

        payload = {
            "filename": "Prueba_GTM.pptx",
            "mode": "quincenal",
            "prev_label": "2026-10-19",
            "curr_label": "2026-11-02",
            "estado": "Ejecutando",
            "tipo_trabajo": "__DEFAULT__",
            "include_cover": True,
            "include_tables": True,
            "kpis": {
                "clientes_activos": 40,
                "clientes_delta": 2,
                "spp_activos": 77,
                "spp_delta": 1,
                "spp_proyectos": 16,
                "spp_servicios": 61,
                "spp_proyectos_pct": 20.8,
                "spp_servicios_pct": 79.2,
                "paises": 11,
                "cumplimiento_pct": 81.8,
                "en_incumplimiento": 6,
            },
            "slides": [
                {
                    "id": "sec-pais",
                    "title": "1. Distribución de Clientes por País",
                    "subtitle": "Comparativa 2026-10-19 vs 2026-11-02",
                    "layout": "side_by_side",
                    "images": [
                        {"caption": "Mapa Geográfico", "data_url": data_url},
                        {"caption": "Comparativa", "data_url": data_url},
                    ],
                    "tables": [
                        {
                            "title": "Clientes por País",
                            "headers": ["Etiqueta", "2026-10-19", "2026-11-02", "Δ", "Δ %"],
                            "rows": [["Perú", "8", "9", "+1", "+12.5%"]],
                            "footer": ["Total general", "38", "40", "+2", "+5.3%"],
                        }
                    ],
                },
                {
                    "id": "sec-estado-general",
                    "title": "12. Estado General",
                    "subtitle": "Semáforos",
                    "layout": "estado_general",
                    "images": [
                        {"caption": "Anterior", "data_url": data_url},
                        {"caption": "Actual", "data_url": data_url},
                        {"caption": "Estado", "data_url": data_url},
                    ],
                    "tables": [],
                    "detail_tables": [
                        {
                            "title": "Listado completo por Estado General · 2026-10-19 vs 2026-11-02 (18 activos · Informe ≤31d: 6 · >31d: 6 · Sin fecha: 6)",
                            "kind": "estado_general_detail",
                            "status_cols": [1, 2],
                            "change_col": 3,
                            "informe_col": 12,
                            "headers": ["#", "Anterior (2026-10-19)", "Actual (2026-11-02)", "Cambio", "Estado", "País", "Cliente", "Segmento", "Proyecto / Servicio", "Tipo", "Categoría", "Líder / PL", "Informe (31d)"],
                            "col_widths_pct": [0.026, 0.086, 0.086, 0.070, 0.088, 0.044, 0.098, 0.068, 0.162, 0.054, 0.086, 0.064, 0.068],
                            "rows": [
                                [
                                    str(i + 1),
                                    "En cumplimiento",
                                    "En incumplimiento" if i % 3 == 0 else "En cumplimiento",
                                    "↘ Empeoró" if i % 3 == 0 else "🚦 Cambió",
                                    "Ejecutando" if i % 3 == 0 else "Cerrado → Ejecutando",
                                    "PE",
                                    "Cliente Test",
                                    "Banca",
                                    f"Proyecto Largo de Ejemplo #{i + 1}",
                                    "Proyecto",
                                    "ADI AI-Boost Experience",
                                    "PM Test",
                                    (
                                        "10 d · 140c"
                                        if i % 5 == 0
                                        else (
                                            "322 d · 140c"
                                            if i % 5 == 1
                                            else (
                                                "10 d · ⚠ 28c"
                                                if i % 5 == 2
                                                else ("Sin fecha" if i % 5 == 3 else "No aplica")
                                            )
                                        )
                                    ),
                                ]
                                for i in range(18)
                            ],
                        }
                    ],
                },
            ],
        }

        r_ok = client.post("/api/export/pptx", json=payload)
        self.assertEqual(r_ok.status_code, 200)
        self.assertIn(
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            r_ok.content_type,
        )

        prs = Presentation(io.BytesIO(r_ok.data))
        # 4 start slides (1..4) + KPI cover (5) + slide 1 (6) + table slide (7) + slide 2 (8) + 2 paginated detail slides (9, 10) + 3 end slides (11..13) = 13 slides
        self.assertEqual(len(prs.slides), 13)
        # Slide 0 (1.jpg): Inspección de Portafolios (Arial Black 14) + Portafolio (Arial Black 36) + Desde/Hasta
        slide0_texts = "\n".join(sh.text for sh in prs.slides[0].shapes if sh.has_text_frame)
        self.assertIn("Inspección de Portafolios", slide0_texts)
        self.assertNotIn("SybFuture GTM VSA", slide0_texts)
        self.assertIn("Portafolio Completo", slide0_texts)
        self.assertIn("Desde 19/10/2026 Hasta 02/11/2026", slide0_texts)
        self.assertNotIn("Fuente:", slide0_texts)
        slide0_runs = [
            r
            for sh in prs.slides[0].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        cover_title_run = next(r for r in slide0_runs if r.text == "Inspección de Portafolios")
        self.assertEqual(cover_title_run.font.name, "Arial Black")
        self.assertEqual(cover_title_run.font.size.pt, 14)
        port_title_run = next(r for r in slide0_runs if r.text == "Portafolio Completo")
        self.assertEqual(port_title_run.font.name, "Arial Black")
        self.assertEqual(port_title_run.font.size.pt, 36)
        # Slide 1 (2.jpg): ¿Para qué? (Arial Black 28) + dynamic portfolio text (Arial 14)
        slide1_cover_texts = "\n".join(sh.text for sh in prs.slides[1].shapes if sh.has_text_frame)
        self.assertIn("¿Para qué?", slide1_cover_texts)
        self.assertIn("Fortalecer nuestra visión de dueño en el Portafolio Completo, mientras aseguramos:", slide1_cover_texts)
        self.assertIn("Tomar decisiones audaces de re-priorización", slide1_cover_texts)
        slide1_cover_runs = [
            r
            for sh in prs.slides[1].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        pq_title_run = next(r for r in slide1_cover_runs if r.text == "¿Para qué?")
        self.assertEqual(pq_title_run.font.name, "Arial Black")
        self.assertEqual(pq_title_run.font.size.pt, 28)
        pq_body_run = next(r for r in slide1_cover_runs if "Fortalecer nuestra visión" in r.text)
        self.assertEqual(pq_body_run.font.name, "Arial")
        self.assertEqual(pq_body_run.font.size.pt, 14)
        # Slide 2 (3.jpg): Corporate Services Evolution tagline (Arial 21 bold centered)
        slide2_texts = "\n".join(sh.text for sh in prs.slides[2].shapes if sh.has_text_frame)
        self.assertIn("Hacemos equipo, afrontamos los retos de nuestra organización,", slide2_texts)
        self.assertIn("juntos construimos su éxito y el nuestro propio", slide2_texts)
        slide2_runs = [
            r
            for sh in prs.slides[2].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        self.assertTrue(slide2_runs)
        self.assertEqual(slide2_runs[0].font.name, "Arial")
        self.assertEqual(slide2_runs[0].font.size.pt, 21)
        self.assertTrue(slide2_runs[0].font.bold)
        # Slide 3 (4.jpg): Agenda (Arial Black 36) + 4 icon labels (Arial 14 bold)
        slide3_texts = "\n".join(sh.text for sh in prs.slides[3].shapes if sh.has_text_frame)
        self.assertIn("Agenda", slide3_texts)
        self.assertIn("Métricas actuales\nPortafolio Completo", slide3_texts)
        self.assertIn("Exposición de Briefings", slide3_texts)
        self.assertIn("Preguntas y\nRespuestas", slide3_texts)
        self.assertIn("Próximos Pasos", slide3_texts)
        slide3_runs = [
            r
            for sh in prs.slides[3].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        agenda_title_run = next(r for r in slide3_runs if r.text == "Agenda")
        self.assertEqual(agenda_title_run.font.name, "Arial Black")
        self.assertEqual(agenda_title_run.font.size.pt, 36)
        agenda_lbl_run = next(r for r in slide3_runs if r.text == "Exposición de Briefings")
        self.assertEqual(agenda_lbl_run.font.name, "Arial")
        self.assertEqual(agenda_lbl_run.font.size.pt, 14)
        self.assertTrue(agenda_lbl_run.font.bold)
        # Slide 4 (5.jpg KPI cover): Inspección de Portafolio (Arial Black 26) + Fuente: Portafolio - Estado
        slide4_texts = "\n".join(sh.text for sh in prs.slides[4].shapes if sh.has_text_frame)
        self.assertIn("Inspección de Portafolio", slide4_texts)
        self.assertIn("Fuente: Portafolio Completo - Ejecutando", slide4_texts)
        slide4_runs = [
            r
            for sh in prs.slides[4].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        kpi_title_run = next(r for r in slide4_runs if "Inspección de Portafolio" in r.text)
        self.assertEqual(kpi_title_run.font.name, "Arial Black")
        self.assertEqual(kpi_title_run.font.size.pt, 26)
        slide8_texts = "\n".join(sh.text for sh in prs.slides[8].shapes if sh.has_text_frame)
        self.assertIn("(Parte 1/2)", slide8_texts)
        # Verify 88-char title keeps single-line top position & unified header box (no extra gap)
        from pptx.util import Inches
        from pptx_exporter import _title_wraps_two_lines
        self.assertFalse(
            _title_wraps_two_lines(
                "13. Estado General y Estado de Inversión - Portafolio SAP Projects · Detalle (Parte 1/6)"
            )
        )
        slide5_hdr = next(sh for sh in prs.slides[5].shapes if sh.has_text_frame and "1. Distribución" in sh.text)
        slide8_hdr = next(sh for sh in prs.slides[8].shapes if sh.has_text_frame and "(Parte 1/2)" in sh.text)
        self.assertEqual(slide5_hdr.top, Inches(0.34))
        self.assertEqual(slide8_hdr.top, Inches(0.34))
        self.assertEqual(len(slide8_hdr.text_frame.paragraphs), 2)
        detail_table = next(sh.table for sh in prs.slides[8].shapes if sh.has_table)
        self.assertEqual(detail_table.cell(0, 4).text, "Estado")
        self.assertEqual(detail_table.cell(1, 4).text, "Ejecutando")
        self.assertEqual(detail_table.cell(0, 5).text, "País")
        self.assertEqual(detail_table.cell(1, 5).text, "PE")
        self.assertEqual(detail_table.cell(0, 7).text, "Segmento")
        self.assertEqual(detail_table.cell(1, 7).text, "Banca")
        self.assertEqual(detail_table.cell(0, 10).text, "Categoría")
        self.assertEqual(detail_table.cell(1, 10).text, "ADI AI-Boost Experience")
        self.assertEqual(detail_table.cell(0, 11).text, "Líder / PL")
        self.assertEqual(detail_table.cell(0, 12).text, "Informe (31d)")
        self.assertEqual(detail_table.cell(1, 12).text, "10 d · 140c")
        self.assertEqual(detail_table.cell(2, 12).text, "322 d · 140c")
        self.assertEqual(detail_table.cell(3, 12).text, "10 d · ⚠ 28c")
        self.assertEqual(detail_table.cell(4, 12).text, "Sin fecha")
        self.assertEqual(detail_table.cell(5, 12).text, "No aplica")
        from pptx_exporter import AMBER_BG, BORDER_LIGHT, GREEN_BG, RED_BG
        self.assertEqual(detail_table.cell(1, 12).fill.fore_color.rgb, GREEN_BG)
        self.assertEqual(detail_table.cell(2, 12).fill.fore_color.rgb, RED_BG)
        self.assertEqual(detail_table.cell(3, 12).fill.fore_color.rgb, AMBER_BG)
        self.assertEqual(detail_table.cell(4, 12).fill.fore_color.rgb, BORDER_LIGHT)
        self.assertEqual(detail_table.cell(5, 12).fill.fore_color.rgb, BORDER_LIGHT)

    def test_multi_estado_filtering_and_pptx_summary(self) -> None:
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Proyecto", "Cliente", "Estado", "Categoría", "Tipo de trabajo", "Área Geográfica"])
        w.writerow(["P_EJE", "Cli 1", "Ejecutando", "Cat A", "Proyecto", "Perú"])
        w.writerow(["P_ESP", "Cli 2", "En Espera", "Cat A", "Proyecto", "Panamá"])
        w.writerow(["P_INI", "Cli 3", "Iniciando", "Cat B", "Servicio", "Chile"])
        w.writerow(["P_PLA", "Cli 4", "Planificando", "Cat B", "Servicio", "México"])
        w.writerow(["P_CER", "Cli 5", "Cerrado", "Cat C", "Proyecto", "Colombia"])

        parsed = parse_tabular_bytes(buf.getvalue().encode("utf-8"), "multi_estado.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-12-01",
            nombre_archivo="multi_estado.csv",
            fecha_subida="2026-12-01 10:00:00",
            columnas=parsed["headers"],
            ac_csm_cols=parsed["ac_csm_cols"],
            registros=parsed["registros"],
            db_path=self.test_db,
        )

        # Ejecutando + En Espera via list
        dash_eje_esp = build_dashboard_payload(
            mode="quincenal",
            estado=["Ejecutando", "En Espera"],
            db_path=self.test_db,
        )
        self.assertEqual(dash_eje_esp["kpis"]["spp_activos"], 2)
        self.assertEqual(dash_eje_esp["filters"]["estado"], "Ejecutando, En Espera")
        self.assertEqual(
            dash_eje_esp["filters"]["estados_seleccionados"],
            ["Ejecutando", "En Espera"],
        )

        # Iniciando + Planificando via HTTP repeated query params
        client = web_app.app.test_client()
        r_ini_pla = client.get(
            "/api/dashboard?mode=quincenal&estado=Iniciando&estado=Planificando"
        )
        self.assertEqual(r_ini_pla.status_code, 200)
        payload_ini_pla = r_ini_pla.get_json()
        self.assertEqual(payload_ini_pla["kpis"]["spp_activos"], 2)
        self.assertEqual(
            payload_ini_pla["filters"]["estado"], "Iniciando, Planificando"
        )

        # Default estado when omitted -> __ALL__, tipo_trabajo -> __ALL__
        r_default = client.get("/api/dashboard?mode=quincenal")
        self.assertEqual(r_default.status_code, 200)
        default_payload = r_default.get_json()
        self.assertEqual(default_payload["filters"]["estado"], "__ALL__")
        self.assertEqual(default_payload["filters"]["tipo_trabajo"], "__ALL__")
        self.assertEqual(default_payload["kpis"]["spp_activos"], 5)
        pais_rows = {r["label"]: r for r in default_payload["views"]["pais"]["rows"]}
        self.assertEqual(pais_rows["Perú"]["iso3"], "PER")
        self.assertEqual(pais_rows["Perú"]["iso2"], "PE")
        self.assertNotIn("abbr", pais_rows["Perú"])
        # With tipo_trabajo=__ALL__ (Todos), views 7-11 preserve Proyecto vs Servicio split
        self.assertEqual(default_payload["views"]["spp_categorias"]["proyectos"]["curr_total"], 3)
        self.assertEqual(default_payload["views"]["spp_categorias"]["servicios"]["curr_total"], 2)

        # Solo proyectos / Solo servicios override
        r_proy = client.get("/api/dashboard?mode=quincenal&tipo_trabajo_override=Proyecto")
        self.assertEqual(r_proy.status_code, 200)
        self.assertEqual(r_proy.get_json()["kpis"]["spp_activos"], 3)

        r_serv = client.get("/api/dashboard?mode=quincenal&tipo_trabajo_override=Servicio")
        self.assertEqual(r_serv.status_code, 200)
        self.assertEqual(r_serv.get_json()["kpis"]["spp_activos"], 2)

        # All states
        r_all = client.get("/api/dashboard?mode=quincenal&estado=__ALL__")
        self.assertEqual(r_all.status_code, 200)
        self.assertEqual(r_all.get_json()["kpis"]["spp_activos"], 5)

        # None selected
        r_none = client.get("/api/dashboard?mode=quincenal&estado=__NONE__")
        self.assertEqual(r_none.status_code, 200)
        self.assertEqual(r_none.get_json()["kpis"]["spp_activos"], 0)
        self.assertEqual(r_none.get_json()["filters"]["estados_seleccionados"], [])

        # PPTX filter summary supports list/multi-state and portfolio suffix in title
        import base64
        img_buf = io.BytesIO()
        Image.new("RGB", (300, 200), color=(5, 84, 157)).save(img_buf, format="PNG")
        data_url = "data:image/png;base64," + base64.b64encode(img_buf.getvalue()).decode("ascii")
        r_ppt = client.post(
            "/api/export/pptx",
            json={
                "filename": "MultiEstado.pptx",
                "mode": "quincenal",
                "portafolio": "clients",
                "prev_label": "Sin anterior",
                "curr_label": "2026-12-01",
                "estado": ["Ejecutando", "En Espera"],
                "tipo_trabajo": "__ALL__",
                "include_cover": True,
                "include_tables": False,
                "kpis": dash_eje_esp["kpis"],
                "slides": [
                    {
                        "id": "sec-pais",
                        "title": "1. Distribución de Clientes por Área Geográfica (PAÍS) - Clients",
                        "subtitle": "Recuento distinto",
                        "layout": "single",
                        "images": [{"caption": "Mapa", "data_url": data_url}],
                    }
                ],
            },
        )
        self.assertEqual(r_ppt.status_code, 200)
        prs = Presentation(io.BytesIO(r_ppt.data))
        # 4 start + 1 KPI cover + 1 chart slide + 3 end = 9 slides
        self.assertEqual(len(prs.slides), 9)
        portada_texts = "\n".join(
            sh.text for sh in prs.slides[0].shapes if sh.has_text_frame
        )
        self.assertIn("Inspección de Portafolios", portada_texts)
        self.assertNotIn("SybFuture GTM VSA", portada_texts)
        self.assertIn("Portafolio Clients Projects", portada_texts)
        self.assertIn("Corte 01/12/2026", portada_texts)
        self.assertNotIn("Fuente:", portada_texts)
        purpose_texts = "\n".join(
            sh.text for sh in prs.slides[1].shapes if sh.has_text_frame
        )
        self.assertIn("¿Para qué?", purpose_texts)
        self.assertIn(
            "Fortalecer nuestra visión de dueño en el Portafolio Clients Projects, mientras aseguramos:",
            purpose_texts,
        )
        agenda_texts = "\n".join(
            sh.text for sh in prs.slides[3].shapes if sh.has_text_frame
        )
        self.assertIn("Métricas actuales\nPortafolio Clients Projects", agenda_texts)
        cover_texts = "\n".join(
            sh.text for sh in prs.slides[4].shapes if sh.has_text_frame
        )
        self.assertIn("Ejecutando, En Espera", cover_texts)
        self.assertIn("Fuente: Portafolio Clients Projects - Ejecutando, En Espera", cover_texts)
        slide1_texts = "\n".join(
            sh.text for sh in prs.slides[5].shapes if sh.has_text_frame
        )
        self.assertIn("- Clients", slide1_texts)
        self.assertNotIn("(PAÍS)", slide1_texts)
        # Check title uses Arial Black 17 and body/footer uses Arial
        title_runs = [
            r
            for sh in prs.slides[5].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
            if "1. Distribución" in r.text
        ]
        self.assertTrue(title_runs and title_runs[0].font.name == "Arial Black")
        self.assertEqual(title_runs[0].font.size.pt, 17)
        footer_runs = [
            r
            for sh in prs.slides[5].shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
            if r.text.startswith("Fuente:")
        ]
        self.assertTrue(footer_runs and footer_runs[0].font.name == "Arial")
        self.assertEqual(footer_runs[0].text, "Fuente: Portafolio Clients Projects - Ejecutando, En Espera")

    def test_fecha_ultimo_informe_31_day_rule(self) -> None:
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Fecha Ultimo Informe de Estado"])
        w.writerow(["P_EXACT_31", "Cli A", "Ejecutando", "N", "2026-10-30"])   # 31 days before 2026-11-30 -> al_dia
        w.writerow(["P_OVER_31", "Cli B", "Ejecutando", "M", "2026-10-29"])    # 32 days before 2026-11-30 -> vencido
        w.writerow(["P_DMY_OK", "Cli C", "Ejecutando", "N", "15/11/2026"])     # 15 days before 2026-11-30 -> al_dia
        w.writerow(["P_EMPTY", "Cli D", "Ejecutando", "", ""])                 # empty -> sin_fecha

        parsed = parse_tabular_bytes(buf.getvalue().encode("utf-8"), "informe_edad.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30",
            nombre_archivo="informe_edad.csv",
            fecha_subida="2026-11-30 12:00:00",
            columnas=parsed["headers"],
            ac_csm_cols=parsed["ac_csm_cols"],
            registros=parsed["registros"],
            db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="personalizada", db_path=self.test_db)
        items = {r["proyecto"]: r for r in dash["views"]["estado_general"]["detalle"]["items"]}
        self.assertEqual(items["P_EXACT_31"]["dias_ultimo_informe"], 31)
        self.assertEqual(items["P_EXACT_31"]["informe_estado"], "al_dia")
        self.assertEqual(items["P_OVER_31"]["dias_ultimo_informe"], 32)
        self.assertEqual(items["P_OVER_31"]["informe_estado"], "vencido")
        self.assertEqual(items["P_DMY_OK"]["dias_ultimo_informe"], 15)
        self.assertEqual(items["P_DMY_OK"]["informe_estado"], "al_dia")
        self.assertEqual(items["P_DMY_OK"]["fecha_ultimo_informe"], "2026-11-15")
        self.assertIsNone(items["P_EMPTY"]["dias_ultimo_informe"])
        self.assertEqual(items["P_EMPTY"]["informe_estado"], "sin_fecha")

    def test_informe_31d_eligibility_by_state_and_transition(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Fecha Ultimo Informe de Estado"])
        wp.writerow(["P_EJE_OK", "Cli A", "Ejecutando", "N", "2026-11-20"])
        wp.writerow(["P_EJE_TO_CER", "Cli B", "Ejecutando", "M", "2026-10-01"])
        wp.writerow(["P_EJE_TO_ESP", "Cli C", "Ejecutando", "N", "2026-11-25"])
        wp.writerow(["P_CER_STAY", "Cli D", "Cerrado", "N", "2026-01-01"])
        wp.writerow(["P_ESP_STAY", "Cli E", "En Espera", "N", "2026-01-01"])
        wp.writerow(["P_PLA", "Cli F", "Planificando", "N", "2026-01-01"])
        wp.writerow(["P_INI", "Cli G", "Iniciando", "N", "2026-01-01"])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Fecha Ultimo Informe de Estado"])
        wc.writerow(["P_EJE_OK", "Cli A", "Ejecutando", "N", "2026-11-20"])        # 10d -> al_dia
        wc.writerow(["P_EJE_TO_CER", "Cli B", "Cerrado", "M", "2026-10-01"])       # Ejecutando->Cerrado -> 60d vencido
        wc.writerow(["P_EJE_TO_ESP", "Cli C", "En Espera", "N", "2026-11-25"])     # Ejecutando->En Espera -> 5d al_dia
        wc.writerow(["P_CER_STAY", "Cli D", "Cerrado", "N", "2026-01-01"])         # Cerrado->Cerrado -> no_aplica
        wc.writerow(["P_ESP_STAY", "Cli E", "En Espera", "N", "2026-01-01"])       # En Espera->En Espera -> no_aplica
        wc.writerow(["P_PLA", "Cli F", "Planificando", "N", "2026-01-01"])         # Planificando -> no_aplica
        wc.writerow(["P_INI", "Cli G", "Iniciando", "N", "2026-01-01"])            # Iniciando -> no_aplica

        p1 = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "inf_prev.csv")
        p2 = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "inf_curr.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-15", nombre_archivo="inf_prev.csv", fecha_subida="2026-11-15 10:00:00",
            columnas=p1["headers"], ac_csm_cols=p1["ac_csm_cols"], registros=p1["registros"], db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30", nombre_archivo="inf_curr.csv", fecha_subida="2026-11-30 10:00:00",
            columnas=p2["headers"], ac_csm_cols=p2["ac_csm_cols"], registros=p2["registros"], db_path=self.test_db,
        )

        # With all states selected:
        dash_all = build_dashboard_payload(mode="personalizada", estado="__ALL__", db_path=self.test_db)
        items_all = {r["proyecto"]: r for r in dash_all["views"]["estado_general"]["detalle"]["items"]}
        self.assertTrue(items_all["P_EJE_OK"]["informe_aplica"])
        self.assertEqual(items_all["P_EJE_OK"]["informe_estado"], "al_dia")
        self.assertTrue(items_all["P_EJE_TO_CER"]["informe_aplica"])
        self.assertEqual(items_all["P_EJE_TO_CER"]["informe_estado"], "vencido")
        self.assertEqual(items_all["P_EJE_TO_CER"]["dias_ultimo_informe"], 60)
        self.assertTrue(items_all["P_EJE_TO_ESP"]["informe_aplica"])
        self.assertEqual(items_all["P_EJE_TO_ESP"]["informe_estado"], "al_dia")

        for non_eligible in ("P_CER_STAY", "P_ESP_STAY", "P_PLA", "P_INI"):
            self.assertFalse(items_all[non_eligible]["informe_aplica"])
            self.assertEqual(items_all[non_eligible]["informe_estado"], "no_aplica")
            self.assertIsNone(items_all[non_eligible]["dias_ultimo_informe"])

        # When filtered only by Estado="Ejecutando", transiciones_estado preserves eligible Ejecutando->Cerrado / En Espera
        dash_eje = build_dashboard_payload(mode="personalizada", estado="Ejecutando", db_path=self.test_db)
        trans_eje = {r["proyecto"]: r for r in dash_eje["views"]["estado_general"]["detalle"]["transiciones_estado"]}
        self.assertTrue(trans_eje["P_EJE_TO_CER"]["informe_aplica"])
        self.assertEqual(trans_eje["P_EJE_TO_CER"]["informe_estado"], "vencido")
        self.assertTrue(trans_eje["P_EJE_TO_ESP"]["informe_aplica"])
        self.assertEqual(trans_eje["P_EJE_TO_ESP"]["informe_estado"], "al_dia")

    def test_desc_general_100_char_threshold(self) -> None:
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=";")
        w.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Fecha Ultimo Informe de Estado", "Descripción General"])
        long_desc = "Avance del despliegue en ambiente QA completado al 100%, pendiente firma de acta de paso a produccion con el cliente esta semana."
        short_desc = "En actualizacion"
        w.writerow(["P_CLARA", "Cli A", "Ejecutando", "N", "2026-11-25", long_desc])
        w.writerow(["P_IMPRECISA", "Cli B", "Ejecutando", "N", "2026-11-25", short_desc])
        w.writerow(["P_PLACEHOLDER", "Cli C", "Ejecutando", "H", "2026-11-25", "N/A"])
        w.writerow(["P_EXACT_100", "Cli D", "Ejecutando", "M", "2026-11-25", "x" * 100])
        w.writerow(["P_CERRADO", "Cli E", "Cerrado", "N", "2026-11-25", short_desc])

        parsed = parse_tabular_bytes(buf.getvalue().encode("utf-8"), "desc_check.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30", nombre_archivo="desc_check.csv", fecha_subida="2026-11-30 10:00:00",
            columnas=parsed["headers"], ac_csm_cols=parsed["ac_csm_cols"], registros=parsed["registros"], db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="personalizada", estado="__ALL__", db_path=self.test_db)
        items = {r["proyecto"]: r for r in dash["views"]["estado_general"]["detalle"]["items"]}
        self.assertEqual(items["P_CLARA"]["desc_general_estado"], "clara")
        self.assertGreaterEqual(items["P_CLARA"]["desc_general_len"], 100)
        self.assertEqual(items["P_IMPRECISA"]["desc_general_estado"], "imprecisa")
        self.assertEqual(items["P_IMPRECISA"]["desc_general_len"], len(short_desc))
        self.assertEqual(items["P_PLACEHOLDER"]["desc_general_estado"], "imprecisa")
        self.assertEqual(items["P_PLACEHOLDER"]["desc_general_len"], 0)
        self.assertEqual(items["P_EXACT_100"]["desc_general_estado"], "clara")
        self.assertEqual(items["P_EXACT_100"]["desc_general_len"], 100)
        self.assertEqual(items["P_CERRADO"]["desc_general_estado"], "no_aplica")

    def test_pulso_valor_five_axes_current_cut_only(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow([
            "Proyecto", "Cliente", "Estado", "Estado General",
            "Color General", "Descripción General",
        ])
        wp.writerow(["P_ACT", "Cli A", "Ejecutando", "H", "Alto", "Prev desc"])
        wp.writerow(["P_SAL", "Cli B", "Ejecutando", "N", "Normal", "Salio desc"])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow([
            "Proyecto", "Cliente", "Estado", "Estado General",
            "Color General", "Color Riesgo", "Color Cronograma", "Color Coste", "Color de las Incidencias",
            "Descripción General", "Descripción Riesgo", "Descripción Cronograma", "Descripción Coste", "Descripción de las Incidencias",
        ])
        wc.writerow([
            "P_ACT", "Cli A", "Ejecutando", "N",
            "Normal", "Medio", "Alto", "", "Normal",
            "Linea 1\r\n\r\n\r\n\r\nLinea 2", "Riesgo detalle", "", "Coste ok", "Sin incidencias",
        ])

        p1 = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "p1.csv")
        p2 = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "p2.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-16", nombre_archivo="p1.csv", fecha_subida="2026-11-16 10:00:00",
            columnas=p1["headers"], ac_csm_cols=p1["ac_csm_cols"], registros=p1["registros"], db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30", nombre_archivo="p2.csv", fecha_subida="2026-11-30 10:00:00",
            columnas=p2["headers"], ac_csm_cols=p2["ac_csm_cols"], registros=p2["registros"], db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="personalizada", db_path=self.test_db)
        det = dash["views"]["estado_general"]["detalle"]
        act_item = det["items"][0]
        self.assertEqual(len(act_item["pulso_valor"]), 5)
        self.assertEqual(
            [r["tipo"] for r in act_item["pulso_valor"]],
            ["General", "Riesgo", "Cronograma", "Coste", "Incidencias"],
        )
        self.assertEqual(
            [r["color"] for r in act_item["pulso_valor"]],
            ["Normal", "Medio", "Alto", "", "Normal"],
        )
        self.assertEqual(act_item["pulso_valor"][0]["descripcion"], "Linea 1\n\nLinea 2")
        self.assertEqual(act_item["pulso_valor"][2]["descripcion"], "")
        # Exited row has no current-cut pulso_valor
        self.assertNotIn("pulso_valor", det["salieron"][0])

    def test_detail_crossfilter_fields_and_removed_drilldown_endpoint(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow([
            "Proyecto", "Cliente", "Tipo de cliente", "Categoría", "Área Geográfica",
            "Tipo de contratación", "Embajador", "Responsable Funcional", "Project Manager",
            "Estado", "Estado General", "Tipo de trabajo", "Programa", "AC Ana",
        ])
        wp.writerow([
            "Proy A1", "Banco Alfa", "Banca", "ADI-Impl", "Perú",
            "Llave en mano", "Emb 1", "Resp 1", "PM 1",
            "Ejecutando", "N", "Proyecto", "Banco Alfa", "AC Ana",
        ])
        wp.writerow([
            "Serv B1", "Banco Beta", "Banca", "SAP-Soporte", "Panamá",
            "Bolsa horas", "Emb 2", "Resp 2", "PM 2",
            "Cerrado", "M", "Servicio", "Banco Beta", "",
        ])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow([
            "Proyecto", "Cliente", "Tipo de cliente", "Categoría", "Área Geográfica",
            "Tipo de contratación", "Embajador", "Responsable Funcional", "Project Manager",
            "Estado", "Estado General", "Tipo de trabajo", "Programa", "AC Ana",
        ])
        wc.writerow([
            "Proy A1", "Banco Alfa", "Banca", "ADI-Impl", "Perú",
            "Llave en mano", "Emb 1", "Resp 1", "PM 1",
            "Ejecutando", "N", "Proyecto", "Banco Alfa", "AC Ana",
        ])
        wc.writerow([
            "Proy A2", "Banco Alfa", "Banca", "SDS-Data", "Perú",
            "Llave en mano", "Emb 1", "Resp 1", "PM 1",
            "Ejecutando", "H", "Proyecto", "Banco Alfa", "",
        ])
        wc.writerow([
            "Serv B2", "Banco Beta", "Banca", "SAP-Soporte", "Panamá",
            "Bolsa horas", "Emb 2", "Resp 2", "PM 2",
            "Ejecutando", "", "Servicio", "Banco Beta", "AC Ana",
        ])
        wc.writerow([
            "Serv B3", "Banco Beta", "Banca", "SAP-Soporte", "Panamá",
            "Bolsa horas", "Emb 2", "Resp 2", "PM 2",
            "Cerrado", "N", "Servicio", "Banco Beta", "",
        ])

        p1 = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "d1.csv")
        p2 = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "d2.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-16", nombre_archivo="d1.csv", fecha_subida="2026-11-16 10:00:00",
            columnas=p1["headers"], ac_csm_cols=p1["ac_csm_cols"], registros=p1["registros"], db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30", nombre_archivo="d2.csv", fecha_subida="2026-11-30 10:00:00",
            columnas=p2["headers"], ac_csm_cols=p2["ac_csm_cols"], registros=p2["registros"], db_path=self.test_db,
        )

        payload = analytics.build_dashboard_payload(
            estado="Ejecutando", db_path=self.test_db
        )
        det = payload["views"]["estado_general"]["detalle"]
        by_proj = {it["proyecto"]: it for it in det["items"]}
        self.assertEqual(set(by_proj.keys()), {"Proy A1", "Proy A2", "Serv B2"})
        self.assertEqual(by_proj["Proy A1"]["tipo_contratacion"], "Llave en mano")
        self.assertEqual(by_proj["Proy A1"]["embajador"], "Emb 1")
        self.assertEqual(by_proj["Proy A1"]["responsable_funcional"], "Resp 1")
        self.assertEqual(by_proj["Proy A1"]["ac_csm"], ["AC Ana"])
        self.assertEqual(by_proj["Proy A2"]["ac_csm"], [])
        self.assertEqual(by_proj["Serv B2"]["tipo_contratacion"], "Bolsa horas")

        # all_estado_items ignores the Ejecutando filter so View 12b (Cerrado, etc.) can cross-filter the detail table
        all_by_proj = {it["proyecto"]: it for it in det["all_estado_items"]}
        self.assertIn("Serv B3", all_by_proj)
        self.assertEqual(all_by_proj["Serv B3"]["estado_inv_actual"], "Cerrado")
        self.assertEqual(all_by_proj["Serv B3"]["embajador"], "Emb 2")

        # Obsolete drilldown backend API/helpers must be removed
        self.assertFalse(hasattr(analytics, "build_drilldown_payload"))
        client = web_app.app.test_client()
        r_gone = client.get("/api/dashboard/drilldown?view_key=pais&label=Per%C3%BA")
        self.assertEqual(r_gone.status_code, 404)

    def test_detail_pais_iso3_and_fallback(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Área Geográfica", "Tipo de Cliente"])
        wp.writerow(["P_SALIO", "Cli Z", "Ejecutando", "M", "República Dominicana", "Banca"])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Área Geográfica", "Tipo de Cliente"])
        wc.writerow(["P_PER", "Cli A", "Ejecutando", "N", "Perú", "Manufactura"])
        wc.writerow(["P_CAM", "Cli B", "Ejecutando", "N", "Centroamérica", "Educación"])
        wc.writerow(["P_TTO", "Cli C", "Ejecutando", "M", "Trinidad y Tobago", "Banca"])
        wc.writerow(["P_NEW_COUNTRY", "Cli D", "Ejecutando", "H", "Belice", "Retail"])
        wc.writerow(["P_DEU", "Cli E", "Ejecutando", "N", "Alemania", "Tecnología"])
        wc.writerow(["P_FALLBACK", "Cli F", "Ejecutando", "N", "Región Andina", "Servicios"])

        p_prev = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "p.csv")
        p_curr = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "c.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30",
            nombre_archivo="p.csv",
            fecha_subida="2026-11-30 10:00:00",
            columnas=p_prev["headers"],
            ac_csm_cols=p_prev["ac_csm_cols"],
            registros=p_prev["registros"],
            db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-12-14",
            nombre_archivo="c.csv",
            fecha_subida="2026-12-14 10:00:00",
            columnas=p_curr["headers"],
            ac_csm_cols=p_curr["ac_csm_cols"],
            registros=p_curr["registros"],
            db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="personalizada", db_path=self.test_db)
        det = dash["views"]["estado_general"]["detalle"]
        items = {r["proyecto"]: r for r in det["items"]}
        sal = {r["proyecto"]: r for r in det["salieron"]}

        self.assertEqual(items["P_PER"]["pais"], "Perú")
        self.assertEqual(items["P_PER"]["pais_iso2"], "PE")
        self.assertEqual(items["P_PER"]["pais_iso3"], "PER")
        self.assertEqual(items["P_PER"]["segmento"], "Manufactura")
        self.assertEqual(items["P_CAM"]["pais_iso2"], "CM")
        self.assertEqual(items["P_CAM"]["pais_iso3"], "CAM")
        self.assertEqual(items["P_CAM"]["segmento"], "Educación")
        self.assertEqual(items["P_TTO"]["pais_iso2"], "TT")
        self.assertEqual(items["P_TTO"]["pais_iso3"], "TTO")
        self.assertEqual(items["P_NEW_COUNTRY"]["pais_iso2"], "BZ")
        self.assertEqual(items["P_NEW_COUNTRY"]["pais_iso3"], "BLZ")
        self.assertEqual(items["P_DEU"]["pais_iso2"], "DE")
        self.assertEqual(items["P_DEU"]["pais_iso3"], "DEU")
        self.assertEqual(items["P_FALLBACK"]["pais_iso2"], "RA")
        self.assertEqual(items["P_FALLBACK"]["pais_iso3"], "RAN")
        self.assertEqual(sal["P_SALIO"]["pais"], "República Dominicana")
        self.assertEqual(sal["P_SALIO"]["pais_iso2"], "DO")
        self.assertEqual(sal["P_SALIO"]["pais_iso3"], "DOM")
        self.assertEqual(sal["P_SALIO"]["segmento"], "Banca")

    def test_detail_five_state_transitions_and_semaforo_label(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Área Geográfica"])
        wp.writerow(["P_REACT", "Cli A", "Cerrado", "N", "República Dominicana"])
        wp.writerow(["P_PAUSA", "Cli B", "Ejecutando", "M", "Venezuela"])
        wp.writerow(["P_CIERRE", "Cli C", "Ejecutando", "N", "Perú"])
        wp.writerow(["P_NO_PRES", "Cli D", "Iniciando", "N", "Colombia"])
        wp.writerow(["P_SEM", "Cli E", "Ejecutando", "", "Panamá"])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow(["Proyecto", "Cliente", "Estado", "Estado General", "Área Geográfica"])
        wc.writerow(["P_REACT", "Cli A", "Ejecutando", "N", "República Dominicana"])
        wc.writerow(["P_PAUSA", "Cli B", "En Espera", "M", "Venezuela"])
        wc.writerow(["P_CIERRE", "Cli C", "Cerrado", "N", "Perú"])
        wc.writerow(["P_INI", "Cli F", "Iniciando", "N", "Chile"])
        wc.writerow(["P_PLA", "Cli G", "Planificando", "N", "México"])
        wc.writerow(["P_SEM", "Cli E", "Ejecutando", "N", "Panamá"])

        p_prev = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "p5.csv")
        p_curr = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "c5.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-30",
            nombre_archivo="p5.csv",
            fecha_subida="2026-11-30 10:00:00",
            columnas=p_prev["headers"],
            ac_csm_cols=p_prev["ac_csm_cols"],
            registros=p_prev["registros"],
            db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-12-14",
            nombre_archivo="c5.csv",
            fecha_subida="2026-12-14 10:00:00",
            columnas=p_curr["headers"],
            ac_csm_cols=p_curr["ac_csm_cols"],
            registros=p_curr["registros"],
            db_path=self.test_db,
        )

        # Even when filtered by Estado="Ejecutando", transiciones_estado exposes all 5-state movements
        dash = build_dashboard_payload(mode="personalizada", estado="Ejecutando", db_path=self.test_db)
        det = dash["views"]["estado_general"]["detalle"]
        items = {r["proyecto"]: r for r in det["items"]}
        trans = {r["proyecto"]: r for r in det["transiciones_estado"]}

        self.assertEqual(items["P_REACT"]["estado_inv_anterior"], "Cerrado")
        self.assertEqual(items["P_REACT"]["estado_inv_actual"], "Ejecutando")
        self.assertEqual(items["P_SEM"]["cambio"], "cambio")
        self.assertEqual(items["P_SEM"]["cambio_label"], "🚦 Cambió")

        self.assertEqual(trans["P_REACT"]["estado_inv_anterior"], "Cerrado")
        self.assertEqual(trans["P_REACT"]["estado_inv_actual"], "Ejecutando")
        self.assertEqual(trans["P_PAUSA"]["estado_inv_anterior"], "Ejecutando")
        self.assertEqual(trans["P_PAUSA"]["estado_inv_actual"], "En Espera")
        self.assertEqual(trans["P_CIERRE"]["estado_inv_anterior"], "Ejecutando")
        self.assertEqual(trans["P_CIERRE"]["estado_inv_actual"], "Cerrado")
        self.assertEqual(trans["P_INI"]["estado_inv_anterior"], "No presente")
        self.assertEqual(trans["P_INI"]["estado_inv_actual"], "Iniciando")
        self.assertEqual(trans["P_PLA"]["estado_inv_anterior"], "No presente")
        self.assertEqual(trans["P_PLA"]["estado_inv_actual"], "Planificando")
        self.assertEqual(trans["P_NO_PRES"]["estado_inv_anterior"], "Iniciando")
        self.assertEqual(trans["P_NO_PRES"]["estado_inv_actual"], "No presente")
        self.assertEqual(trans["P_NO_PRES"]["cambio_label"], "—")
        self.assertNotIn("P_SEM", trans)

    def test_contratacion_esfuerzo_and_vista19_granularity(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow(["Proyecto", "Cliente", "Estado", "Tipo de trabajo", "Tipo de Contratación", "Horas APP3", "Presupuesto"])
        wp.writerow(["Proy Alfa", "Cli 1", "Ejecutando", "Proyecto", "Full Scope", "1.000,50", "2.000,00"])
        wp.writerow(["Proy Beta", "Cli 1", "Ejecutando", "Proyecto", "Full Scope", "250,00", "500,00"])
        wp.writerow(["Serv Bolsa", "Cli 2", "Ejecutando", "Servicio", "Prepaid Bundle", "800,00", "1.000,00"])
        wp.writerow(["Serv CambioEstado", "Cli 3", "Planificando", "Servicio", "Staffing", "400,00", ""])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow(["Proyecto", "Cliente", "Estado", "Tipo de trabajo", "Tipo de Contratación", "Horas APP3", "Presupuesto"])
        wc.writerow(["Proy Alfa", "Cli 1", "Ejecutando", "Proyecto", "Full Scope", "1.500,50", "2.000,00"])
        wc.writerow(["Proy Beta", "Cli 1", "Ejecutando", "Proyecto", "Full Scope", "250,00", "500,00"])
        wc.writerow(["Serv Bolsa", "Cli 2", "Ejecutando", "Servicio", "Prepaid Bundle", "900,00", "1.000,00"])
        wc.writerow(["Serv CambioEstado", "Cli 3", "Ejecutando", "Servicio", "Staffing", "450,00", ""])
        wc.writerow(["Proy Nuevo", "Cli 4", "Ejecutando", "Proyecto", "Full Scope", "320,25", ""])

        p_prev = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "p_esf.csv")
        p_curr = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "c_esf.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-02",
            nombre_archivo="p_esf.csv",
            fecha_subida="2026-11-02 10:00:00",
            columnas=p_prev["headers"],
            ac_csm_cols=p_prev["ac_csm_cols"],
            registros=p_prev["registros"],
            db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-09",
            nombre_archivo="c_esf.csv",
            fecha_subida="2026-11-09 10:00:00",
            columnas=p_curr["headers"],
            ac_csm_cols=p_curr["ac_csm_cols"],
            registros=p_curr["registros"],
            db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="semanal", estado="Ejecutando", db_path=self.test_db)
        tc = dash["views"]["tipo_contratacion"]
        self.assertIn("esfuerzo", tc)
        self.assertAlmostEqual(tc["esfuerzo"]["prev_total"], 2050.5)
        self.assertAlmostEqual(tc["esfuerzo"]["curr_total"], 3420.75)
        tc_rows = {r["label"]: r for r in tc["rows"]}
        self.assertEqual(tc_rows["Full Scope"]["curr"], 3)
        self.assertAlmostEqual(tc_rows["Full Scope"]["esfuerzo_curr"], 2070.75)

        esf = dash["views"]["esfuerzo_invertido"]
        self.assertTrue(esf["has_prev"])
        self.assertEqual(esf["periodo_info"]["unit_plural"], "semanas")
        self.assertEqual(esf["periodo_info"]["dias_entre_cortes"], 7)

        # Proyectos con base previa: Proy Alfa (+500h) y Proy Beta (0h); Proy Nuevo va a sin_base_previa
        proy_items = {r["proyecto"]: r for r in esf["proyectos"]["items"]}
        self.assertEqual(set(proy_items.keys()), {"Proy Alfa", "Proy Beta"})
        self.assertAlmostEqual(proy_items["Proy Alfa"]["delta_horas"], 500.0)
        self.assertAlmostEqual(proy_items["Proy Alfa"]["horas_restantes"], 499.5)
        self.assertAlmostEqual(proy_items["Proy Alfa"]["periodos_restantes"], 1.0)
        self.assertAlmostEqual(proy_items["Proy Beta"]["horas_restantes"], 250.0)
        self.assertEqual(esf["proyectos"]["con_incremento_count"], 1)
        self.assertEqual(esf["proyectos"]["sin_incremento_count"], 1)

        # Servicios con base previa: Serv Bolsa (+100h, 100h restantes)
        serv_items = {r["proyecto"]: r for r in esf["servicios"]["items"]}
        self.assertEqual(set(serv_items.keys()), {"Serv Bolsa"})
        self.assertAlmostEqual(serv_items["Serv Bolsa"]["delta_horas"], 100.0)
        self.assertAlmostEqual(serv_items["Serv Bolsa"]["horas_restantes"], 100.0)
        self.assertAlmostEqual(serv_items["Serv Bolsa"]["periodos_restantes"], 1.0)

        # Ingresos nuevos sin base previa (Proy Nuevo + Serv CambioEstado)
        sin_base = esf["sin_base_previa"]
        self.assertEqual(sin_base["total"], 2)
        self.assertEqual(sin_base["proyectos"][0]["proyecto"], "Proy Nuevo")
        self.assertEqual(sin_base["proyectos"][0]["motivo"], "Nuevo en el corte")
        self.assertEqual(sin_base["servicios"][0]["proyecto"], "Serv CambioEstado")
        self.assertIn("Planificando", sin_base["servicios"][0]["motivo"])

        # PPTX exporter supports 2x2 grid for Vista 4 (4 charts) and Vista 19
        import base64
        from pptx_exporter import build_pptx_bytes
        img_buf = io.BytesIO()
        Image.new("RGB", (200, 120), color=(5, 84, 157)).save(img_buf, format="PNG")
        data_url = "data:image/png;base64," + base64.b64encode(img_buf.getvalue()).decode("ascii")
        pptx_bytes = build_pptx_bytes({
            "mode": "semanal",
            "portafolio": "__ALL__",
            "prev_label": "2026-11-02",
            "curr_label": "2026-11-09",
            "estado": "Ejecutando",
            "tipo_trabajo": "__ALL__",
            "include_cover": True,
            "include_tables": True,
            "kpis": dash["kpis"],
            "slides": [
                {
                    "id": "sec-contratacion",
                    "title": "4. Tipo de Contratación",
                    "subtitle": "SPP y Esfuerzo",
                    "layout": "grid_2x2",
                    "images": [
                        {"caption": "SPP Pie", "data_url": data_url},
                        {"caption": "SPP Bar", "data_url": data_url},
                        {"caption": "Esf Pie", "data_url": data_url},
                        {"caption": "Esf Bar", "data_url": data_url},
                    ],
                    "tables": [],
                },
                {
                    "id": "sec-esfuerzo-invertido",
                    "title": "5. Esfuerzo Invertido por Periodo - Todos",
                    "chart_title": "5. Top 10 · Esfuerzo Invertido por Periodo - Todos",
                    "subtitle": "Proyectos vs Servicios",
                    "layout": "side_by_side",
                    "images": [
                        {"caption": "Proyectos · Top 10", "data_url": data_url},
                        {"caption": "Servicios · Top 10", "data_url": data_url},
                    ],
                    "tables": [],
                    "detail_tables": [
                        {
                            "title": "Detalle completo de Esfuerzo Invertido · 2026-11-02 vs 2026-11-09 (2 SPP)",
                            "kind": "esfuerzo_detail",
                            "num_cols": [0, 5, 6, 7, 8, 9],
                            "restante_col": 10,
                            "headers": ["#", "Tipo", "Proyecto / Servicio", "Cliente", "Contratación", "Ant. (2026-11-02)", "Act. (2026-11-09)", "Δ (h)", "% Δ", "Presupuesto (% cons.)", "Estimado restante"],
                            "col_widths_pct": [0.030, 0.068, 0.215, 0.145, 0.115, 0.072, 0.072, 0.068, 0.045, 0.085, 0.085],
                            "rows": [
                                ["1", "Proyecto", "Proy A", "Cli 1", "Full Scope", "100 h", "250 h", "+150 h", "75%", "200 h (125%)", "50 h > Presupuesto"],
                                ["2", "Servicio", "Serv B", "Cli 2", "Mantenimiento", "50 h", "100 h", "+50 h", "25%", "300 h (33.3%)", "200 h restantes"],
                            ],
                            "footer": ["", "Total", "2 SPP", "—", "—", "150 h", "350 h", "+200 h", "—", "—", "—"],
                        }
                    ],
                },
            ],
        })
        prs = Presentation(io.BytesIO(pptx_bytes))
        # 4 start + 1 KPI cover + 2 chart slides + 1 esfuerzo detail slide + 3 end = 11 slides
        self.assertEqual(len(prs.slides), 11)
        esf_chart_texts = "\n".join(sh.text for sh in prs.slides[6].shapes if sh.has_text_frame)
        self.assertIn("5. Top 10 · Esfuerzo Invertido por Periodo", esf_chart_texts)
        esf_detail_tbl = next(sh.table for sh in prs.slides[7].shapes if sh.has_table)
        esf_slide_texts = "\n".join(sh.text for sh in prs.slides[7].shapes if sh.has_text_frame)
        self.assertIn("(2 SPP)", esf_slide_texts)
        self.assertEqual(esf_detail_tbl.cell(3, 2).text, "2 SPP")
        self.assertEqual(esf_detail_tbl.cell(1, 10).text, "50 h > Presupuesto")
        self.assertEqual(esf_detail_tbl.cell(2, 10).text, "200 h restantes")
        from pptx_exporter import GREEN_BG, RED_BG
        self.assertEqual(esf_detail_tbl.cell(1, 10).fill.fore_color.rgb, RED_BG)
        self.assertEqual(esf_detail_tbl.cell(2, 10).fill.fore_color.rgb, GREEN_BG)

    def test_survey_links_and_dynamic_qr_slide(self) -> None:
        import base64

        client = web_app.app.test_client()

        # Invalid URL without http(s) is rejected
        r_bad = client.put(
            "/api/survey-links",
            json={"links": {"clients": "not-a-url"}},
        )
        self.assertEqual(r_bad.status_code, 400)

        # Save valid URLs for the closed 5-portfolio + __ALL__ set (unknown keys ignored)
        r_put = client.put(
            "/api/survey-links",
            json={
                "links": {
                    "clients": "https://example.com/encuesta-clients",
                    "sap": "https://example.com/encuesta-sap",
                    "staffing": "https://example.com/encuesta-staffing",
                    "inhouse": "https://example.com/encuesta-inhouse",
                    "cell": "https://example.com/encuesta-cell",
                    "__ALL__": "https://example.com/encuesta-todos",
                    "UnknownKey": "https://example.com/ignored",
                }
            },
        )
        self.assertEqual(r_put.status_code, 200)
        links_saved = r_put.get_json()["links"]
        self.assertEqual(links_saved["clients"], "https://example.com/encuesta-clients")
        self.assertEqual(links_saved["staffing"], "https://example.com/encuesta-staffing")
        self.assertEqual(links_saved["cell"], "https://example.com/encuesta-cell")
        self.assertNotIn("UnknownKey", links_saved)

        r_get = client.get("/api/survey-links")
        self.assertEqual(r_get.status_code, 200)
        self.assertEqual(
            r_get.get_json()["links"]["sap"],
            "https://example.com/encuesta-sap",
        )

        # Export PPTX for 'sap' -> Slide 6 (index -3) has dynamic title, white hyperlink, and 2 pictures (bg + QR)
        img_buf = io.BytesIO()
        Image.new("RGB", (300, 200), color=(5, 84, 157)).save(img_buf, format="PNG")
        data_url = "data:image/png;base64," + base64.b64encode(img_buf.getvalue()).decode("ascii")

        r_ppt = client.post(
            "/api/export/pptx",
            json={
                "filename": "Encuesta_SAP.pptx",
                "mode": "quincenal",
                "portafolio": "sap",
                "prev_label": "2026-11-30",
                "curr_label": "2026-12-14",
                "estado": "__ALL__",
                "tipo_trabajo": "__ALL__",
                "include_cover": False,
                "include_tables": False,
                "kpis": {},
                "slides": [
                    {
                        "id": "sec-pais",
                        "title": "1. Distribución - SAP",
                        "subtitle": "Prueba",
                        "layout": "single",
                        "images": [{"caption": "Mapa", "data_url": data_url}],
                    }
                ],
            },
        )
        self.assertEqual(r_ppt.status_code, 200)
        prs = Presentation(io.BytesIO(r_ppt.data))
        # Theme hlink/folHlink must be white (#FFFFFF) so hyperlink text stays white
        from lxml import etree
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        from pptx.oxml.ns import qn

        theme_part = prs.slide_masters[0].part.part_related_by(RT.THEME)
        theme_root = etree.fromstring(theme_part.blob)
        hlink_clr = theme_root.find(f".//{qn('a:hlink')}/{qn('a:srgbClr')}")
        fol_clr = theme_root.find(f".//{qn('a:folHlink')}/{qn('a:srgbClr')}")
        self.assertIsNotNone(hlink_clr)
        self.assertIsNotNone(fol_clr)
        self.assertEqual(hlink_clr.get("val"), "FFFFFF")
        self.assertEqual(fol_clr.get("val"), "FFFFFF")

        # 4 start + 1 chart + 3 end = 8 slides; Slide 6 is index -3
        self.assertEqual(len(prs.slides), 8)
        chart_texts = "\n".join(sh.text for sh in prs.slides[4].shapes if sh.has_text_frame)
        self.assertIn("Fuente: Portafolio SAP Projects - Todos los estados", chart_texts)
        survey_slide = prs.slides[-3]
        survey_texts = "\n".join(
            sh.text for sh in survey_slide.shapes if sh.has_text_frame
        )
        self.assertIn("Medición del Nivel de Satisfacción Portafolio SAP Projects", survey_texts)
        self.assertIn("https://example.com/encuesta-sap", survey_texts)
        survey_runs = [
            r
            for sh in survey_slide.shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        survey_title_run = next(
            r for r in survey_runs if "Medición del Nivel de Satisfacción" in r.text
        )
        self.assertEqual(survey_title_run.font.name, "Arial Black")
        self.assertEqual(survey_title_run.font.size.pt, 28)
        survey_body_run = next(
            r for r in survey_runs if "A continuación, enlace y código QR" in r.text
        )
        self.assertEqual(survey_body_run.font.name, "Arial")
        self.assertEqual(survey_body_run.font.size.pt, 18)
        hyperlinks = [
            r.hyperlink.address
            for sh in survey_slide.shapes
            if sh.has_text_frame
            for p in sh.text_frame.paragraphs
            for r in p.runs
            if r.hyperlink and r.hyperlink.address
        ]
        self.assertIn("https://example.com/encuesta-sap", hyperlinks)
        pics = [sh for sh in survey_slide.shapes if sh.shape_type == 13]
        self.assertEqual(len(pics), 2)  # 6.jpg background + generated QR PNG

    def test_exact_decimal_hours_no_rounding(self) -> None:
        buf_prev = io.StringIO()
        wp = csv.writer(buf_prev, delimiter=";")
        wp.writerow(["Proyecto", "Cliente", "Estado", "Tipo de trabajo", "Tipo de Contratación", "Horas APP3", "Presupuesto"])
        wp.writerow(["P1", "C1", "Ejecutando", "Proyecto", "Full Scope", "0,25", "10,00"])
        wp.writerow(["P2", "C1", "Ejecutando", "Proyecto", "Full Scope", "0,75", "10,00"])
        wp.writerow(["S1", "C2", "Ejecutando", "Servicio", "Bolsa", "2,50", "5,00"])

        buf_curr = io.StringIO()
        wc = csv.writer(buf_curr, delimiter=";")
        wc.writerow(["Proyecto", "Cliente", "Estado", "Tipo de trabajo", "Tipo de Contratación", "Horas APP3", "Presupuesto"])
        wc.writerow(["P1", "C1", "Ejecutando", "Proyecto", "Full Scope", "0,50", "10,00"])
        wc.writerow(["P2", "C1", "Ejecutando", "Proyecto", "Full Scope", "1,50", "10,00"])
        wc.writerow(["S1", "C2", "Ejecutando", "Servicio", "Bolsa", "12,75", "15,00"])

        p_prev = parse_tabular_bytes(buf_prev.getvalue().encode("utf-8"), "p_dec.csv")
        p_curr = parse_tabular_bytes(buf_curr.getvalue().encode("utf-8"), "c_dec.csv")
        db.insert_corte_with_rows(
            fecha_corte="2026-11-02",
            nombre_archivo="p_dec.csv",
            fecha_subida="2026-11-02 10:00:00",
            columnas=p_prev["headers"],
            ac_csm_cols=p_prev["ac_csm_cols"],
            registros=p_prev["registros"],
            db_path=self.test_db,
        )
        db.insert_corte_with_rows(
            fecha_corte="2026-11-09",
            nombre_archivo="c_dec.csv",
            fecha_subida="2026-11-09 10:00:00",
            columnas=p_curr["headers"],
            ac_csm_cols=p_curr["ac_csm_cols"],
            registros=p_curr["registros"],
            db_path=self.test_db,
        )

        dash = build_dashboard_payload(mode="personalizada", db_path=self.test_db)
        tc_esf = dash["views"]["tipo_contratacion"]["esfuerzo"]
        tc_rows = {r["label"]: r for r in tc_esf["rows"]}
        # 0.25 + 0.75 = 1.00; 0.50 + 1.50 = 2.00; 2.50 -> 12.75 = +10.25
        self.assertEqual(tc_rows["Full Scope"]["prev"], 1.0)
        self.assertEqual(tc_rows["Full Scope"]["curr"], 2.0)
        self.assertEqual(tc_rows["Full Scope"]["delta"], 1.0)
        self.assertEqual(tc_rows["Bolsa"]["prev"], 2.5)
        self.assertEqual(tc_rows["Bolsa"]["curr"], 12.75)
        self.assertEqual(tc_rows["Bolsa"]["delta"], 10.25)
        self.assertEqual(tc_esf["prev_total"], 3.5)
        self.assertEqual(tc_esf["curr_total"], 14.75)
        self.assertEqual(tc_esf["total_delta"], 11.25)

        esf = dash["views"]["esfuerzo_invertido"]
        self.assertEqual(esf["proyectos"]["total_horas_prev"], 1.0)
        self.assertEqual(esf["proyectos"]["total_horas_curr"], 2.0)
        self.assertEqual(esf["proyectos"]["total_delta_horas"], 1.0)
        self.assertEqual(esf["servicios"]["total_horas_prev"], 2.5)
        self.assertEqual(esf["servicios"]["total_horas_curr"], 12.75)
        self.assertEqual(esf["servicios"]["total_delta_horas"], 10.25)

        app_js = (Path(__file__).resolve().parent / "static" / "app.js").read_text(encoding="utf-8")
        self.assertNotIn("decimals: 0", app_js)
        self.assertIn("function formatHours(val, { decimals = 2, withUnit = true } = {})", app_js)


if __name__ == "__main__":
    unittest.main(verbosity=2)
