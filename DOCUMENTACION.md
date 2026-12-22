# Documentación Técnica — SybFuture GTM VSA – Inspección de Portafolio

Guía técnica completa del sistema **SybFuture GTM VSA – Inspección de Portafolio**, redactada para que cualquier revisor técnico o funcional pueda auditar la arquitectura, las reglas de negocio, los filtros, la base de datos, los endpoints REST, el motor analítico, el frontend y la exportación a PowerPoint.

---

## 1. Visión General y Estructura del Proyecto

La aplicación es un sistema web local en Python (**Flask** + **SQLite**) con una SPA estática (**HTML / CSS / JavaScript** + **Plotly** offline) diseñada para:
1. Importar cortes quincenales exportados de Talaia (`.csv`, `.xlsx` o `.xlsm`) y almacenarlos históricamente en SQLite.
2. Comparar dos cortes o periodos (9 granularidades: personalizada, semanal, quincenal, mensual, bimestral, trimestral, cuatrimestral, semestral, anual) con recuentos distintos (`COUNT(DISTINCT ...)`) sobre **4 KPIs** y **13 vistas gerenciales**.
3. Segmentar el análisis por **Visor / Portafolio** (selección múltiple sobre los 5 portafolios oficiales), **Estado** (selección múltiple) y **Tipo de trabajo**.
4. Auditar la calidad y vigencia de los informes de estado (**regla de 31 días** y **umbral de 100 caracteres en Descripción General**) para proyectos en operación o en transición de cierre/pausa.
5. Exportar vistas individuales o informes completos personalizables a **PowerPoint (`.pptx`) 16:9** usando plantillas corporativas fijas (`PPT_IMG/1.jpg`–`8.jpg`), enlaces configurables y generación dinámica de código QR.

```text
ReportePython GTM/
├── app.py                  # Servidor Flask, rutas REST, validaciones HTTP y arranque local
├── db.py                   # Capa de persistencia SQLite (cortes, registros, portafolio_encuestas)
├── importer.py             # Parser flexible de CSV/XLSX, normalización de encabezados y columnas AC/CSM
├── analytics.py            # Reglas de 5 portafolios, periodos, filtros, KPIs, esfuerzo y vistas
├── pptx_exporter.py        # Generador PowerPoint (.pptx) 16:9 sobre plantillas PPT_IMG + QR dinámico
├── test_app.py             # Suite de 17 pruebas automatizadas unitarias y de integración (unittest)
├── iniciar.bat             # Lanzador Windows (verifica Python, instala requirements.txt y ejecuta app.py)
├── requirements.txt        # flask>=3.0.0, openpyxl>=3.1.2, python-pptx>=1.0.0, qrcode>=8.0
├── PPT_IMG/                # Plantillas 16:9 corporativas (1.jpg..8.jpg) para portada, fondo interno y cierre
├── data/
│   └── vsa.db              # Base de datos SQLite local (creada/actualizada automáticamente en runtime)
└── static/
    ├── index.html          # Maquetación SPA (Dashboard, Histórico, tuerca de encuestas y modales)
    ├── styles.css          # Paleta Sybven, dropdowns múltiples, tablas, chips y modales
    ├── app.js              # Estado global, llamadas REST, Plotly, tablas pivote, esfuerzo y captura PPT
    ├── sybven-logo.png     # Logotipo corporativo usado en cabecera web
    └── vendor/
        └── plotly.min.js   # Librería Plotly embebida para operar 100% offline
```

---

## 2. Reglas de Negocio y Filtros del Dashboard

Todos los filtros del dashboard se evalúan sobre el universo de filas de los cortes seleccionados (`Periodo Anterior` y `Periodo Actual`) antes de calcular los KPIs y las 12 vistas.

### 2.1. Visor / Portafolio (`portafolio` — selector múltiple `#portafolio-dropdown`)

Es el primer filtro de segmentación en la barra superior (arranca en **`Todos los portafolios`** y permite combinar cualquier subconjunto de los 5 portafolios mediante checkboxes, igual que `Estado`). Evalúa cada registro en `analytics.py` (`_matches_single_portafolio` y `_matches_portafolio`) inspeccionando **`Programa`**, **`Categoría`** y **`Tipo de Contratación`**, normalizados a minúsculas con espacios colapsados:

- Prefijos de programas internos: `INTERNAL_PROGRAM_PREFIXES = ("sybven", "sybfuture")`
- Prefijos de categoría SAP: `SAP_INCLUDED_CAT_PREFIXES = ("csi", "sap ies")`
- Prefijo de contrato Staffing: `STAFFING_CONTRACT_PREFIX = "staffing"`
- Programas incluidos en HH In-house: `INHOUSE_INCLUDED_PROGRAMS = ("sybfuture business evolution", "sybfuture digital evolution", "sybfuture organizational evolution")`

| Clave en API | Etiqueta en UI | Regla exacta aplicada sobre cada fila |
| :--- | :--- | :--- |
| `"__ALL__"` *(o los 5 marcados)* | **Todos los portafolios** | Sin filtro de portafolio (retorna `True` para todas las filas). |
| `"clients"` | **01 Clients Projects** | `Programa` **NO** inicia con `Sybfuture`/`Sybven` **Y** `Categoría` **NO** inicia con `CSI`/`SAP IES` **Y** `Tipo de Contratación` **NO** inicia con `Staffing`. |
| `"sap"` | **02 SAP Projects** | `Programa` **NO** inicia con `Sybfuture`/`Sybven` **Y** `Categoría` **SÍ** inicia con `CSI` o `SAP IES` **Y** `Tipo de Contratación` **NO** inicia con `Staffing`. |
| `"staffing"` | **03 Staffing Services** | `Programa` **NO** inicia con `Sybfuture`/`Sybven` **Y** todas las categorías **Y** `Tipo de Contratación` inicia con `Staffing`. |
| `"inhouse"` | **04 HH In-house Projects** | `Programa` inicia con `Sybfuture Business Evolution`, `Sybfuture Digital Evolution` o `Sybfuture Organizational Evolution`, todas las categorías y todos los tipos de contrato. |
| `"cell"` | **05 Cell Initiatives** | `Programa` inicia con `Sybven`, todas las categorías y todos los tipos de contrato. |

Al combinar varios portafolios (por ejemplo `?portafolio=clients&portafolio=sap`), una fila entra si cumple con cualquiera de los seleccionados. El nombre del portafolio activo (o combinación) se añade al título de las vistas en pantalla y en el `.pptx`.

### 2.2. Granularidad y Comparativa de Periodos (`mode`, `prev_key`, `curr_key`)

Controlado por los desplegables `#select-mode`, `#select-prev` y `#select-curr` (`select_periods` en `analytics.py`):

- **`personalizada`** *(por defecto)*: muestra todos los cortes cargados 1 a 1 ordenados por `(fecha_corte, id)` sin agrupar (`key = str(id)`, `label = fecha_corte`), para comparar libremente cualquier par de cortes.
- **`semanal`**: agrupa por semana calendario ISO (`YYYY-Www`) y toma el último corte disponible de cada semana.
- **`quincenal`**: agrupa por quincena del mes (`YYYY-MM-Q1` para días 1–15; `YYYY-MM-Q2` para días 16–fin de mes) y toma el último corte de cada quincena.
- **`mensual`**: agrupa los cortes por mes (`YYYY-MM`) y toma el último corte disponible de cada mes (`MAX(fecha_corte)`).
- **`bimestral`**: agrupa por bimestre calendario (`YYYY-B1`..`B6`, cada 2 meses) y toma el último corte de cada bimestre.
- **`trimestral`**: agrupa por trimestre calendario (`YYYY-T1`..`T4`, cada 3 meses) y toma el último corte de cada trimestre.
- **`cuatrimestral`**: agrupa por cuatrimestre calendario (`YYYY-C1`..`C3`, cada 4 meses) y toma el último corte de cada cuatrimestre.
- **`semestral`**: agrupa por semestre calendario (`YYYY-S1`..`S2`, cada 6 meses) y toma el último corte de cada semestre.
- **`anual`**: agrupa los cortes por año (`YYYY`) y toma el último corte disponible de cada año (`MAX(fecha_corte)`).
- **Selección por defecto:** `curr_period` es el último periodo disponible; `prev_period` es el periodo inmediatamente anterior (o `None` si solo existe un periodo o si el usuario elige `"(Sin periodo anterior)"` con `prev_key="__NONE__"`).

### 2.3. Estado (`estado` — selector múltiple por checkboxes)

Controlado por `#estado-dropdown` / `#estado-checkbox-menu` (arranca en **`Todos los estados`**, `"__ALL__"`).

- Permite marcar uno o varios estados simultáneamente (por ejemplo: `Ejecutando` + `En Espera`, `Iniciando` + `Planificando`, o la casilla maestra `Todos los estados`).
- `analytics._normalize_estado_param(estado)` normaliza entradas en string único, lista de strings (`?estado=A&estado=B` en HTTP), cadena separada por comas, `"__ALL__"` (sin filtro) o `"__NONE__"` (0 filas).
- **Excepción en Vista 12 (`estados_inversion`):** la sub-gráfica *Distribución por Estado (Todos los registros)* ignora intencionalmente el filtro `estado` (manteniendo `portafolio` y `tipo_trabajo`) para mostrar siempre el panorama completo por estado del corte.

### 2.4. Tipo de trabajo (`tipo_trabajo_override` — `#select-tipo`)

| Valor en API | Etiqueta en UI | Comportamiento en Vistas 1–6 y 12 | Comportamiento en Vistas 7–11 (divididas en 2 paneles) |
| :--- | :--- | :--- | :--- |
| `"__ALL__"` *(por defecto; también acepta `"__DEFAULT__"`) * | **Todos** | Incluye `Proyecto` + `Servicio`. | Mantiene la separación por panel: panel izquierdo solo **`Proyecto`** y panel derecho solo **`Servicio`**. |
| `"Proyecto"` | **Solo proyectos** | Filtra únicamente registros con `Tipo de trabajo = "Proyecto"`. | Ambos paneles filtran únicamente `Proyecto`. |
| `"Servicio"` | **Solo servicios** | Filtra únicamente registros con `Tipo de trabajo = "Servicio"`. | Ambos paneles filtran únicamente `Servicio`. |

---

## 3. Flujo de Datos End-to-End y API REST (`app.py`)

### 3.1. Flujo General

1. **Carga y Previsualización:** el usuario sube un `.csv`, `.xlsx` o `.xlsm` con su `fecha_corte` en la pestaña **Histórico**. `POST /api/cortes/preview` analiza cabeceras y compara contra el corte previo; `POST /api/cortes` valida campos obligatorios y persiste el corte de forma atómica en SQLite.
2. **Consulta Analítica:** al abrir **Dashboard** o cambiar cualquier filtro, `app.js` invoca `GET /api/dashboard`, `analytics.py` calcula KPIs y las 12 vistas, y el frontend dibuja tablas y gráficas Plotly.
3. **Entregable PowerPoint:** al pulsar **Exportar Gráfico** (por vista) o **Exportar este informe** (**Exportar rápido** / **Editar exportación**), `app.js` renderiza cada gráfica Plotly fuera de pantalla a PNG (`scale: 2`), envía imágenes, KPIs, tablas opcionales y el detalle completo de Estado General a `POST /api/export/pptx`, y `pptx_exporter.py` devuelve el archivo `.pptx` descargable.

### 3.2. Endpoints Expuestos

Configuración Flask: `static/` servido en `/static`, `MAX_CONTENT_LENGTH = 50 MB`, puerto automático entre `8050` y `8069` en `127.0.0.1` (`_find_open_port`).

| Método y Ruta | Función | Parámetros / Cuerpo | Respuesta y Códigos HTTP |
| :--- | :--- | :--- | :--- |
| `GET /` | `index()` | — | Sirve `static/index.html`. |
| `GET /api/health` | `health()` | — | `200` `{"status": "ok"}`. |
| `GET /api/cortes` | `api_list_cortes()` | — | `200` `{"cortes": [...]}` ordenados `fecha_corte DESC, id DESC`. |
| `POST /api/cortes/preview` | `api_preview_corte()` | `multipart/form-data`: `archivo`, `fecha_corte` (opc.), `sheet_name` (opc.). | `200` con `filename`, `total_filas`, `total_columnas`, `meta`, `ac_csm_cols`, `missing_required`, `nuevas_cols_vs_ultimo`, `ausentes_cols_vs_ultimo`, `fecha_existe`, `corte_existente`. `400` si falta archivo o falla lectura. |
| `POST /api/cortes` | `api_upload_corte()` | `multipart/form-data`: `archivo`, `fecha_corte` (`YYYY-MM-DD`), `reemplazar` (`true`/`false`), `sheet_name` (opc.). | `200` con `ok`, `corte_id`, `fecha_corte`, `total_filas`, `total_columnas`, `ac_csm_cols`. `400` si falta fecha/formato/obligatorias; `409` si fecha duplicada sin `reemplazar`. |
| `PATCH` / `PUT /api/cortes/<int:corte_id>` | `api_update_corte()` | JSON: `{"fecha_corte": "YYYY-MM-DD"}`. | `200` `{"ok": true, "corte": {...}}`. `400` formato inválido, `404` no existe, `409` fecha duplicada. |
| `DELETE /api/cortes/ultimo` | `api_delete_latest()` | — | `200` `{"ok": true, "deleted": {...}}` (borra `ORDER BY id DESC LIMIT 1`). `404` si no hay cortes. |
| `DELETE /api/cortes/<int:corte_id>` | `api_delete_corte()` | — | `200` `{"ok": true, "deleted": {...}}` (cascada sobre `registros`). `404` si no existe. |
| `GET /api/dashboard` | `api_dashboard()` | Query: `mode`, `portafolio` (repetible vía `getlist`: `__ALL__`, `__NONE__`, `clients`, `sap`, `staffing`, `inhouse`, `cell`), `prev_key`, `curr_key`, `estado` (repetible vía `getlist`), `tipo_trabajo_override`. | `200` con payload analítico completo (`has_data`, `mode`, `periods`, `prev_period`, `curr_period`, `filters`, `kpis`, `views`). `400` si `mode` o `portafolio` inválido. |
| `GET /api/survey-links` | `api_get_survey_links()` | — | `200` `{"links": {"clients": ..., "sap": ..., "staffing": ..., "inhouse": ..., "cell": ..., "__ALL__": ...}}`. |
| `PUT /api/survey-links` | `api_save_survey_links()` | JSON: `{"links": {<portafolio>: "https://..."}}`. | `200` `{"status": "ok", "links": {...}}`. `400` si alguna URL no inicia con `http://` o `https://`. |
| `POST /api/export/pptx` | `api_export_pptx()` | JSON con `filename`, `mode`, `portafolio`, `prev_label`, `curr_label`, `estado`, `tipo_trabajo`, `include_cover`, `include_tables`, `kpis`, `slides`, `survey_url` (opc.; se resuelve desde BD si se omite). | `200` binario `.pptx` (`application/vnd.openxmlformats-officedocument.presentationml.presentation`). `400` si JSON inválido o `slides` vacío; `500` ante error interno. |

---

## 4. Arquitectura de Módulos Backend

### 4.1. `db.py` — Persistencia SQLite

Archivo por defecto: `data/vsa.db`. Conexiones con `row_factory = sqlite3.Row`, `PRAGMA foreign_keys = ON` y `PRAGMA journal_mode = WAL`, gestionadas mediante el context manager transaccional `db_session` (`commit` o `rollback` automático).

#### Tablas e Índices

1. **`cortes`**:
   - `id` (`INTEGER PRIMARY KEY AUTOINCREMENT`)
   - `fecha_corte` (`TEXT NOT NULL UNIQUE`)
   - `nombre_archivo` (`TEXT NOT NULL`)
   - `fecha_subida` (`TEXT NOT NULL`)
   - `total_filas` (`INTEGER NOT NULL`)
   - `columnas_json` (`TEXT NOT NULL`) — Lista JSON de encabezados exactos del archivo importado.
   - `ac_csm_cols_json` (`TEXT NOT NULL`) — Lista JSON de columnas dinámicas detectadas (`AC ` / `CSM `).

2. **`registros`**:
   - `id` (`INTEGER PRIMARY KEY AUTOINCREMENT`)
   - `corte_id` (`INTEGER NOT NULL REFERENCES cortes(id) ON DELETE CASCADE`)
   - Columnas canónicas consultables: `proyecto`, `cliente`, `tipo_cliente`, `categoria`, `area_geografica`, `tipo_contratacion`, `embajador`, `responsable_funcional`, `project_manager`, `estado`, `estado_general`, `tipo_trabajo`, `programa`.
   - `ac_csm_json` (`TEXT NOT NULL`) — Diccionario `{columna_especialista: valor}` solo con asignaciones no vacías.
   - `datos_json` (`TEXT NOT NULL`) — Fila original íntegra en JSON (preserva todas las columnas del archivo original, incluidas columnas futuras o específicas de Talaia).

3. **`portafolio_encuestas`**:
   - `portafolio` (`TEXT PRIMARY KEY`) — Claves fijas (`clients`, `sap`, `staffing`, `inhouse`, `cell`, `__ALL__`).
   - `url` (`TEXT NOT NULL DEFAULT ''`) — URL del formulario de satisfacción usada para el QR en PowerPoint.
   - `updated_at` (`TEXT NOT NULL`).

4. **Índices:** `idx_registros_corte(corte_id)`, `idx_registros_corte_estado_tipo(corte_id, estado, tipo_trabajo)` y `idx_cortes_fecha(fecha_corte)`.

#### Operaciones CRUD

- Cortes: `list_cortes`, `get_corte_by_fecha`, `insert_corte_with_rows` (reemplazo atómico opcional si `reemplazar=True`), `update_corte_fecha`, `delete_corte`, `delete_latest_corte`.
- Encuestas: `get_survey_links`, `upsert_survey_links`, `get_survey_url_for_portfolio` (retorna la URL del portafolio único o la de `__ALL__` cuando se combinan varios).

---

### 4.2. `importer.py` — Parser de CSV y Excel

1. **Lectura tolerante por formato (`parse_tabular_bytes`):**
   - **Excel (`.xlsx`, `.xlsm`):** abre con `openpyxl(..., read_only=True, data_only=True)`, selecciona `sheet_name`, o `"CSV SEMANA ACTUAL"` si existe, o la primera hoja del libro, exponiendo `hojas_disponibles`.
   - **CSV:** decodifica probando `utf-8-sig`, `utf-8`, `cp1252`, `latin-1` (`_decode_csv_bytes`) y detecta el delimitador entre `;`, `,`, `\t` y `|` usando `csv.Sniffer` o frecuencia en las primeras 5 líneas (`_detect_delimiter`).
2. **Normalización de cabeceras:**
   - Ignora columnas con cabecera vacía y deduplica nombres repetidos añadiendo sufijos ` (2)`, ` (3)`, etc.
   - `_norm(text)` colapsa espacios, pasa a minúsculas y remueve diacríticos (`NFKD`) para tolerar variaciones de tildes/mayúsculas.
3. **Mapeo canónico (`CANONICAL_FIELDS` — 13 campos):**
   - `proyecto` (`"Proyecto"`), `cliente` (`"Cliente"`), `tipo_cliente` (`"Tipo de Cliente"`), `categoria` (`"Categoría"`/`"Categoria"`), `area_geografica` (`"Área Geográfica"`/`"Area Geografica"`), `tipo_contratacion` (`"Tipo de Contratación"`/`"Tipo de Contratacion"`), `embajador` (`"Embajador"`), `responsable_funcional` (`"Responsable Funcional"`), `project_manager` (`"Project Manager"`), `estado` (`"Estado"`), `estado_general` (`"Estado General"`), `tipo_trabajo` (`"Tipo de trabajo"`/`"Tipo de Trabajo"`), `programa` (`"Programa"`/`"Programas"`).
   - **Obligatorios mínimos (`REQUIRED_MINIMUM`):** `["Proyecto", "Cliente", "Estado"]`.
4. **Columnas dinámicas:** detecta automáticamente cualquier encabezado que comience por `"AC "` o `"CSM "` (`ac_csm_cols`).
5. **Limpieza de valores (`_clean_val` / `_clean_text`):** convierte fechas/datetimes a `YYYY-MM-DD`, recorta espacios y normaliza vacíos a `None`, descartando filas completamente vacías.

---

### 4.3. `analytics.py` — Motor Analítico

1. **Carga de filas (`_load_corte_rows`):** recupera las 13 columnas canónicas, `ac_csm_json`, `Fecha Ultimo Informe de Estado` y los 10 campos de Pulso de valor (`Color General`/`Riesgo`/`Cronograma`/`Coste`/`de las Incidencias` y `Descripción General`/`Riesgo`/`Cronograma`/`Coste`/`de las Incidencias`) desde `datos_json` para el `corte_id` solicitado.
2. **Cálculo de pivotes distintos (`_distinct_pivot`):**
   - Agrupa por `group_field` y calcula `COUNT(DISTINCT target_field)` usando `set`, además del total distinto global (`overall`), evitando doble conteo cuando un mismo proyecto o cliente aparece en múltiples filas o categorías.
   - `_merge_comparison` alinea claves entre corte anterior y actual, ordena (`curr_desc` por defecto, `alpha` o `fixed_order`), calcula `delta = curr - prev` y `delta_pct` (`100.0` si `prev == 0` y `curr > 0`; `0.0` en total general si `prev_total == 0`), e inyecta metadatos por etiqueta (`iso3` vía `COUNTRY_ISO3` para 21 países).
3. **Las 12 Vistas de `payload["views"]`:**

| # | Clave en `views` | Agrupación (`group_field`) | Métrica (`target_field`) | Notas de cálculo |
| :-: | :--- | :--- | :--- | :--- |
| 1 | `pais` | `area_geografica` | `cliente` | Incluye `iso3` (`COUNTRY_ISO3`) para el mapa coroplético. |
| 2 | `spp_pais` | `area_geografica` | `proyecto` | Incluye `iso3` (`COUNTRY_ISO3`) para el mapa coroplético. |
| 3 | `segmentos` | `tipo_cliente` | `cliente` | — |
| 4 | `tipo_contratacion` | `tipo_contratacion` | `proyecto` | — |
| 5 | `categorias` | `cliente` | `categoria` | Categorías distintas por cliente. |
| 6 | `clientes` | `categoria` | `cliente` | Clientes distintos por categoría. |
| 7 | `spp_categorias` | `categoria` | `proyecto` | Subdividida en `proyectos` y `servicios` (controlado por `tipo_trabajo_override`). |
| 8 | `embajadores` | `embajador` | `proyecto` | Subdividida en `proyectos` y `servicios`. |
| 9 | `responsables_funcionales` | `responsable_funcional` | `proyecto` | Subdividida en `proyectos` y `servicios`. |
| 10 | `lideres_proyectos` | `project_manager` | `proyecto` | Subdividida en `proyectos` y `servicios`. |
| 11 | `valor_agregado` | Columnas dinámicas `AC`/`CSM` | `proyecto` | Calcula conteos por especialista y matrices del periodo actual (`detalle_proyectos_actual`, `detalle_servicios_actual`) vía `_valor_agregado_counts`. |
| 12 | `estado_general` | `estado_general` / `estado` | `proyecto` | Ver detalle abajo. |

4. **Vista 13 (`estado_general`) y Reglas de Calidad de Informe (`_estado_general_detail`, `_apply_informe_eligibility`):**
   - `cumplimiento`: mapea `N` → `En cumplimiento` (severidad 1), `M` → `En precaución` (severidad 2), `H` → `En incumplimiento` (severidad 3), `""` → `Sin informe de estado` (severidad 0), en orden fijo `ESTADO_GENERAL_ORDER`.
   - `estados_inversion`: conteo por columna `estado` ignorando el filtro `estado` (manteniendo `portafolio` y `tipo_trabajo`).
   - **Elegibilidad de seguimiento (`informe_aplica`):** únicamente aplica evaluación de vigencia (**31 días**) y calidad descriptiva (**100 caracteres**) sobre proyectos en **`Ejecutando`**, o que en el corte comparativo hayan pasado de **`Ejecutando → Cerrado`** o de **`Ejecutando → En Espera`**. Para `Cerrado` continuado, `En Espera` continuado, `Planificando` e `Iniciando`, se marca `informe_estado = "no_aplica"` y `desc_general_estado = "no_aplica"`.
   - **Vigencia de informe (`informe_estado`):** `al_dia` (`<= 31` días), `vencido` (`> 31` días) o `sin_fecha`.
   - **Calidad de `Descripción General` (`desc_general_len`, `desc_general_estado`):** colapsa espacios/saltos de línea (tratando placeholders como `N/A`, `-`, `Sin descripción` como `0`) y clasifica como `clara` (`>= 100` caracteres) o `imprecisa` (`< 100` caracteres), independiente del semáforo de cumplimiento.
   - `detalle`: consolida proyectos/servicios distintos, adjunta `pulso_valor` (5 ejes del corte actual) y expone `items`, `salieron`, `transiciones_estado` y `all_estado_items`.
5. **Vista 5 (`esfuerzo_invertido`):** agrupa `Horas APP3` (`Esfuerzo Invertido`) y `Presupuesto`, calcula variación entre cortes (`delta_horas`), horas restantes (`presupuesto - horas_curr`), y separa ingresos sin base previa en `sin_base_previa`.
6. **KPIs (`payload["kpis"]`):**
   - `clientes_activos`, `clientes_delta`, `spp_activos`, `spp_delta`, `spp_proyectos`, `spp_servicios`, `spp_proyectos_pct`, `spp_servicios_pct`, `paises`, `cumplimiento_pct` y `en_incumplimiento`.

---

### 4.4. `pptx_exporter.py` — Generador PowerPoint 16:9

Construye presentaciones `13.333" × 7.5"` usando las plantillas corporativas en `PPT_IMG/` y tipografía **`Arial Black`** (títulos) + **`Arial`** (cuerpo, tarjetas, tablas y pies):

- **Bloque inicial (`1.jpg`–`4.jpg`):**
  - **Diapositiva 1 (`1.jpg`):** título alineado a la izquierda con `Inspección de Portafolios` (Arial Black 14 pt), nombre del portafolio exportado en Arial Black 36 pt (`Portafolio Completo`, `Portafolio Clients Projects`, etc.) y rango de fechas `Desde DD/MM/YYYY Hasta DD/MM/YYYY` (o `Corte DD/MM/YYYY` si no hay periodo previo), sin prefijo `Fuente:`.
  - **Diapositiva 2 (`2.jpg`):** título `¿Para qué?` (Arial Black 28 pt) y texto estratégico con viñetas (Arial 14 pt) personalizado dinámicamente con el portafolio exportado.
  - **Diapositiva 3 (`3.jpg`):** lema centrado en Arial 21 pt negrita sobre *Corporate Services Evolution*.
  - **Diapositiva 4 (`4.jpg`):** título `Agenda` (Arial Black 36 pt) y los 4 bloques alineados a sus iconos en Arial 14 pt negrita (`Métricas actuales <Portafolio>`, `Exposición de Briefings`, `Preguntas y Respuestas`, `Próximos Pasos`).
- **Lámina resumen KPI opcional (`include_cover`, sobre `5.jpg`):** título `SybFuture GTM VSA – Inspección de Portafolio` en Arial Black 17 pt, tarjeta con comparativa y filtros aplicados, 4 tarjetas KPI y línea `Fuente: <Portafolio> - <Estado>` abajo a la izquierda (respetando el logo Sybven incluido en `5.jpg`).
- **Láminas de gráficas (`_add_chart_slide`, sobre `5.jpg`):** todos los titulares usan Arial Black 17 pt sin numeración de portafolio ni paréntesis (salvo `(Parte X/Y)` en tablas paginadas) y pie `Fuente: <Portafolio> - <Estado>`. Soporta `single`, `side_by_side`, `grid_2x2` y `estado_general`. En Vista 5 en modo `Top 10`, usa `chart_title` (`5. Top 10 · Esfuerzo Invertido por Periodo`).
- **Tablas nativas paginadas (`_paginate_table_rows`, `_add_table_slides_for_tables`, sobre `5.jpg`):**
  - Soporta tablas pivote opcionales (`include_tables=True`) y las tablas detalle obligatorias (`detail_tables`) de **Vista 5** (`kind="esfuerzo_detail"` — 11 columnas con comparativa incluyendo `Presupuesto (% cons.)` y `Estimado restante` con `> Presupuesto`) y **Vista 13** (`kind="estado_general_detail"` — 13 columnas combinando días e indicador de caracteres en `Informe (31d)`, ej. `10 d · 140c` en verde, `10 d · ⚠ 28c` en ámbar, `322 d · 140c` en rojo y `No aplica` en gris neutro).
- **Bloque de cierre (`6.jpg`–`8.jpg`):**
  - **Diapositiva 6 (`6.jpg`):** título dinámico `Medición del Nivel de Satisfacción <Portafolio>` en Arial Black 28 pt, texto descriptivo y enlace configurado en Arial 18 pt blanco (`_set_theme_hyperlink_white` fija `a:hlink`/`a:folHlink` del tema a `FFFFFF`) con hipervínculo real y código **QR** generado dinámicamente en PNG con `qrcode`.
  - **Diapositivas 7 y 8 (`7.jpg`, `8.jpg`):** láminas fijas de cierre.

---

## 5. Frontend (`static/`)

### 5.1. `static/index.html` y `static/styles.css`

- **Cabecera corporativa:** logotipo Sybven, título **`SybFuture GTM VSA – Inspección de Portafolio`**, pestañas **`📊 Dashboard`** y **`📤 Histórico`**, y botón sutil de engranaje (`#btn-open-survey-modal`) que abre `#survey-modal` para configurar las URLs de encuesta de los 5 portafolios y *Portafolio Completo*.
- **Pestaña Dashboard (`#tab-dashboard`):**
  - Barra de controles (`.controls-card`) con 6 filtros de `38px`: selector múltiple `#portafolio-dropdown`, `#select-mode`, `#select-prev`, `#select-curr`, selector múltiple `#estado-dropdown` y `#select-tipo`.
  - **Vista 5 (`#sec-esfuerzo-invertido`):** barras Top 10 / Con incremento / Todos, etiqueta `> Presupuesto` en excedidos, ingresos nuevos sin base previa y tabla inferior completa (exportada siempre en `.pptx`).
  - **Bloque inferior `#sec-estado-general-detalle`:** buscador libre, chips de semáforo, transiciones de estado, chips **`⚠️ 31d`**, **`📝 31d`**, **`✍️ Imprecisa`** (`<100c`) y **`📄 Clara`** (`≥100c`), tabla comparativa con dos píldoras alineadas (`[días]` y `[caracteres]`) junto a `Ver informe`, y panel `#pulso-valor-panel`.
- **Pestaña Histórico (`#tab-upload`):** formulario de carga `.csv`/`.xlsx`/`.xlsm` y tabla `#history-table` con edición en línea de fecha y borrado.
- **Modales (`#ppt-modal` y `#survey-modal`):** configuración de orden/contenido del informe `.pptx` y enlaces de encuesta por portafolio.

### 5.2. `static/app.js`

- **Estado global (`state`):** `mode: "personalizada"`, `portafolio: "__ALL__"`, `prevKey`, `currKey`, `estado: "__ALL__"`, `tipoTrabajo: "__ALL__"`, `allTablesVisible`, `activeSection`, `egDetailFilter`, `egSearch`, `egSelectedPulsoProyecto`, `egCrossFilter`, `dashboard`, `selectedFile`, `editingCorteId`, `pptOrder`, `pptSelected`.
- **Filtrado cruzado unificado:** `TABLE_CROSSFILTER_META`, `applyCrossFilter`, `matchesCrossFilter`, `syncActivePivotRowHighlight` y `wirePivotTableClicks` conectan las gráficas Plotly (`plotly_click`) y las 18 tablas pivote directamente con `#sec-estado-general-detalle`.
- **Detalle Estado General y Pulso de valor:** `buildEstadoGeneralDetailBlock`, `renderEstadoGeneralDetailBody`, `wireEstadoGeneralDetailFilters`, `renderPulsoValorPanel`, `closePulsoValorPanel`, `getPulsoBallMeta`, `getCambioIconMeta`, `getInvStateIcon` y `normalizeSearchText` (buscador sin pérdida de foco que recalcula contadores y cierra automáticamente `#pulso-valor-panel` ante búsquedas o clics en otros botones). La exportación `.pptx` sigue enviando el detalle completo mediante `buildEstadoGeneralDetailExportPayload` sin la columna ni el panel de Pulso de valor.
- **Control de concurrencia:** `dashboardRequestSeq` descarta respuestas tardías de `fetch("/api/dashboard")` si el usuario cambia varios checkboxes rápidamente.
- **Captura de gráficas offline (`captureChartPng`):** clona `data` y `layout` de Plotly sobre un `<div>` temporal fuera de pantalla con fondo blanco y exporta PNG (`scale: 2`) incluso cuando la vista está oculta por filtro de píldora.
- **Seguridad básica:** `escapeHtml` escapa `&`, `<`, `>`, `"` en todo contenido dinámico inyectado en el DOM.

---

## 6. Pruebas Automatizadas y Ejecución

### Suite `test_app.py` (`EvaluadorGTMTests`)

Cada prueba crea un `tempfile.TemporaryDirectory` aislado para su propia base SQLite:
1. `test_spanish_csv_with_semicolons_and_extra_column`: CSV con `;`, encodings `cp1252` y `utf-8-sig`, columnas dinámicas `AC`, `delete_latest_corte` y modo `mensual`.
2. `test_real_sqlite_db_cuts_and_all_filters`: valida de forma no destructiva los cortes reales almacenados en `data/vsa.db` en todos los portafolios (`__ALL__`, `clients`, `sap`, `inhouse`) con `estado="__ALL__"` y filtro `Ejecutando`, comprobando consistencia de las 12 vistas, `pais_iso3`, campos de cruce, vigencia de informes y los 5 ejes de `pulso_valor` (o se omite si no existe aún `data/vsa.db` con cortes).
3. `test_flask_endpoints_flow`: flujo HTTP completo (`/api/cortes/preview`, `/api/cortes`, `PATCH /api/cortes/<id>`, `/api/dashboard`, rechazo `400` de `mode=semanal` y `portafolio=otro`, `DELETE /api/cortes/ultimo`).
4. `test_portafolio_clients_and_sap_filters`: valida la segmentación exacta de `clients`, `sap` y `__ALL__` excluyendo programas `Sybven`/`Sybfuture` y separando `CSI`/`SAP`/`CSM`.
5. `test_all_granularity_modes`: valida la agrupación temporal en todos los modos de granularidad soportados (`personalizada`, `semanal`, `quincenal`, `mensual`, `bimestral`, `trimestral`, `cuatrimestral`, `semestral`, `anual`).
6. `test_estado_general_detail_split_and_order`: verifica orden por severidad y clasificación comparativa (`mejoro`, `empeoro`, `sin_cambio`, `nuevo`, `salieron`).
7. `test_export_pptx_endpoint_builds_valid_presentation`: valida rechazo `400` con `slides` vacío y generación de `.pptx` válido con portada, tabla pivote y diapositivas paginadas de detalle.
8. `test_multi_estado_filtering_and_pptx_summary`: verifica valores por defecto (`estado="__ALL__"`, `tipo_trabajo="__ALL__"` conservando separación Proyecto/Servicio en vistas 7–11), overrides `Proyecto`/`Servicio`, filtrado múltiple por `estado`, `iso3` sin `abbr` en filas de país y generación `.pptx` con sufijo de portafolio y resumen multi-estado.
9. `test_fecha_ultimo_informe_31_day_rule`: verifica el cálculo de días desde `Fecha Ultimo Informe de Estado` respecto a `fecha_corte` (`<= 31` días `al_dia`, `> 31` días `vencido`, vacío `sin_fecha`, en formatos `YYYY-MM-DD` y `DD/MM/YYYY`).
10. `test_pulso_valor_five_axes_current_cut_only`: verifica la extracción de los 5 ejes de `pulso_valor` sobre el corte actual, la limpieza de saltos de línea excesivos y la ausencia de `pulso_valor` en `salieron`.
11. `test_detail_crossfilter_fields_and_removed_drilldown_endpoint`: verifica que `estado_general.detalle` incluya `tipo_contratacion`, `embajador`, `responsable_funcional`, `ac_csm` y `all_estado_items`, y confirma que la ruta eliminada `/api/dashboard/drilldown` responda `404`.
12. `test_detail_pais_iso3_and_fallback`: verifica `pais_iso3` (incluyendo regiones especiales y códigos de 3 letras) y el campo `segmento` tanto en `items` como en `salieron`.
13. `test_detail_five_state_transitions_and_semaforo_label`: verifica `transiciones_estado` entre los 5 estados y etiquetas de semáforo (`nuevo`, `salio`, `cambio`).
14. `test_contratacion_esfuerzo_and_vista19_granularity`: verifica agrupación de `Esfuerzo Invertido` (Vista 5), ingresos sin base previa, título `Top 10` y tabla detalle `esfuerzo_detail` con `> Presupuesto` y `restantes` en `.pptx`.
15. `test_survey_links_and_dynamic_qr_slide`: verifica `GET`/`PUT /api/survey-links` cerrado a los 5 portafolios + `__ALL__`, color blanco del hipervínculo en el tema XML (`FFFFFF`) y generación de código QR dinámico en diapositiva 6.
16. `test_informe_31d_eligibility_by_state_and_transition`: verifica que la regla de 31 días evalúa `Ejecutando` y transiciones `Ejecutando → Cerrado` / `En Espera`, marcando `no_aplica` en los demás estados.
17. `test_desc_general_100_char_threshold`: verifica la evaluación de `Descripción General` (`clara >= 100c`, `imprecisa < 100c` o placeholder, y `no_aplica` en estados excluidos).

### Comandos de Ejecución

- **Inicio en Windows:** ejecutar [iniciar.bat](file:///D:/Google/ReportePython%20GTM/iniciar.bat) (verifica Python, instala `requirements.txt` si falta algún paquete y lanza `python app.py`).
- **Inicio manual:** `python app.py` (o `python app.py --no-browser` para evitar abrir el navegador automáticamente).
- **Ejecutar pruebas:** `python -m unittest test_app.py -v`.

---

## 7. Pasos Futuros y Próximas Revisiones

Puntos pendientes por definir e implementar en las siguientes iteraciones:

1. **Informe ejecutivo en PDF / PPT:**
   - Evaluar e implementar, una vez aprobado el diseño de la carpeta `Propuesta/`, la exportación directa de informe ejecutivo desde el backend o vía PPT→PDF sin alterar la exportación actual.
2. **Nuevos filtros o visores según requerimiento:**
   - Adaptar las vistas, columnas o entregables `.pptx` conforme evolucionen los portafolios y las definiciones funcionales de negocio.
