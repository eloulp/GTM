"""SQLite database layer with cascade-deletable cuts and flexible JSON row storage."""

from __future__ import annotations

import json
import sqlite3
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DB_PATH = DATA_DIR / "vsa.db"


def get_connection(db_path: Path | None = None) -> sqlite3.Connection:
    """Open a SQLite connection with foreign keys and WAL enabled."""
    target = db_path or DB_PATH
    target.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(target), check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA journal_mode = WAL;")
    return conn


@contextmanager
def db_session(db_path: Path | None = None) -> Iterator[sqlite3.Connection]:
    """Transactional context manager for SQLite operations."""
    conn = get_connection(db_path)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db(db_path: Path | None = None) -> None:
    """Create tables and indexes if they do not exist."""
    with db_session(db_path) as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS cortes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha_corte TEXT NOT NULL UNIQUE,
                nombre_archivo TEXT NOT NULL,
                fecha_subida TEXT NOT NULL,
                total_filas INTEGER NOT NULL,
                columnas_json TEXT NOT NULL,
                ac_csm_cols_json TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS registros (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                corte_id INTEGER NOT NULL REFERENCES cortes(id) ON DELETE CASCADE,
                proyecto TEXT,
                cliente TEXT,
                tipo_cliente TEXT,
                categoria TEXT,
                area_geografica TEXT,
                tipo_contratacion TEXT,
                embajador TEXT,
                responsable_funcional TEXT,
                project_manager TEXT,
                estado TEXT,
                estado_general TEXT,
                tipo_trabajo TEXT,
                programa TEXT,
                ac_csm_json TEXT NOT NULL,
                datos_json TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS portafolio_encuestas (
                portafolio TEXT PRIMARY KEY,
                url TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_registros_corte
                ON registros(corte_id);
            CREATE TABLE IF NOT EXISTS portafolio_encuestas (
                portafolio TEXT PRIMARY KEY,
                url TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_registros_corte_estado_tipo
                ON registros(corte_id, estado, tipo_trabajo);
            CREATE INDEX IF NOT EXISTS idx_cortes_fecha
                ON cortes(fecha_corte);
            """
        )


def list_cortes(db_path: Path | None = None) -> list[dict[str, Any]]:
    """Return all uploaded cuts ordered from newest to oldest."""
    with db_session(db_path) as conn:
        rows = conn.execute(
            """
            SELECT id, fecha_corte, nombre_archivo, fecha_subida,
                   total_filas, columnas_json, ac_csm_cols_json
            FROM cortes
            ORDER BY fecha_corte DESC, id DESC
            """
        ).fetchall()
    result: list[dict[str, Any]] = []
    for r in rows:
        item = dict(r)
        item["columnas"] = json.loads(item.pop("columnas_json"))
        item["ac_csm_cols"] = json.loads(item.pop("ac_csm_cols_json"))
        item["total_columnas"] = len(item["columnas"])
        result.append(item)
    return result


def get_corte_by_fecha(fecha_corte: str, db_path: Path | None = None) -> dict[str, Any] | None:
    """Return cut metadata for a given cutoff date if it exists."""
    with db_session(db_path) as conn:
        row = conn.execute(
            "SELECT * FROM cortes WHERE fecha_corte = ?", (fecha_corte,)
        ).fetchone()
    if not row:
        return None
    item = dict(row)
    item["columnas"] = json.loads(item.pop("columnas_json"))
    item["ac_csm_cols"] = json.loads(item.pop("ac_csm_cols_json"))
    return item


def insert_corte_with_rows(
    *,
    fecha_corte: str,
    nombre_archivo: str,
    fecha_subida: str,
    columnas: list[str],
    ac_csm_cols: list[str],
    registros: list[dict[str, Any]],
    reemplazar: bool = False,
    db_path: Path | None = None,
) -> int:
    """Atomically insert a cut and all its rows, optionally replacing the same fecha_corte."""
    with db_session(db_path) as conn:
        existing = conn.execute(
            "SELECT id FROM cortes WHERE fecha_corte = ?", (fecha_corte,)
        ).fetchone()
        if existing:
            if not reemplazar:
                raise ValueError(
                    f"Ya existe una carga para la fecha de corte {fecha_corte}."
                )
            conn.execute("DELETE FROM cortes WHERE id = ?", (existing["id"],))

        cur = conn.execute(
            """
            INSERT INTO cortes (
                fecha_corte, nombre_archivo, fecha_subida,
                total_filas, columnas_json, ac_csm_cols_json
            ) VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                fecha_corte,
                nombre_archivo,
                fecha_subida,
                len(registros),
                json.dumps(columnas, ensure_ascii=False),
                json.dumps(ac_csm_cols, ensure_ascii=False),
            ),
        )
        corte_id = int(cur.lastrowid)

        conn.executemany(
            """
            INSERT INTO registros (
                corte_id, proyecto, cliente, tipo_cliente,
                categoria, area_geografica, tipo_contratacion, embajador,
                responsable_funcional, project_manager, estado, estado_general,
                tipo_trabajo, programa, ac_csm_json, datos_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    corte_id,
                    r["proyecto"],
                    r["cliente"],
                    r["tipo_cliente"],
                    r["categoria"],
                    r["area_geografica"],
                    r["tipo_contratacion"],
                    r["embajador"],
                    r["responsable_funcional"],
                    r["project_manager"],
                    r["estado"],
                    r["estado_general"],
                    r["tipo_trabajo"],
                    r.get("programa"),
                    json.dumps(r["ac_csm"], ensure_ascii=False),
                    json.dumps(r["datos"], ensure_ascii=False),
                )
                for r in registros
            ],
        )
    return corte_id


def update_corte_fecha(
    corte_id: int,
    nueva_fecha: str,
    db_path: Path | None = None,
) -> dict[str, Any] | None:
    """Update the cutoff date of an existing cut, ensuring uniqueness."""
    with db_session(db_path) as conn:
        row = conn.execute(
            "SELECT id, fecha_corte, nombre_archivo, total_filas FROM cortes WHERE id = ?",
            (corte_id,),
        ).fetchone()
        if not row:
            return None
        conflict = conn.execute(
            "SELECT id FROM cortes WHERE fecha_corte = ? AND id != ?",
            (nueva_fecha, corte_id),
        ).fetchone()
        if conflict:
            raise ValueError(
                f"Ya existe otro corte registrado para la fecha {nueva_fecha}."
            )
        conn.execute(
            "UPDATE cortes SET fecha_corte = ? WHERE id = ?",
            (nueva_fecha, corte_id),
        )
        updated = conn.execute(
            "SELECT id, fecha_corte, nombre_archivo, total_filas FROM cortes WHERE id = ?",
            (corte_id,),
        ).fetchone()
        return dict(updated)


def delete_corte(corte_id: int, db_path: Path | None = None) -> dict[str, Any] | None:
    """Delete a cut and cascade-delete all its rows. Returns deleted metadata or None."""
    with db_session(db_path) as conn:
        row = conn.execute(
            "SELECT id, fecha_corte, nombre_archivo, total_filas FROM cortes WHERE id = ?",
            (corte_id,),
        ).fetchone()
        if not row:
            return None
        conn.execute("DELETE FROM cortes WHERE id = ?", (corte_id,))
        return dict(row)


def delete_latest_corte(db_path: Path | None = None) -> dict[str, Any] | None:
    """Delete the most recently uploaded cut (by id DESC, i.e. last ingested)."""
    with db_session(db_path) as conn:
        row = conn.execute(
            "SELECT id, fecha_corte, nombre_archivo, total_filas FROM cortes ORDER BY id DESC LIMIT 1"
        ).fetchone()
        if not row:
            return None
        conn.execute("DELETE FROM cortes WHERE id = ?", (row["id"],))
        return dict(row)


SURVEY_PORTAFOLIOS = ("clients", "sap", "staffing", "inhouse", "cell", "__ALL__")


def _ensure_survey_table(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS portafolio_encuestas (
            portafolio TEXT PRIMARY KEY,
            url TEXT NOT NULL DEFAULT '',
            updated_at TEXT NOT NULL
        );
        """
    )


def get_survey_links(db_path: Path | None = None) -> dict[str, str]:
    """Return configured survey URLs keyed by the fixed portfolio set."""
    links = {key: "" for key in SURVEY_PORTAFOLIOS}
    with db_session(db_path) as conn:
        _ensure_survey_table(conn)
        rows = conn.execute(
            "SELECT portafolio, url FROM portafolio_encuestas"
        ).fetchall()
    for row in rows:
        key = (row["portafolio"] or "").strip()
        if key in links:
            links[key] = row["url"] or ""
    return links


def upsert_survey_links(
    links: dict[str, Any],
    updated_at: str = "",
    db_path: Path | None = None,
) -> dict[str, str]:
    """Validate and save survey URLs for the fixed portfolio set."""
    cleaned: dict[str, str] = {}
    for key in SURVEY_PORTAFOLIOS:
        if key not in links:
            continue
        raw_val = str(links.get(key) or "").strip()
        if raw_val and not (raw_val.startswith("http://") or raw_val.startswith("https://")):
            raise ValueError(
                f"El enlace para '{key}' debe iniciar con http:// o https://"
            )
        cleaned[key] = raw_val

    with db_session(db_path) as conn:
        _ensure_survey_table(conn)
        for key, url in cleaned.items():
            conn.execute(
                """
                INSERT INTO portafolio_encuestas (portafolio, url, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(portafolio) DO UPDATE SET
                    url = excluded.url,
                    updated_at = excluded.updated_at
                """,
                (key, url, updated_at),
            )
    return get_survey_links(db_path)


def get_survey_url_for_portfolio(
    portafolio: str | list[str] | tuple[str, ...] | None,
    db_path: Path | None = None,
) -> str:
    """Return the saved survey URL for a single portfolio or '__ALL__' when combined/all."""
    links = get_survey_links(db_path)
    if isinstance(portafolio, (list, tuple)):
        keys = [str(k).strip() for k in portafolio if str(k).strip() and str(k).strip() != "__NONE__"]
        if len(keys) == 1 and keys[0] in SURVEY_PORTAFOLIOS:
            return links.get(keys[0], "")
        return links.get("__ALL__", "")
    raw = str(portafolio or "").strip()
    if "," in raw:
        keys = [part.strip() for part in raw.split(",") if part.strip()]
        if len(keys) == 1 and keys[0] in SURVEY_PORTAFOLIOS:
            return links.get(keys[0], "")
        return links.get("__ALL__", "")
    key = raw if raw in SURVEY_PORTAFOLIOS else "__ALL__"
    return links.get(key, "")
