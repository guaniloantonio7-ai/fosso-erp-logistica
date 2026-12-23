from __future__ import annotations

import os
import re
import sqlite3
from datetime import date, datetime
from typing import Any

try:
    import streamlit as st
except Exception:  # pragma: no cover
    st = None

DB_PATH = os.environ.get("FOSSO_DB_PATH", "fosso_erp.db")

PROVEEDORES_MAESTROS: list[str] = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "SHUGUR",
    "YUGOCORP",
    "DANPER",
    "ALICORP",
    "GLORIA",
    "SAN FERNANDO",
]

PROVEEDORES_VERDURAS_BASE: list[str] = [
    "MERCADO MAYORISTA TRUJILLO",
    "MERCADO CHICLAYO",
    "AGROVERDURAS NORTE",
]

CENTROS_COSTO: list[str] = [
    "ACP",
    "UNIFRUTTI",
    "FOODBANK",
    "DANPER",
    "ALAYA",
    "UNT",
    "CHEPEN",
    "CAHUA",
    "YAUPI",
]

METODOS_PAGO: list[str] = [
    "Transferencia BCP",
    "Yape",
    "Plin",
    "Efectivo",
    "Detracción BN",
    "Tarjeta Corporativa",
]

ESTADOS_PAGO: list[str] = [
    "Pendiente",
    "Cancelado",
    "Observado",
]

RUBROS_BASE: list[str] = [
    "Verduras",
    "Frutas",
    "Tubérculos",
    "Insumos menores",
    "Huevos",
    "Gas",
    "Gas de cocina",
    "Gastos logísticos",
    "Carnes",
    "Lácteos",
    "Limpieza",
]

EERR_POR_RUBRO: dict[str, str] = {
    "verduras": "Costo de ventas - Materia prima",
    "frutas": "Costo de ventas - Materia prima",
    "tubérculos": "Costo de ventas - Materia prima",
    "tuberculos": "Costo de ventas - Materia prima",
    "insumos menores": "Costo de ventas - Materia prima",
    "huevos": "Costo de ventas - Materia prima",
    "carnes": "Costo de ventas - Materia prima",
    "lácteos": "Costo de ventas - Materia prima",
    "lacteos": "Costo de ventas - Materia prima",
    "gas": "Costo de ventas - Suministros",
    "gas de cocina": "Costo de ventas - Suministros",
    "limpieza": "Costo de ventas - Suministros",
    "gastos logísticos": "Gastos operativos - Logística",
    "gastos logisticos": "Gastos operativos - Logística",
}

CATALOGO_BASE: list[dict[str, Any]] = [
    {"insumo": "Papa blanca", "unidad": "kg", "rubro": "Tubérculos", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
    {"insumo": "Cebolla roja", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
    {"insumo": "Tomate", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
    {"insumo": "Arroz superior", "unidad": "kg", "rubro": "Insumos menores", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
    {"insumo": "Aceite vegetal", "unidad": "lt", "rubro": "Insumos menores", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
    {"insumo": "Pollo entero", "unidad": "kg", "rubro": "Carnes", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
    {"insumo": "Huevos", "unidad": "kg", "rubro": "Huevos", "ultimo_precio": 0.0, "ultimo_proveedor": ""},
]

COLUMNAS_PRESUPUESTO_ESPERADAS: list[tuple[str, str]] = [
    ("semana_abastece", "TEXT"),
    ("fecha_pedido", "TEXT"),
    ("fecha_pago", "TEXT"),
    ("estado_pago", "TEXT DEFAULT 'Pendiente'"),
    ("metodo_pago", "TEXT DEFAULT ''"),
    ("numero_factura", "TEXT DEFAULT ''"),
    ("centro_costo", "TEXT"),
    ("rubro", "TEXT DEFAULT 'Insumos menores'"),
    ("proveedor", "TEXT DEFAULT ''"),
    ("insumo", "TEXT"),
    ("unidad", "TEXT DEFAULT 'und'"),
    ("cantidad", "REAL DEFAULT 0"),
    ("precio", "REAL DEFAULT 0"),
    ("descuento", "REAL DEFAULT 0"),
    ("total", "REAL DEFAULT 0"),
    ("documentos_respaldo", "TEXT DEFAULT ''"),
    ("actualizado_en", "TEXT"),
]


def _get_database_url() -> str | None:
    env_url = (os.environ.get("DATABASE_URL") or "").strip()
    if env_url:
        return env_url
    if st is not None:
        try:
            sec_url = str(st.secrets.get("DATABASE_URL", "") or "").strip()
            if sec_url:
                return sec_url
        except Exception:
            pass
    return None


def _es_postgres() -> bool:
    url = _get_database_url()
    return bool(url and (url.startswith("postgres://") or url.startswith("postgresql://")))


def _connect():
    if _es_postgres():
        import psycopg2  # type: ignore

        return psycopg2.connect(_get_database_url())

    conn = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA synchronous=NORMAL;")
    return conn


def _sql(query: str) -> str:
    if _es_postgres():
        return query.replace("?", "%s")
    return query


def normalizar_semana(valor: Any) -> str:
    if valor is None:
        return ""
    txt = str(valor).strip()
    if not txt or txt.lower() in {"nan", "none", "todas", "todos"}:
        return ""
    m = re.search(r"\d+", txt)
    if not m:
        return ""
    return str(int(m.group(0)))


def _normalizar_op(valor: Any) -> str:
    txt = str(valor or "").strip().upper()
    if txt in {"UNIF", "UNIFRUTTI"}:
        return "UNIFRUTTI"
    if txt in {"AGROOLMOS", "AGROLMOS"}:
        return "FOODBANK"
    return txt or "ACP"


def _fecha_iso(valor: Any) -> str | None:
    if valor is None or valor == "":
        return None
    if isinstance(valor, (date, datetime)):
        return valor.strftime("%Y-%m-%d")
    txt = str(valor).strip()
    if not txt or txt.lower() in {"nan", "none", "nat", "null"}:
        return None
    return txt[:10]


def _to_float(valor: Any, defecto: float = 0.0) -> float:
    if valor is None or valor == "":
        return defecto
    if isinstance(valor, (int, float)):
        return float(valor)
    txt = str(valor).replace("S/", "").replace(" ", "").strip()
    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".") if txt.rfind(",") > txt.rfind(".") else txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return float(txt)
    except ValueError:
        return defecto


def obtener_eerr(rubro: str | None) -> str:
    clave = str(rubro or "").strip().lower()
    return EERR_POR_RUBRO.get(clave, "Costo de ventas - Materia prima")


def _asegurar_columnas_presupuestos(cur) -> set[str]:
    columnas_existentes: set[str] = set()
    if _es_postgres():
        for col, tipo in COLUMNAS_PRESUPUESTO_ESPERADAS:
            cur.execute("SAVEPOINT sp_add_col")
            try:
                cur.execute(f"ALTER TABLE presupuestos ADD COLUMN IF NOT EXISTS {col} {tipo}")
                cur.execute("RELEASE SAVEPOINT sp_add_col")
            except Exception:
                cur.execute("ROLLBACK TO SAVEPOINT sp_add_col")
        cur.execute(
            """
            SELECT column_name
            FROM information_schema.columns
            WHERE table_schema = 'public' AND table_name = 'presupuestos'
            """
        )
        columnas_existentes = {str(r[0]) for r in cur.fetchall()}
    else:
        cur.execute("PRAGMA table_info(presupuestos)")
        existentes_info = {str(r[1]) for r in cur.fetchall()}
        for col, tipo in COLUMNAS_PRESUPUESTO_ESPERADAS:
            if col not in existentes_info:
                cur.execute(f"ALTER TABLE presupuestos ADD COLUMN {col} {tipo}")
        cur.execute("PRAGMA table_info(presupuestos)")
        columnas_existentes = {str(r[1]) for r in cur.fetchall()}
    return columnas_existentes


def _obtener_columnas_not_null_postgres(cur) -> dict[str, str]:
    if not _es_postgres():
        return {}
    cur.execute(
        """
        SELECT column_name, data_type
        FROM information_schema.columns
        WHERE table_schema = 'public'
          AND table_name = 'presupuestos'
          AND is_nullable = 'NO'
        """
    )
    return {str(r[0]): str(r[1]).lower() for r in cur.fetchall()}


def _valor_fallback_not_null(col: str, dtype: str, reg: dict[str, Any]) -> Any:
    if col == "fecha_pago":
        return reg.get("fecha_pedido") or date.today().strftime("%Y-%m-%d")
    if col == "fecha_pedido":
        return date.today().strftime("%Y-%m-%d")
    if col == "actualizado_en":
        ahora_dt = datetime.now().replace(microsecond=0)
        return ahora_dt if "timestamp" in dtype else ahora_dt.isoformat(timespec="seconds")
    if "int" in dtype or "numeric" in dtype or "double" in dtype or "real" in dtype:
        return 0
    if "bool" in dtype:
        return False
    if "date" in dtype:
        return date.today().strftime("%Y-%m-%d")
    if "timestamp" in dtype:
        return datetime.now().replace(microsecond=0)
    return ""


def inicializar_bd() -> None:
    conn = _connect()
    try:
        cur = conn.cursor()
        pk_sql = "SERIAL PRIMARY KEY" if _es_postgres() else "INTEGER PRIMARY KEY AUTOINCREMENT"

        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS rubros (
                id {pk_sql},
                nombre TEXT UNIQUE NOT NULL
            )
            """
        )
        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS proveedores (
                id {pk_sql},
                nombre TEXT UNIQUE NOT NULL,
                es_verdura INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS ordenes_pedido (
                id {pk_sql},
                codigo TEXT UNIQUE NOT NULL,
                proveedor TEXT,
                tipo_pedido TEXT,
                centro_costo TEXT,
                fecha_pedido TEXT,
                semana_abastece TEXT,
                observaciones TEXT,
                estado TEXT DEFAULT 'Pendiente',
                creado_en TEXT
            )
            """
        )
        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS ordenes_pedido_items (
                id {pk_sql},
                orden_codigo TEXT NOT NULL,
                proveedor TEXT,
                insumo TEXT NOT NULL,
                unidad TEXT DEFAULT 'und',
                cantidad REAL DEFAULT 0,
                observaciones TEXT,
                estado_presupuesto TEXT DEFAULT 'Pendiente'
            )
            """
        )
        cur.execute(
            f"""
            CREATE TABLE IF NOT EXISTS presupuestos (
                id {pk_sql},
                semana_abastece TEXT NOT NULL,
                fecha_pedido TEXT,
                fecha_pago TEXT,
                estado_pago TEXT DEFAULT 'Pendiente',
                metodo_pago TEXT DEFAULT '',
                numero_factura TEXT DEFAULT '',
                centro_costo TEXT NOT NULL,
                rubro TEXT DEFAULT 'Insumos menores',
                proveedor TEXT DEFAULT '',
                insumo TEXT NOT NULL,
                unidad TEXT DEFAULT 'und',
                cantidad REAL DEFAULT 0,
                precio REAL DEFAULT 0,
                descuento REAL DEFAULT 0,
                total REAL DEFAULT 0,
                documentos_respaldo TEXT DEFAULT '',
                actualizado_en TEXT
            )
            """
        )

        _asegurar_columnas_presupuestos(cur)

        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_presupuestos_op_sem
            ON presupuestos (centro_costo, semana_abastece)
            """
        )

        for r in RUBROS_BASE:
            if _es_postgres():
                cur.execute(_sql("INSERT INTO rubros (nombre) VALUES (?) ON CONFLICT (nombre) DO NOTHING"), (r,))
            else:
                cur.execute(_sql("INSERT OR IGNORE INTO rubros (nombre) VALUES (?)"), (r,))

        for p in PROVEEDORES_MAESTROS:
            if _es_postgres():
                cur.execute(_sql("INSERT INTO proveedores (nombre, es_verdura) VALUES (?, 0) ON CONFLICT (nombre) DO NOTHING"), (p,))
            else:
                cur.execute(_sql("INSERT OR IGNORE INTO proveedores (nombre, es_verdura) VALUES (?, 0)"), (p,))

        for pv in PROVEEDORES_VERDURAS_BASE:
            if _es_postgres():
                cur.execute(_sql("INSERT INTO proveedores (nombre, es_verdura) VALUES (?, 1) ON CONFLICT (nombre) DO NOTHING"), (pv,))
            else:
                cur.execute(_sql("INSERT OR IGNORE INTO proveedores (nombre, es_verdura) VALUES (?, 1)"), (pv,))

        conn.commit()
    finally:
        conn.close()


inicializar_bd()


def obtener_rubros_actuales() -> list[str]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT nombre FROM rubros ORDER BY id ASC")
        rows = [str(r[0]).strip() for r in cur.fetchall() if r and r[0]]
    finally:
        conn.close()

    sesion = list(st.session_state.get("rubros_creados_sesion") or []) if st is not None else []
    out: list[str] = []
    for item in RUBROS_BASE + rows + sesion:
        limpio = str(item or "").strip()
        if limpio and limpio not in out:
            out.append(limpio)
    return out


def registrar_nuevo_rubro(nombre: str) -> str:
    limpio = str(nombre or "").strip()
    if not limpio:
        return ""
    conn = _connect()
    try:
        cur = conn.cursor()
        if _es_postgres():
            cur.execute(_sql("INSERT INTO rubros (nombre) VALUES (?) ON CONFLICT (nombre) DO NOTHING"), (limpio,))
        else:
            cur.execute(_sql("INSERT OR IGNORE INTO rubros (nombre) VALUES (?)"), (limpio,))
        conn.commit()
    finally:
        conn.close()
    if st is not None:
        lista = st.session_state.setdefault("rubros_creados_sesion", [])
        if limpio not in lista:
            lista.append(limpio)
    return limpio


def obtener_proveedores_verduras() -> list[str]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT nombre FROM proveedores WHERE es_verdura = 1 ORDER BY nombre ASC")
        rows = [str(r[0]).strip() for r in cur.fetchall() if r and r[0]]
    finally:
        conn.close()
    sesion = list(st.session_state.get("proveedores_verduras_sesion") or []) if st is not None else []
    out: list[str] = []
    for item in PROVEEDORES_VERDURAS_BASE + rows + sesion:
        if item and item not in out:
            out.append(item)
    return out


def obtener_proveedores_pedidos() -> list[str]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT nombre FROM proveedores WHERE es_verdura = 0 ORDER BY nombre ASC")
        rows = [str(r[0]).strip() for r in cur.fetchall() if r and r[0]]
    finally:
        conn.close()
    out: list[str] = []
    for item in PROVEEDORES_MAESTROS + rows:
        if item and item not in out:
            out.append(item)
    return out


def registrar_proveedor_en_sesion(nombre: str, es_verdura: bool = False) -> str:
    limpio = str(nombre or "").strip().upper()
    if not limpio or limpio == "NAN":
        return ""
    if limpio == "MAKRO":
        limpio = "MAKRO TRUX"
    elif limpio == "MAKRI CIX":
        limpio = "MAKRO CIX"

    try:
        conn = _connect()
        try:
            cur = conn.cursor()
            if _es_postgres():
                cur.execute(
                    _sql("INSERT INTO proveedores (nombre, es_verdura) VALUES (?, ?) ON CONFLICT (nombre) DO NOTHING"),
                    (limpio, 1 if es_verdura else 0),
                )
            else:
                cur.execute(
                    _sql("INSERT OR IGNORE INTO proveedores (nombre, es_verdura) VALUES (?, ?)"),
                    (limpio, 1 if es_verdura else 0),
                )
            conn.commit()
        finally:
            conn.close()
    except Exception:
        pass

    if st is not None:
        clave = "proveedores_verduras_sesion" if es_verdura else "proveedores_creados_sesion"
        lista = st.session_state.setdefault(clave, [])
        if limpio not in lista:
            lista.append(limpio)
    return limpio


def obtener_catalogo() -> list[dict[str, Any]]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT insumo, unidad, rubro, precio, proveedor
            FROM presupuestos
            WHERE TRIM(insumo) <> ''
            ORDER BY id DESC
            """
        )
        rows = cur.fetchall()
    finally:
        conn.close()

    mapa: dict[str, dict[str, Any]] = {c["insumo"]: dict(c) for c in CATALOGO_BASE}
    for r in rows:
        ins = str(r[0] or "").strip()
        if not ins:
            continue
        if ins not in mapa:
            mapa[ins] = {
                "insumo": ins,
                "unidad": str(r[1] or "und").strip() or "und",
                "rubro": str(r[2] or "Insumos menores").strip() or "Insumos menores",
                "ultimo_precio": _to_float(r[3], 0.0),
                "ultimo_proveedor": str(r[4] or "").strip(),
            }
    return list(mapa.values())


def obtener_memoria_predictiva() -> dict[str, dict[str, Any]]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT insumo, unidad, rubro, precio, proveedor
            FROM presupuestos
            WHERE TRIM(insumo) <> ''
            ORDER BY id ASC
            """
        )
        rows = cur.fetchall()
    finally:
        conn.close()

    memoria: dict[str, dict[str, Any]] = {}
    for c in CATALOGO_BASE:
        memoria[c["insumo"]] = dict(c)
    for r in rows:
        ins = str(r[0] or "").strip()
        if not ins:
            continue
        memoria[ins] = {
            "insumo": ins,
            "unidad": str(r[1] or "und").strip() or "und",
            "rubro": str(r[2] or "Insumos menores").strip() or "Insumos menores",
            "ultimo_precio": _to_float(r[3], 0.0),
            "ultimo_proveedor": str(r[4] or "").strip(),
        }
    return memoria


def guardar_orden_pedido(
    proveedor: str,
    tipo_pedido: str,
    centro_costo: str,
    fecha_pedido: Any,
    semana_abastece: str,
    observaciones: str,
    items: list[dict[str, Any]],
    enlazar_presupuesto: bool = True,
) -> str:
    sem_norm = normalizar_semana(semana_abastece) or "0"
    op_norm = _normalizar_op(centro_costo)
    codigo = f"OP-{op_norm}-S{sem_norm}-{datetime.now().strftime('%Y%m%d%H%M%S')}"
    ahora = datetime.now().replace(microsecond=0)

    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(
            _sql(
                """
                INSERT INTO ordenes_pedido
                (codigo, proveedor, tipo_pedido, centro_costo, fecha_pedido, semana_abastece, observaciones, estado, creado_en)
                VALUES (?, ?, ?, ?, ?, ?, ?, 'Pendiente', ?)
                """
            ),
            (
                codigo,
                str(proveedor or "GENERAL").strip(),
                str(tipo_pedido or "Insumos menores").strip(),
                op_norm,
                _fecha_iso(fecha_pedido) or date.today().strftime("%Y-%m-%d"),
                sem_norm,
                str(observaciones or "").strip(),
                ahora if _es_postgres() else ahora.isoformat(timespec="seconds"),
            ),
        )
        for it in items or []:
            ins = str(it.get("insumo") or "").strip()
            if not ins:
                continue
            cur.execute(
                _sql(
                    """
                    INSERT INTO ordenes_pedido_items
                    (orden_codigo, proveedor, insumo, unidad, cantidad, observaciones, estado_presupuesto)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """
                ),
                (
                    codigo,
                    str(it.get("proveedor") or proveedor or "").strip(),
                    ins,
                    str(it.get("unidad") or "und").strip() or "und",
                    _to_float(it.get("cantidad"), 0.0),
                    str(it.get("observaciones") or "").strip(),
                    "Pendiente" if enlazar_presupuesto else "Omitido",
                ),
            )
        conn.commit()
    finally:
        conn.close()
    return codigo


def consultar_historial_ordenes() -> list[dict[str, Any]]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT * FROM ordenes_pedido ORDER BY id DESC")
        cols = [d[0] for d in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]
    finally:
        conn.close()


def actualizar_historial_orden(codigo: str, estado: str, observaciones: str = "") -> None:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(
            _sql("UPDATE ordenes_pedido SET estado = ?, observaciones = ? WHERE codigo = ?"),
            (str(estado or "Pendiente"), str(observaciones or ""), str(codigo or "")),
        )
        conn.commit()
    finally:
        conn.close()


def obtener_pendientes_orden_para_presupuesto(semana: str | None = None, centro_costo: str | None = None) -> list[dict[str, Any]]:
    conn = _connect()
    try:
        cur = conn.cursor()
        sql = """
            SELECT i.id, i.orden_codigo, i.proveedor, i.insumo, i.unidad, i.cantidad, i.observaciones,
                   o.centro_costo, o.semana_abastece, o.fecha_pedido
            FROM ordenes_pedido_items i
            JOIN ordenes_pedido o ON o.codigo = i.orden_codigo
            WHERE i.estado_presupuesto = 'Pendiente'
        """
        params: list[Any] = []
        if semana:
            sql += _sql(" AND o.semana_abastece = ?")
            params.append(normalizar_semana(semana))
        if centro_costo:
            sql += _sql(" AND o.centro_costo = ?")
            params.append(_normalizar_op(centro_costo))
        sql += " ORDER BY i.id ASC"
        cur.execute(_sql(sql), params)
        cols = [d[0] for d in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]
    finally:
        conn.close()


def marcar_pendientes_presupuesto_completados(item_ids: list[int]) -> None:
    if not item_ids:
        return
    conn = _connect()
    try:
        cur = conn.cursor()
        for item_id in item_ids:
            cur.execute(
                _sql("UPDATE ordenes_pedido_items SET estado_presupuesto = 'Completado' WHERE id = ?"),
                (int(item_id),),
            )
        conn.commit()
    finally:
        conn.close()


def guardar_presupuesto_filas(
    filas: list[dict[str, Any]],
    reemplazar_semana_op: bool = True,
) -> int:
    """
    Guarda filas de presupuesto en la BD con tolerancia a columnas NOT NULL
    heredadas en PostgreSQL y reemplazo idempotente por (centro_costo, semana_abastece).
    """
    if not filas:
        return 0

    registros: list[dict[str, Any]] = []
    pares_a_reemplazar: set[tuple[str, str]] = set()
    ahora_dt = datetime.now().replace(microsecond=0)
    ahora_val = ahora_dt if _es_postgres() else ahora_dt.isoformat(timespec="seconds")

    for r in filas:
        ins = str(r.get("insumo") or "").strip()
        if not ins:
            continue
        sem = normalizar_semana(r.get("semana_abastece")) or "0"
        op = _normalizar_op(r.get("centro_costo"))
        pares_a_reemplazar.add((op, sem))

        cant = round(_to_float(r.get("cantidad"), 0.0), 2)
        prec = round(_to_float(r.get("precio"), 0.0), 2)
        desc = round(_to_float(r.get("descuento"), 0.0), 2)
        tot = round((cant * prec) - desc, 2)
        met = str(r.get("metodo_pago") or "").strip()
        est = "Pendiente" if not met else (str(r.get("estado_pago") or "Cancelado").strip() or "Cancelado")

        fecha_ped_iso = _fecha_iso(r.get("fecha_pedido")) or date.today().strftime("%Y-%m-%d")
        fecha_pag_iso = None if est == "Pendiente" else _fecha_iso(r.get("fecha_pago"))

        registros.append({
            "semana_abastece": sem,
            "fecha_pedido": fecha_ped_iso,
            "fecha_pago": fecha_pag_iso,
            "estado_pago": est,
            "metodo_pago": met,
            "numero_factura": str(r.get("numero_factura") or "").strip(),
            "centro_costo": op,
            "rubro": str(r.get("rubro") or "Insumos menores").strip() or "Insumos menores",
            "proveedor": str(r.get("proveedor") or "").strip(),
            "insumo": ins,
            "unidad": str(r.get("unidad") or "und").strip() or "und",
            "cantidad": cant,
            "precio": prec,
            "descuento": desc,
            "total": tot,
            "documentos_respaldo": str(r.get("documentos_respaldo") or "").strip(),
            "actualizado_en": ahora_val,
        })

    if not registros:
        return 0

    conn = _connect()
    try:
        cur = conn.cursor()
        cols_bd = _asegurar_columnas_presupuestos(cur)
        not_null_map = _obtener_columnas_not_null_postgres(cur)

        if _es_postgres() and "fecha_pago" in cols_bd:
            cur.execute("SAVEPOINT sp_drop_notnull")
            try:
                cur.execute("ALTER TABLE presupuestos ALTER COLUMN fecha_pago DROP NOT NULL;")
                cur.execute("RELEASE SAVEPOINT sp_drop_notnull")
                not_null_map.pop("fecha_pago", None)
            except Exception:
                cur.execute("ROLLBACK TO SAVEPOINT sp_drop_notnull")

        if reemplazar_semana_op and {"centro_costo", "semana_abastece"}.issubset(cols_bd):
            for op_k, sem_k in pares_a_reemplazar:
                cur.execute(
                    _sql("DELETE FROM presupuestos WHERE centro_costo = ? AND semana_abastece = ?"),
                    (op_k, sem_k),
                )

        cols_insert = [col for col, _ in COLUMNAS_PRESUPUESTO_ESPERADAS if col in cols_bd]
        placeholders = ", ".join(["?"] * len(cols_insert))
        sql_insert = _sql(
            f"INSERT INTO presupuestos ({', '.join(cols_insert)}) VALUES ({placeholders})"
        )

        def _armar_tupla(reg: dict[str, Any], forzar_fallback_fecha_pago: bool = False) -> tuple[Any, ...]:
            fila_vals = []
            for col in cols_insert:
                val = reg.get(col)
                if val is None:
                    if col in not_null_map:
                        val = _valor_fallback_not_null(col, not_null_map[col], reg)
                    elif col == "fecha_pago" and forzar_fallback_fecha_pago:
                        val = reg.get("fecha_pedido") or date.today().strftime("%Y-%m-%d")
                fila_vals.append(val)
            return tuple(fila_vals)

        valores = [_armar_tupla(reg, forzar_fallback_fecha_pago=False) for reg in registros]

        cur.execute("SAVEPOINT sp_batch_insert")
        try:
            cur.executemany(sql_insert, valores)
            cur.execute("RELEASE SAVEPOINT sp_batch_insert")
        except Exception:
            cur.execute("ROLLBACK TO SAVEPOINT sp_batch_insert")
            # Reintento fila por fila usando fallback en fecha_pago / columnas NOT NULL
            for reg in registros:
                cur.execute("SAVEPOINT sp_row_insert")
                try:
                    cur.execute(sql_insert, _armar_tupla(reg, forzar_fallback_fecha_pago=True))
                    cur.execute("RELEASE SAVEPOINT sp_row_insert")
                except Exception as row_exc:
                    cur.execute("ROLLBACK TO SAVEPOINT sp_row_insert")
                    if st is not None:
                        st.warning(f"Fila omitida en BD ({reg.get('insumo')}): {row_exc}")

        conn.commit()
    finally:
        conn.close()
    return len(registros)


def consultar_presupuestos(
    semana: str | None = None,
    proveedor: str | None = None,
    centro_costo: str | None = None,
    metodo_pago: str | None = None,
    estado_pago: str | None = None,
) -> list[dict[str, Any]]:
    conn = _connect()
    try:
        cur = conn.cursor()
        sql = "SELECT * FROM presupuestos WHERE 1=1"
        params: list[Any] = []

        if semana and str(semana) not in {"Todas", "Todos"}:
            sql += _sql(" AND semana_abastece = ?")
            params.append(normalizar_semana(semana))
        if proveedor and str(proveedor) not in {"Todas", "Todos"}:
            sql += _sql(" AND UPPER(proveedor) = UPPER(?)")
            params.append(str(proveedor).strip())
        if centro_costo and str(centro_costo) not in {"Todas", "Todos"}:
            sql += _sql(" AND UPPER(centro_costo) = UPPER(?)")
            params.append(_normalizar_op(centro_costo))
        if metodo_pago and str(metodo_pago) not in {"Todas", "Todos"}:
            sql += _sql(" AND metodo_pago = ?")
            params.append(str(metodo_pago).strip())
        if estado_pago and str(estado_pago) not in {"Todas", "Todos"}:
            sql += _sql(" AND estado_pago = ?")
            params.append(str(estado_pago).strip())

        sql += " ORDER BY id ASC"
        cur.execute(_sql(sql), params)
        cols = [d[0] for d in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]
    finally:
        conn.close()


def obtener_semanas_presupuestos() -> list[str]:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT DISTINCT semana_abastece FROM presupuestos ORDER BY semana_abastece ASC")
        rows = [normalizar_semana(r[0]) for r in cur.fetchall() if r and r[0]]
    finally:
        conn.close()
    limpias: list[str] = []
    for s in rows:
        if s and s not in limpias:
            limpias.append(s)
    return sorted(limpias, key=lambda x: int(x) if x.isdigit() else 0)


def eliminar_presupuesto_por_id(presupuesto_id: int) -> None:
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute(_sql("DELETE FROM presupuestos WHERE id = ?"), (int(presupuesto_id),))
        conn.commit()
    finally:
        conn.close()
