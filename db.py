import os
import re
from datetime import date
from typing import Any

import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "SHUGUR",
    "YUGOCORP",
    "DISTRIBUIDORA NORTE",
    "LAIVE",
    "GLORIA",
    "ALICORP",
    "SAN FERNANDO",
]

CENTROS_COSTO = [
    "ACP",
    "UNIFRUTTI",
    "DANPER",
    "ALAYA",
    "UNT",
    "CHEPEN",
    "FOODBANK",
    "CAHUA",
    "YAUPI",
    "AGROLMOS",
]

METODOS_PAGO = [
    "Transferencia BCP",
    "Transferencia BBVA",
    "Transferencia Interbank",
    "Transferencia Scotiabank",
    "Yape",
    "Plin",
    "Efectivo",
    "Detracción BN",
    "Tarjeta Crédito",
]

ESTADOS_PAGO = [
    "Pendiente",
    "Cancelado",
    "Parcial",
    "Observado",
]

RUBROS_EERR_BASE = {
    "Verduras": "Costo de ventas - Materia prima",
    "Frutas": "Costo de ventas - Materia prima",
    "Tubérculos": "Costo de ventas - Materia prima",
    "Carnes": "Costo de ventas - Materia prima",
    "Aves": "Costo de ventas - Materia prima",
    "Pescados y mariscos": "Costo de ventas - Materia prima",
    "Huevos": "Costo de ventas - Materia prima",
    "Lácteos": "Costo de ventas - Materia prima",
    "Abarrotes": "Costo de ventas - Materia prima",
    "Insumos menores": "Costo de ventas - Materia prima",
    "Gas": "Costo de ventas - Servicios / Combustible",
    "Gas de cocina": "Costo de ventas - Servicios / Combustible",
    "Gastos logísticos": "Gastos operativos - Logística",
    "Limpieza": "Costo de ventas - Suministros",
    "Descartables": "Costo de ventas - Suministros",
    "Mantenimiento": "Gastos operativos - Mantenimiento",
    "SSOMA": "Gastos operativos - Seguridad",
}

CATALOGO_BASE = [
    {"insumo": "Arroz superior", "unidad": "saco 50kg", "rubro": "Insumos menores", "ultimo_precio": 165.0, "ultimo_proveedor": "MAKRO TRUX"},
    {"insumo": "Aceite vegetal", "unidad": "bidon 20L", "rubro": "Insumos menores", "ultimo_precio": 138.0, "ultimo_proveedor": "MAKRO TRUX"},
    {"insumo": "Azúcar rubia", "unidad": "saco 50kg", "rubro": "Insumos menores", "ultimo_precio": 142.0, "ultimo_proveedor": "MAKRO TRUX"},
    {"insumo": "Papa blanca", "unidad": "kg", "rubro": "Tubérculos", "ultimo_precio": 2.4, "ultimo_proveedor": "SHUGUR"},
    {"insumo": "Cebolla roja", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 2.8, "ultimo_proveedor": "SHUGUR"},
    {"insumo": "Tomate italiano", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 3.2, "ultimo_proveedor": "SHUGUR"},
    {"insumo": "Pollo entero", "unidad": "kg", "rubro": "Aves", "ultimo_precio": 9.8, "ultimo_proveedor": "SAN FERNANDO"},
    {"insumo": "Huevo rosado", "unidad": "jaba 30und", "rubro": "Huevos", "ultimo_precio": 15.5, "ultimo_proveedor": "YUGOCORP"},
    {"insumo": "Balón de gas 10kg", "unidad": "und", "rubro": "Gas de cocina", "ultimo_precio": 48.0, "ultimo_proveedor": "MAKRO TRUX"},
]


def _obtener_database_url() -> str:
    url = os.getenv("DATABASE_URL", "").strip()
    if url:
        return url
    try:
        if "postgres" in st.secrets and "url" in st.secrets["postgres"]:
            return str(st.secrets["postgres"]["url"]).strip()
        if "DATABASE_URL" in st.secrets:
            return str(st.secrets["DATABASE_URL"]).strip()
    except Exception:
        pass
    return ""


def get_conn():
    url = _obtener_database_url()
    if not url:
        raise RuntimeError("No se encontró DATABASE_URL en variables de entorno ni en st.secrets.")
    return psycopg2.connect(url, sslmode="require" if "localhost" not in url and "127.0.0.1" not in url else "prefer")


def normalizar_semana(valor: Any) -> str:
    if valor is None:
        return ""
    txt = str(valor).strip()
    if not txt or txt.lower() in {"nan", "none", "todas", "todos"}:
        return ""
    m = re.search(r"(\d{1,2})", txt)
    if not m:
        return ""
    return str(int(m.group(1)))


def _normalizar_anio(valor: Any, defecto: str = "2026") -> str:
    if valor is None:
        return defecto
    txt = str(valor).strip()
    m = re.search(r"(20\d{2})", txt)
    return m.group(1) if m else defecto


def _normalizar_nombre_operacion(nombre: Any) -> str:
    return re.sub(r"\s+", " ", str(nombre or "").strip().upper())


def _asegurar_columnas_presupuestos(cur) -> None:
    cur.execute(
        """
        ALTER TABLE presupuestos
            ADD COLUMN IF NOT EXISTS anio VARCHAR(4) NOT NULL DEFAULT '2026',
            ADD COLUMN IF NOT EXISTS documentos_respaldo TEXT NOT NULL DEFAULT '',
            ADD COLUMN IF NOT EXISTS descuento NUMERIC(12,2) NOT NULL DEFAULT 0,
            ADD COLUMN IF NOT EXISTS total NUMERIC(12,2) NOT NULL DEFAULT 0,
            ADD COLUMN IF NOT EXISTS fecha_pago DATE NULL,
            ADD COLUMN IF NOT EXISTS metodo_pago VARCHAR(80) NOT NULL DEFAULT '',
            ADD COLUMN IF NOT EXISTS numero_factura VARCHAR(80) NOT NULL DEFAULT '';
        """
    )
    cur.execute(
        """
        DO $$
        DECLARE
            r RECORD;
        BEGIN
            FOR r IN
                SELECT column_name, data_type
                FROM information_schema.columns
                WHERE table_schema = 'public'
                  AND table_name = 'presupuestos'
                  AND is_nullable = 'NO'
                  AND column_default IS NULL
            LOOP
                IF r.data_type IN ('numeric', 'integer', 'bigint', 'smallint', 'real', 'double precision') THEN
                    EXECUTE format('ALTER TABLE presupuestos ALTER COLUMN %I SET DEFAULT 0', r.column_name);
                ELSIF r.data_type = 'boolean' THEN
                    EXECUTE format('ALTER TABLE presupuestos ALTER COLUMN %I SET DEFAULT FALSE', r.column_name);
                ELSIF r.data_type = 'date' THEN
                    EXECUTE format('ALTER TABLE presupuestos ALTER COLUMN %I SET DEFAULT CURRENT_DATE', r.column_name);
                ELSIF r.data_type LIKE 'timestamp%%' THEN
                    EXECUTE format('ALTER TABLE presupuestos ALTER COLUMN %I SET DEFAULT NOW()', r.column_name);
                ELSE
                    EXECUTE format('ALTER TABLE presupuestos ALTER COLUMN %I SET DEFAULT ''''', r.column_name);
                END IF;
            END LOOP;
        END $$;
        """
    )


def inicializar_bd() -> None:
    sql_tablas = """
    CREATE TABLE IF NOT EXISTS operaciones_maestro (
        nombre VARCHAR(80) PRIMARY KEY,
        activa BOOLEAN NOT NULL DEFAULT TRUE,
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS rubros_eerr (
        rubro VARCHAR(120) PRIMARY KEY,
        eerr VARCHAR(180) NOT NULL
    );

    CREATE TABLE IF NOT EXISTS proveedores_maestro (
        id SERIAL PRIMARY KEY,
        nombre VARCHAR(140) UNIQUE NOT NULL,
        es_verdura BOOLEAN NOT NULL DEFAULT FALSE,
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS catalogo_insumos (
        id SERIAL PRIMARY KEY,
        insumo VARCHAR(200) UNIQUE NOT NULL,
        unidad VARCHAR(40) NOT NULL DEFAULT 'und',
        rubro VARCHAR(120) NOT NULL DEFAULT 'Insumos menores',
        ultimo_precio NUMERIC(12,2) NOT NULL DEFAULT 0,
        ultimo_proveedor VARCHAR(140) NOT NULL DEFAULT '',
        actualizado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS ordenes_pedido (
        codigo VARCHAR(40) PRIMARY KEY,
        anio VARCHAR(4) NOT NULL DEFAULT '2026',
        proveedor VARCHAR(140) NOT NULL DEFAULT 'GENERAL',
        tipo_pedido VARCHAR(100) NOT NULL DEFAULT 'Insumos menores',
        centro_costo VARCHAR(60) NOT NULL DEFAULT 'ACP',
        fecha_pedido DATE NOT NULL DEFAULT CURRENT_DATE,
        semana_abastece VARCHAR(10) NOT NULL DEFAULT '0',
        observaciones TEXT NOT NULL DEFAULT '',
        estado VARCHAR(30) NOT NULL DEFAULT 'Pendiente',
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS ordenes_pedido_items (
        id SERIAL PRIMARY KEY,
        codigo_orden VARCHAR(40) NOT NULL REFERENCES ordenes_pedido(codigo) ON DELETE CASCADE,
        proveedor VARCHAR(140) NOT NULL DEFAULT '',
        insumo VARCHAR(200) NOT NULL,
        unidad VARCHAR(40) NOT NULL DEFAULT 'und',
        cantidad NUMERIC(12,2) NOT NULL DEFAULT 0,
        observaciones TEXT NOT NULL DEFAULT '',
        enviado_presupuesto BOOLEAN NOT NULL DEFAULT FALSE
    );

    CREATE TABLE IF NOT EXISTS presupuestos (
        id SERIAL PRIMARY KEY,
        anio VARCHAR(4) NOT NULL DEFAULT '2026',
        semana_abastece VARCHAR(10) NOT NULL DEFAULT '0',
        fecha_pedido DATE NOT NULL DEFAULT CURRENT_DATE,
        fecha_pago DATE NULL,
        estado_pago VARCHAR(30) NOT NULL DEFAULT 'Pendiente',
        metodo_pago VARCHAR(80) NOT NULL DEFAULT '',
        numero_factura VARCHAR(80) NOT NULL DEFAULT '',
        centro_costo VARCHAR(60) NOT NULL DEFAULT 'ACP',
        rubro VARCHAR(120) NOT NULL DEFAULT 'Insumos menores',
        proveedor VARCHAR(140) NOT NULL DEFAULT 'SIN PROVEEDOR',
        insumo VARCHAR(200) NOT NULL,
        unidad VARCHAR(40) NOT NULL DEFAULT 'und',
        cantidad NUMERIC(12,2) NOT NULL DEFAULT 0,
        precio NUMERIC(12,2) NOT NULL DEFAULT 0,
        descuento NUMERIC(12,2) NOT NULL DEFAULT 0,
        total NUMERIC(12,2) NOT NULL DEFAULT 0,
        documentos_respaldo TEXT NOT NULL DEFAULT '',
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );
    """

    sql_migraciones = [
        "ALTER TABLE ordenes_pedido ADD COLUMN IF NOT EXISTS anio VARCHAR(4) NOT NULL DEFAULT '2026';",
        "ALTER TABLE presupuestos ADD COLUMN IF NOT EXISTS anio VARCHAR(4) NOT NULL DEFAULT '2026';",
        "CREATE INDEX IF NOT EXISTS idx_presupuestos_anio_op_sem ON presupuestos (anio, centro_costo, semana_abastece);",
        "CREATE INDEX IF NOT EXISTS idx_ordenes_anio_op_sem ON ordenes_pedido (anio, centro_costo, semana_abastece);",
    ]

    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(sql_tablas)
            _asegurar_columnas_presupuestos(cur)
            for stmt in sql_migraciones:
                cur.execute(stmt)
            for op in CENTROS_COSTO:
                cur.execute(
                    """
                    INSERT INTO operaciones_maestro (nombre, activa)
                    VALUES (%s, TRUE)
                    ON CONFLICT (nombre) DO NOTHING
                    """,
                    (_normalizar_nombre_operacion(op),),
                )
            for rub, eerr in RUBROS_EERR_BASE.items():
                cur.execute(
                    """
                    INSERT INTO rubros_eerr (rubro, eerr)
                    VALUES (%s, %s)
                    ON CONFLICT (rubro) DO NOTHING
                    """,
                    (rub, eerr),
                )
            for prov in PROVEEDORES_MAESTROS:
                cur.execute(
                    """
                    INSERT INTO proveedores_maestro (nombre, es_verdura)
                    VALUES (%s, FALSE)
                    ON CONFLICT (nombre) DO NOTHING
                    """,
                    (prov,),
                )
            for item in CATALOGO_BASE:
                cur.execute(
                    """
                    INSERT INTO catalogo_insumos (insumo, unidad, rubro, ultimo_precio, ultimo_proveedor)
                    VALUES (%s, %s, %s, %s, %s)
                    ON CONFLICT (insumo) DO NOTHING
                    """,
                    (item["insumo"], item["unidad"], item["rubro"], item["ultimo_precio"], item["ultimo_proveedor"]),
                )
        conn.commit()


def _asegurar_inicializado() -> None:
    if not st.session_state.get("_bd_inicializada_v4"):
        try:
            inicializar_bd()
            st.session_state["_bd_inicializada_v4"] = True
        except Exception:
            pass


def obtener_operaciones_actuales() -> list[str]:
    ops: list[str] = []
    eliminadas_sesion = set(st.session_state.get("operaciones_eliminadas_sesion") or [])

    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT nombre FROM operaciones_maestro WHERE activa = TRUE ORDER BY nombre")
                for (n,) in cur.fetchall():
                    limpio = _normalizar_nombre_operacion(n)
                    if limpio and limpio not in eliminadas_sesion and limpio not in ops:
                        ops.append(limpio)
    except Exception:
        for base in CENTROS_COSTO:
            limpio = _normalizar_nombre_operacion(base)
            if limpio and limpio not in eliminadas_sesion and limpio not in ops:
                ops.append(limpio)

    for extra in st.session_state.get("operaciones_creadas_sesion") or []:
        limpio = _normalizar_nombre_operacion(extra)
        if limpio and limpio not in eliminadas_sesion and limpio not in ops:
            ops.append(limpio)

    return ops or ["ACP"]


def registrar_nueva_operacion(nombre: str) -> str:
    limpio = _normalizar_nombre_operacion(nombre)
    if not limpio or limpio in {"NAN", "NONE", "TODAS", "TODOS"}:
        return ""

    eliminadas = st.session_state.setdefault("operaciones_eliminadas_sesion", [])
    if limpio in eliminadas:
        eliminadas.remove(limpio)

    creadas = st.session_state.setdefault("operaciones_creadas_sesion", [])
    if limpio not in creadas:
        creadas.append(limpio)

    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO operaciones_maestro (nombre, activa)
                    VALUES (%s, TRUE)
                    ON CONFLICT (nombre) DO UPDATE SET activa = TRUE
                    """,
                    (limpio,),
                )
            conn.commit()
    except Exception:
        pass
    return limpio


def eliminar_operacion(nombre: str) -> bool:
    limpio = _normalizar_nombre_operacion(nombre)
    if not limpio:
        return False

    actuales = obtener_operaciones_actuales()
    if len(actuales) <= 1 and limpio in actuales:
        return False

    creadas = st.session_state.setdefault("operaciones_creadas_sesion", [])
    if limpio in creadas:
        creadas.remove(limpio)

    eliminadas = st.session_state.setdefault("operaciones_eliminadas_sesion", [])
    if limpio not in eliminadas:
        eliminadas.append(limpio)

    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    "UPDATE operaciones_maestro SET activa = FALSE WHERE nombre = %s",
                    (limpio,),
                )
            conn.commit()
    except Exception:
        pass
    return True


def obtener_eerr(rubro: str) -> str:
    r = str(rubro or "").strip()
    if not r:
        return "Costo de ventas - Materia prima"
    if r in RUBROS_EERR_BASE:
        return RUBROS_EERR_BASE[r]
    custom = st.session_state.get("rubros_eerr_sesion") or {}
    if r in custom:
        return custom[r]
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT eerr FROM rubros_eerr WHERE LOWER(rubro) = LOWER(%s) LIMIT 1", (r,))
                row = cur.fetchone()
                if row:
                    return str(row[0])
    except Exception:
        pass
    return "Costo de ventas - Materia prima"


def obtener_rubros_actuales() -> list[str]:
    rubros = list(RUBROS_EERR_BASE.keys())
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT rubro FROM rubros_eerr ORDER BY rubro")
                for (r,) in cur.fetchall():
                    if r and r not in rubros:
                        rubros.append(str(r))
    except Exception:
        pass
    for r in st.session_state.get("rubros_creados_sesion") or []:
        if r and r not in rubros:
            rubros.append(r)
    return rubros


def registrar_nuevo_rubro(nombre: str, eerr: str = "Costo de ventas - Materia prima") -> str:
    limpio = str(nombre or "").strip()
    if not limpio:
        return ""
    eerr_limpio = str(eerr or "Costo de ventas - Materia prima").strip()
    sesion_rub = st.session_state.setdefault("rubros_creados_sesion", [])
    if limpio not in sesion_rub:
        sesion_rub.append(limpio)
    st.session_state.setdefault("rubros_eerr_sesion", {})[limpio] = eerr_limpio
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO rubros_eerr (rubro, eerr)
                    VALUES (%s, %s)
                    ON CONFLICT (rubro) DO UPDATE SET eerr = EXCLUDED.eerr
                    """,
                    (limpio, eerr_limpio),
                )
            conn.commit()
    except Exception:
        pass
    return limpio


def registrar_proveedor_en_sesion(nombre: str, es_verdura: bool = False) -> str:
    limpio = str(nombre or "").strip().upper()
    if not limpio or limpio in {"NAN", "NONE"}:
        return ""
    if limpio == "MAKRO":
        limpio = "MAKRO TRUX"
    elif limpio == "MAKRI CIX":
        limpio = "MAKRO CIX"

    destino = "proveedores_verduras_sesion" if es_verdura else "proveedores_creados_sesion"
    lista = st.session_state.setdefault(destino, [])
    if limpio not in lista:
        lista.append(limpio)

    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO proveedores_maestro (nombre, es_verdura)
                    VALUES (%s, %s)
                    ON CONFLICT (nombre) DO UPDATE
                    SET es_verdura = proveedores_maestro.es_verdura OR EXCLUDED.es_verdura
                    """,
                    (limpio, bool(es_verdura)),
                )
            conn.commit()
    except Exception:
        pass
    return limpio


def obtener_proveedores_pedidos() -> list[str]:
    provs = list(PROVEEDORES_MAESTROS)
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT nombre FROM proveedores_maestro WHERE es_verdura = FALSE ORDER BY nombre")
                for (n,) in cur.fetchall():
                    if n and n not in provs:
                        provs.append(str(n))
    except Exception:
        pass
    for n in st.session_state.get("proveedores_creados_sesion") or []:
        if n and n not in provs:
            provs.append(n)
    return provs


def obtener_proveedores_verduras() -> list[str]:
    provs = []
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT nombre FROM proveedores_maestro WHERE es_verdura = TRUE ORDER BY nombre")
                for (n,) in cur.fetchall():
                    if n and n not in provs:
                        provs.append(str(n))
    except Exception:
        pass
    for n in st.session_state.get("proveedores_verduras_sesion") or []:
        if n and n not in provs:
            provs.append(n)
    return provs


def obtener_catalogo() -> list[dict[str, Any]]:
    catalogo = [dict(x) for x in CATALOGO_BASE]
    mapa = {x["insumo"].lower(): i for i, x in enumerate(catalogo)}
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("SELECT insumo, unidad, rubro, ultimo_precio, ultimo_proveedor FROM catalogo_insumos ORDER BY insumo")
                for row in cur.fetchall():
                    entry = {
                        "insumo": str(row["insumo"]),
                        "unidad": str(row["unidad"] or "und"),
                        "rubro": str(row["rubro"] or "Insumos menores"),
                        "ultimo_precio": float(row["ultimo_precio"] or 0.0),
                        "ultimo_proveedor": str(row["ultimo_proveedor"] or ""),
                    }
                    k = entry["insumo"].lower()
                    if k in mapa:
                        catalogo[mapa[k]] = entry
                    else:
                        catalogo.append(entry)
    except Exception:
        pass
    return catalogo


def obtener_memoria_predictiva() -> dict[str, dict[str, Any]]:
    mem: dict[str, dict[str, Any]] = {}
    for item in obtener_catalogo():
        mem[item["insumo"]] = {
            "unidad": item["unidad"],
            "rubro": item["rubro"],
            "ultimo_precio": float(item["ultimo_precio"] or 0.0),
            "ultimo_proveedor": item["ultimo_proveedor"],
        }
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(
                    """
                    SELECT DISTINCT ON (LOWER(insumo))
                        insumo, unidad, rubro, precio, proveedor, anio, semana_abastece
                    FROM presupuestos
                    WHERE TRIM(insumo) <> ''
                    ORDER BY LOWER(insumo), anio DESC, CAST(NULLIF(REGEXP_REPLACE(semana_abastece, '[^0-9]', '', 'g'), '') AS INTEGER) DESC NULLS LAST, id DESC
                    """
                )
                for r in cur.fetchall():
                    ins = str(r["insumo"]).strip()
                    mem[ins] = {
                        "unidad": str(r["unidad"] or mem.get(ins, {}).get("unidad") or "und"),
                        "rubro": str(r["rubro"] or mem.get(ins, {}).get("rubro") or "Insumos menores"),
                        "ultimo_precio": float(r["precio"] or mem.get(ins, {}).get("ultimo_precio") or 0.0),
                        "ultimo_proveedor": str(r["proveedor"] or mem.get(ins, {}).get("ultimo_proveedor") or ""),
                    }
    except Exception:
        pass
    return mem


def guardar_orden_pedido(
    proveedor: str,
    tipo_pedido: str,
    centro_costo: str,
    fecha_pedido: date,
    semana_abastece: str,
    observaciones: str,
    items: list[dict[str, Any]],
    enlazar_presupuesto: bool = True,
    anio: str | None = None,
) -> str:
    _asegurar_inicializado()
    anio_val = _normalizar_anio(anio or (fecha_pedido.year if fecha_pedido else "2026"))
    sem_val = normalizar_semana(semana_abastece) or "0"
    op_val = _normalizar_nombre_operacion(centro_costo or "ACP") or "ACP"
    fecha_val = fecha_pedido or date.today()
    prov_gral = str(proveedor or "").strip() or "GENERAL"

    with get_conn() as conn:
        with conn.cursor() as cur:
            _asegurar_columnas_presupuestos(cur)
            cur.execute("SELECT COUNT(*) FROM ordenes_pedido WHERE anio = %s", (anio_val,))
            corr = int(cur.fetchone()[0] or 0) + 1
            codigo = f"OP-{anio_val}-S{sem_val}-{corr:04d}"

            cur.execute(
                """
                INSERT INTO ordenes_pedido (
                    codigo, anio, proveedor, tipo_pedido, centro_costo,
                    fecha_pedido, semana_abastece, observaciones, estado
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, 'Pendiente')
                """,
                (
                    codigo, anio_val, prov_gral,
                    str(tipo_pedido or "Insumos menores").strip() or "Insumos menores", op_val,
                    fecha_val, sem_val, str(observaciones or "").strip(),
                ),
            )

            for it in items:
                ins = str(it.get("insumo") or "").strip()
                if not ins:
                    continue
                prov_i = str(it.get("proveedor") or prov_gral or "SIN PROVEEDOR").strip() or "SIN PROVEEDOR"
                und_i = str(it.get("unidad") or "und").strip() or "und"
                cant_i = float(it.get("cantidad") or 0.0)
                obs_i = str(it.get("observaciones") or "").strip()

                cur.execute(
                    """
                    INSERT INTO ordenes_pedido_items (
                        codigo_orden, proveedor, insumo, unidad, cantidad, observaciones, enviado_presupuesto
                    )
                    VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """,
                    (codigo, prov_i, ins, und_i, cant_i, obs_i, bool(enlazar_presupuesto)),
                )

                if enlazar_presupuesto:
                    cur.execute(
                        """
                        INSERT INTO presupuestos (
                            anio, semana_abastece, fecha_pedido, estado_pago, metodo_pago,
                            numero_factura, centro_costo, rubro, proveedor, insumo,
                            unidad, cantidad, precio, descuento, total, documentos_respaldo
                        )
                        VALUES (%s, %s, %s, 'Pendiente', '', '', %s, 'Insumos menores', %s, %s, %s, %s, 0, 0, 0, %s)
                        """,
                        (anio_val, sem_val, fecha_val, op_val, prov_i, ins, und_i, cant_i, f"Orden {codigo} | {obs_i}".strip(" |")),
                    )
        conn.commit()
    return codigo


def consultar_historial_ordenes(anio: str | None = None) -> list[dict[str, Any]]:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if anio and anio != "Todos":
                cur.execute("SELECT * FROM ordenes_pedido WHERE anio = %s ORDER BY creado_en DESC", (_normalizar_anio(anio),))
            else:
                cur.execute("SELECT * FROM ordenes_pedido ORDER BY creado_en DESC")
            return [dict(r) for r in cur.fetchall()]


def actualizar_historial_orden(codigo: str, estado: str, observaciones: str = "") -> None:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("UPDATE ordenes_pedido SET estado = %s, observaciones = %s WHERE codigo = %s", (estado, observaciones, codigo))
        conn.commit()


def obtener_pendientes_orden_para_presupuesto(anio: str | None = None) -> list[dict[str, Any]]:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if anio and anio != "Todos":
                cur.execute(
                    """
                    SELECT i.*, o.anio, o.semana_abastece, o.centro_costo, o.fecha_pedido
                    FROM ordenes_pedido_items i
                    JOIN ordenes_pedido o ON o.codigo = i.codigo_orden
                    WHERE i.enviado_presupuesto = FALSE AND o.anio = %s
                    ORDER BY i.id ASC
                    """,
                    (_normalizar_anio(anio),),
                )
            else:
                cur.execute(
                    """
                    SELECT i.*, o.anio, o.semana_abastece, o.centro_costo, o.fecha_pedido
                    FROM ordenes_pedido_items i
                    JOIN ordenes_pedido o ON o.codigo = i.codigo_orden
                    WHERE i.enviado_presupuesto = FALSE
                    ORDER BY i.id ASC
                    """
                )
            return [dict(r) for r in cur.fetchall()]


def marcar_pendientes_presupuesto_completados(ids_items: list[int]) -> None:
    if not ids_items:
        return
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("UPDATE ordenes_pedido_items SET enviado_presupuesto = TRUE WHERE id = ANY(%s)", (list(ids_items),))
        conn.commit()


def guardar_presupuesto_filas(filas: list[dict[str, Any]], anio_def: str = "2026") -> int:
    if not filas:
        return 0
    _asegurar_inicializado()
    anio_fallback = _normalizar_anio(anio_def)
    insertadas = 0

    def _safe_str(v: Any, default: str = "") -> str:
        if v is None:
            return default
        s = str(v).strip()
        return default if s.lower() in {"nan", "none", "nat"} else s

    def _safe_float(v: Any, default: float = 0.0) -> float:
        if v is None or v == "":
            return default
        try:
            val = float(v)
            return default if val != val else val
        except Exception:
            return default

    sql_insert = """
        INSERT INTO presupuestos (
            anio, semana_abastece, fecha_pedido, fecha_pago, estado_pago,
            metodo_pago, numero_factura, centro_costo, rubro, proveedor,
            insumo, unidad, cantidad, precio, descuento, total, documentos_respaldo
        )
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """

    sql_insert_sin_fecha_pago = """
        INSERT INTO presupuestos (
            anio, semana_abastece, fecha_pedido, estado_pago,
            metodo_pago, numero_factura, centro_costo, rubro, proveedor,
            insumo, unidad, cantidad, precio, descuento, total, documentos_respaldo
        )
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """

    with get_conn() as conn:
        with conn.cursor() as cur:
            if not st.session_state.get("_pres_cols_verificadas"):
                _asegurar_columnas_presupuestos(cur)
                st.session_state["_pres_cols_verificadas"] = True

            for f in filas:
                if not isinstance(f, dict):
                    continue
                ins = _safe_str(f.get("insumo") or f.get("INSUMO") or f.get("Insumo"), "")
                if not ins:
                    continue
                anio_val = _normalizar_anio(f.get("anio") or f.get("AÑO") or anio_fallback) or "2026"
                sem_val = normalizar_semana(f.get("semana_abastece") or f.get("SEM")) or "0"
                op_val = _normalizar_nombre_operacion(f.get("centro_costo") or f.get("OP") or "ACP") or "ACP"
                rub_val = _safe_str(f.get("rubro") or f.get("RUBRO"), "Insumos menores") or "Insumos menores"
                prov_val = _safe_str(f.get("proveedor") or f.get("PROVEEDOR"), "SIN PROVEEDOR") or "SIN PROVEEDOR"
                und_val = _safe_str(f.get("unidad") or f.get("UM") or f.get("UNIDAD"), "und") or "und"
                cant_val = _safe_float(f.get("cantidad") if "cantidad" in f else f.get("CANT"), 0.0)
                prec_val = _safe_float(f.get("precio") if "precio" in f else f.get("PRECIO"), 0.0)
                desc_val = _safe_float(f.get("descuento") if "descuento" in f else f.get("DESCUENTO"), 0.0)
                tot_raw = f.get("total") if "total" in f else f.get("TOTAL")
                tot_val = _safe_float(tot_raw, round((cant_val * prec_val) - desc_val, 2))
                fac_val = _safe_str(f.get("numero_factura") or f.get("FACTURA") or f.get("NÚMERO DE FACTURA"), "")
                met_val = _safe_str(f.get("metodo_pago") or f.get("MÉTODO PAGO"), "")
                est_raw = _safe_str(f.get("estado_pago") or f.get("ESTADO PAGO"), "Pendiente")
                est_val = "Pendiente" if not met_val else (est_raw or "Cancelado")
                fecha_ped = f.get("fecha_pedido")
                if not isinstance(fecha_ped, date):
                    fecha_ped = date.today()
                fecha_pag = f.get("fecha_pago")
                if not isinstance(fecha_pag, date) or est_val != "Cancelado":
                    fecha_pag = None
                obs_val = _safe_str(f.get("documentos_respaldo") or f.get("OBSERVACIONES"), "")

                params_insert = (
                    anio_val, sem_val, fecha_ped, fecha_pag, est_val,
                    met_val, fac_val, op_val, rub_val, prov_val,
                    ins, und_val, cant_val, prec_val, desc_val, tot_val, obs_val,
                )
                params_insert_sin_fecha_pago = (
                    anio_val, sem_val, fecha_ped, est_val,
                    met_val, fac_val, op_val, rub_val, prov_val,
                    ins, und_val, cant_val, prec_val, desc_val, tot_val, obs_val,
                )

                cur.execute("SAVEPOINT sp_fila_pres")
                try:
                    cur.execute(
                        """
                        SELECT id FROM presupuestos
                        WHERE COALESCE(anio, '2026') = %s
                          AND centro_costo = %s
                          AND semana_abastece = %s
                          AND LOWER(COALESCE(proveedor, '')) = LOWER(%s)
                          AND LOWER(COALESCE(numero_factura, '')) = LOWER(%s)
                          AND LOWER(insumo) = LOWER(%s)
                          AND cantidad = %s
                          AND precio = %s
                        LIMIT 1
                        """,
                        (anio_val, op_val, sem_val, prov_val, fac_val, ins, cant_val, prec_val),
                    )
                    existente = cur.fetchone()
                    if existente and existente[0] is not None:
                        cur.execute(
                            """
                            UPDATE presupuestos
                            SET anio = %s,
                                semana_abastece = %s,
                                centro_costo = %s,
                                proveedor = %s,
                                insumo = %s,
                                cantidad = %s,
                                precio = %s,
                                numero_factura = %s,
                                fecha_pedido = %s,
                                fecha_pago = %s,
                                estado_pago = %s,
                                metodo_pago = %s,
                                rubro = %s,
                                unidad = %s,
                                descuento = %s,
                                total = %s,
                                documentos_respaldo = %s
                            WHERE id = %s
                            """,
                            (
                                anio_val, sem_val, op_val, prov_val, ins, cant_val, prec_val, fac_val,
                                fecha_ped, fecha_pag, est_val, met_val, rub_val, und_val,
                                desc_val, tot_val, obs_val, int(existente[0]),
                            ),
                        )
                    else:
                        cur.execute(sql_insert, params_insert)
                    cur.execute("RELEASE SAVEPOINT sp_fila_pres")
                    insertadas += 1
                except psycopg2.errors.NotNullViolation:
                    cur.execute("ROLLBACK TO SAVEPOINT sp_fila_pres")
                    try:
                        cur.execute(sql_insert_sin_fecha_pago, params_insert_sin_fecha_pago)
                        cur.execute("RELEASE SAVEPOINT sp_fila_pres")
                        insertadas += 1
                    except Exception:
                        cur.execute("ROLLBACK TO SAVEPOINT sp_fila_pres")
                        cur.execute("RELEASE SAVEPOINT sp_fila_pres")

                if prec_val > 0:
                    cur.execute("SAVEPOINT sp_cat_pres")
                    try:
                        cur.execute(
                            """
                            INSERT INTO catalogo_insumos (insumo, unidad, rubro, ultimo_precio, ultimo_proveedor, actualizado_en)
                            VALUES (%s, %s, %s, %s, %s, NOW())
                            ON CONFLICT (insumo) DO UPDATE
                            SET unidad = EXCLUDED.unidad,
                                rubro = EXCLUDED.rubro,
                                ultimo_precio = EXCLUDED.ultimo_precio,
                                ultimo_proveedor = CASE WHEN EXCLUDED.ultimo_proveedor <> '' THEN EXCLUDED.ultimo_proveedor ELSE catalogo_insumos.ultimo_proveedor END,
                                actualizado_en = NOW()
                            """,
                            (ins, und_val, rub_val, prec_val, prov_val),
                        )
                        cur.execute("RELEASE SAVEPOINT sp_cat_pres")
                    except Exception:
                        cur.execute("ROLLBACK TO SAVEPOINT sp_cat_pres")
        conn.commit()
    return insertadas


def consultar_presupuestos(
    semana: str = "Todas",
    proveedor: str = "Todos",
    centro_costo: str = "Todos",
    metodo_pago: str = "Todos",
    estado_pago: str = "Todos",
    anio: str = "Todos",
) -> list[dict[str, Any]]:
    _asegurar_inicializado()
    filtros = []
    params: list[Any] = []

    if anio and anio != "Todos":
        filtros.append("COALESCE(anio, '2026') = %s")
        params.append(_normalizar_anio(anio))
    if semana and semana != "Todas":
        sem_n = normalizar_semana(semana)
        if sem_n:
            filtros.append("semana_abastece = %s")
            params.append(sem_n)
    if proveedor and proveedor != "Todos":
        filtros.append("UPPER(proveedor) = UPPER(%s)")
        params.append(str(proveedor).strip())
    if centro_costo and centro_costo != "Todos":
        filtros.append("UPPER(centro_costo) = UPPER(%s)")
        params.append(str(centro_costo).strip())
    if metodo_pago and metodo_pago != "Todos":
        filtros.append("metodo_pago = %s")
        params.append(str(metodo_pago).strip())
    if estado_pago and estado_pago != "Todos":
        filtros.append("estado_pago = %s")
        params.append(str(estado_pago).strip())

    where_sql = ("WHERE " + " AND ".join(filtros)) if filtros else ""
    sql = f"""
        SELECT * FROM presupuestos
        {where_sql}
        ORDER BY COALESCE(anio, '2026') DESC, CAST(NULLIF(REGEXP_REPLACE(semana_abastece, '[^0-9]', '', 'g'), '') AS INTEGER) DESC NULLS LAST, id DESC
    """
    try:
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(sql, params)
                return [dict(r) for r in cur.fetchall()]
    except Exception:
        return []


def obtener_semanas_presupuestos(anio: str | None = None) -> list[str]:
    _asegurar_inicializado()
    try:
        with get_conn() as conn:
            with conn.cursor() as cur:
                if anio and anio != "Todos":
                    cur.execute(
                        "SELECT DISTINCT semana_abastece FROM presupuestos WHERE COALESCE(anio, '2026') = %s ORDER BY semana_abastece",
                        (_normalizar_anio(anio),),
                    )
                else:
                    cur.execute("SELECT DISTINCT semana_abastece FROM presupuestos ORDER BY semana_abastece")
                sems = []
                for (s,) in cur.fetchall():
                    n = normalizar_semana(s)
                    if n and n not in sems:
                        sems.append(n)
                return sorted(sems, key=lambda x: int(x) if x.isdigit() else 0, reverse=True)
    except Exception:
        return []


def eliminar_presupuesto_por_id(registro_id: int) -> None:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM presupuestos WHERE id = %s", (int(registro_id),))
        conn.commit()
