import base64
import hashlib
import json
import os
import re
from datetime import date

import psycopg2
import streamlit as st

RUBROS_OFICIALES = [
    "Abarrotes",
    "Carnes",
    "Verduras",
    "Frutas",
    "Lácteos",
    "Bebidas",
    "Limpieza",
    "Insumos menores",
    "Descartables",
    "Condimentos",
    "Panadería",
    "Embutidos",
    "Pescados y mariscos",
    "Tubérculos",
    "Gas y combustible",
    "Mantenimiento",
    "EPP y seguridad",
    "Administración",
    "Fletes y transporte",
    "Congelados",
    "Abarrotes secos",
    "Higiene",
    "Otros",
]

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "HALEMA",
    "MOLINO",
    "PROLACNOR",
    "FRIGONOR",
    "SHUGUR",
    "YUGOCORP",
    "SANTA ISABEL",
]

CENTROS_COSTO = [
    "ACP",
    "UNIFRUTTI",
    "DANPER",
    "ALAYA",
    "FOODBANK",
]

ESTADOS_PAGO = ["Pendiente", "Cancelado"]

METODOS_PAGO_FOSSO = [
    "tarjeta Sr Milagros",
    "telecrédito",
    "Caja chica",
    "Caja pilar",
    "Otros metodos",
]

EERR_POR_RUBRO = {
    "Verduras": "Costo Directo - Operación (Exonerado IGV)",
    "Carnes": "Costo Directo - Operación",
    "Pescados y mariscos": "Costo Directo - Operación",
    "Abarrotes": "Costo Directo - Operación",
    "Abarrotes secos": "Costo Directo - Operación",
    "Frutas": "Costo Directo - Operación",
    "Tubérculos": "Costo Directo - Operación",
    "Lácteos": "Costo Directo - Operación",
    "Bebidas": "Costo Directo - Operación",
    "Embutidos": "Costo Directo - Operación",
    "Panadería": "Costo Directo - Operación",
    "Congelados": "Costo Directo - Operación",
    "Condimentos": "Costo Directo - Operación",
    "Descartables": "Insumos Operativos",
    "Limpieza": "Insumos Operativos",
    "Higiene": "Insumos Operativos",
    "Gas y combustible": "Servicios / Energía",
    "Fletes y transporte": "Logística y Transporte",
    "Mantenimiento": "Mantenimiento",
    "EPP y seguridad": "Seguridad y Salud",
    "Insumos menores": "Gastos Operativos",
    "Administración": "Gastos Administrativos",
    "Otros": "Otros Gastos",
}


def normalizar_semana(val) -> str:
    txt = "".join(ch for ch in str(val or "") if ch.isdigit())
    return txt.lstrip("0") or ("0" if txt else "")


def obtener_eerr(rubro: str) -> str:
    return EERR_POR_RUBRO.get(str(rubro or "").strip(), "Costo Directo - Operación")


def obtener_rubros_actuales() -> list[str]:
    return list(RUBROS_OFICIALES)


def registrar_nuevo_rubro(nombre: str) -> str:
    return str(nombre or "").strip()


def obtener_proveedores_verduras() -> list[str]:
    return ["ARACELY", "BARBOZA", "CELINA", "CHACON", "ERIKA", "JOSE"]


def obtener_memoria_predictiva() -> dict:
    return {}


def predecir_rubro_insumo(insumo: str = "", proveedor: str = ""):
    txt = f"{insumo} {proveedor}".lower()
    if any(k in txt for k in ["camote", "cebolla", "ajo", "tomate", "aji", "maiz", "pepinillo", "repollo", "limon", "lechuga", "zanahoria", "apio", "culantro"]):
        return ("Verduras", "Coincidencia de verdura", 0.92)
    if any(k in txt for k in ["pollo", "res", "cerdo", "gallina", "pavita", "mondongo", "molleja", "chicharron"]):
        return ("Carnes", "Coincidencia cárnica", 0.90)
    if any(k in txt for k in ["arroz", "aceite", "azucar", "fideo", "lenteja", "menestra"]):
        return ("Abarrotes", "Coincidencia abarrotes", 0.88)
    return ("Insumos menores", "Regla base", 0.60)


def _obtener_database_url() -> str:
    url = ""
    try:
        if hasattr(st, "secrets") and "DATABASE_URL" in st.secrets:
            url = str(st.secrets["DATABASE_URL"] or "").strip()
    except Exception:
        url = ""
    if not url:
        url = str(os.environ.get("DATABASE_URL") or "").strip()
    return url


def obtener_conexion():
    url = _obtener_database_url()
    if not url:
        raise RuntimeError("DATABASE_URL no está configurada en Streamlit Secrets ni en el entorno.")
    return psycopg2.connect(url, sslmode="require")


def _get_conn():
    return obtener_conexion()


def asegurar_esquema_erp_bd() -> None:
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS public.secuencias_ordenes_erp (
                    anio TEXT PRIMARY KEY,
                    ultimo_numero INTEGER NOT NULL DEFAULT 0,
                    actualizado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
                );
                CREATE TABLE IF NOT EXISTS public.ordenes_pedido_erp (
                    codigo_orden TEXT PRIMARY KEY,
                    anio TEXT NOT NULL DEFAULT '2026',
                    op TEXT NOT NULL DEFAULT 'ACP',
                    sem TEXT NOT NULL DEFAULT '0',
                    proveedor TEXT NOT NULL DEFAULT '',
                    fecha_pedido TEXT NOT NULL,
                    estado TEXT NOT NULL DEFAULT 'EN_PRESUPUESTO',
                    observaciones TEXT DEFAULT '',
                    creado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
                    actualizado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
                );
                CREATE TABLE IF NOT EXISTS public.ordenes_facturas_erp (
                    id BIGSERIAL PRIMARY KEY,
                    codigo_orden TEXT NOT NULL,
                    proveedor TEXT NOT NULL DEFAULT '',
                    numero_factura TEXT NOT NULL,
                    monto_referencial NUMERIC(12,2) DEFAULT 0,
                    origen TEXT NOT NULL DEFAULT 'PRESUPUESTOS',
                    actualizado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE (codigo_orden, proveedor, numero_factura)
                );
                CREATE TABLE IF NOT EXISTS public.evidencias_ordenes_erp (
                    id BIGSERIAL PRIMARY KEY,
                    codigo_orden TEXT NOT NULL,
                    tipo_doc TEXT NOT NULL,
                    nombre_archivo TEXT NOT NULL,
                    sha256 TEXT NOT NULL,
                    mime_type TEXT DEFAULT 'application/octet-stream',
                    contenido_b64 TEXT NOT NULL,
                    creado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE (codigo_orden, sha256)
                );
                CREATE TABLE IF NOT EXISTS public.cuentas_por_pagar_erp (
                    id_cuenta TEXT PRIMARY KEY,
                    codigo_orden TEXT NOT NULL,
                    origen TEXT NOT NULL DEFAULT 'ERP',
                    anio TEXT NOT NULL DEFAULT '2026',
                    op TEXT NOT NULL DEFAULT 'ACP',
                    sem TEXT NOT NULL DEFAULT '0',
                    proveedor TEXT NOT NULL DEFAULT '',
                    fecha_pedido TEXT NOT NULL,
                    fecha_pago TEXT DEFAULT '',
                    estado_pago TEXT NOT NULL DEFAULT 'Pendiente',
                    metodo_pago TEXT DEFAULT '',
                    monto_total NUMERIC(12,2) NOT NULL DEFAULT 0,
                    facturas_texto TEXT DEFAULT '',
                    observaciones TEXT DEFAULT '',
                    actualizado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
                );
                CREATE TABLE IF NOT EXISTS public.presupuestos_cerrados_erp (
                    clave TEXT PRIMARY KEY,
                    anio TEXT NOT NULL DEFAULT '2026',
                    op TEXT NOT NULL DEFAULT 'ACP',
                    sem TEXT NOT NULL DEFAULT '0',
                    fecha_cierre TEXT NOT NULL,
                    payload_json TEXT NOT NULL,
                    actualizado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            conn.commit()
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR asegurar_esquema_erp_bd]: {type(e).__name__}: {e}", flush=True)
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def generar_siguiente_codigo_orden(anio: str = "2026") -> str:
    anio_limpio = str(anio or "2026").strip() or "2026"
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                INSERT INTO public.secuencias_ordenes_erp (anio, ultimo_numero, actualizado_en)
                VALUES (%s, 1, CURRENT_TIMESTAMP)
                ON CONFLICT (anio) DO UPDATE SET
                    ultimo_numero = public.secuencias_ordenes_erp.ultimo_numero + 1,
                    actualizado_en = CURRENT_TIMESTAMP
                RETURNING ultimo_numero;
                """,
                (anio_limpio,),
            )
            nro = int(cur.fetchone()[0])
            conn.commit()
            return f"ORD-{anio_limpio}-{nro}"
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR generar_siguiente_codigo_orden]: {type(e).__name__}: {e}", flush=True)
        return f"ORD-{anio_limpio}-1"
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def registrar_orden_pedido_erp(
    codigo_orden: str,
    anio: str,
    op: str,
    sem: str,
    proveedor: str,
    fecha_pedido: str,
    observaciones: str = "",
    estado: str = "EN_PRESUPUESTO",
) -> bool:
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                INSERT INTO public.ordenes_pedido_erp
                    (codigo_orden, anio, op, sem, proveedor, fecha_pedido, estado, observaciones, actualizado_en)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (codigo_orden) DO UPDATE SET
                    anio = EXCLUDED.anio,
                    op = EXCLUDED.op,
                    sem = EXCLUDED.sem,
                    proveedor = EXCLUDED.proveedor,
                    estado = EXCLUDED.estado,
                    observaciones = COALESCE(NULLIF(EXCLUDED.observaciones, ''), public.ordenes_pedido_erp.observaciones),
                    actualizado_en = CURRENT_TIMESTAMP;
                """,
                (
                    str(codigo_orden).strip(),
                    str(anio or "2026").strip(),
                    str(op or "ACP").strip().upper(),
                    normalizar_semana(sem) or "0",
                    str(proveedor or "").strip().upper(),
                    str(fecha_pedido or date.today()),
                    estado,
                    str(observaciones or "").strip(),
                ),
            )
            conn.commit()
            return True
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR registrar_orden_pedido_erp]: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def listar_ordenes_pedido_erp() -> list[dict]:
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                SELECT codigo_orden, anio, op, sem, proveedor, fecha_pedido, estado, observaciones
                FROM public.ordenes_pedido_erp
                ORDER BY actualizado_en DESC;
                """
            )
            rows = cur.fetchall() or []
            return [
                {
                    "codigo_orden": r[0],
                    "anio": r[1],
                    "op": r[2],
                    "sem": r[3],
                    "proveedor": r[4],
                    "fecha_pedido": r[5],
                    "estado": r[6],
                    "observaciones": r[7],
                }
                for r in rows
            ]
        finally:
            cur.close()
    except Exception as e:
        print(f"[ERROR listar_ordenes_pedido_erp]: {type(e).__name__}: {e}", flush=True)
        return []
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _asegurar_tabla_cerrados_bd(conn) -> None:
    sql_pg = """
    CREATE TABLE IF NOT EXISTS public.presupuestos_cerrados_erp (
        clave TEXT PRIMARY KEY,
        anio TEXT NOT NULL DEFAULT '2026',
        op TEXT NOT NULL DEFAULT 'ACP',
        sem TEXT NOT NULL DEFAULT '0',
        fecha_cierre TEXT NOT NULL,
        payload_json TEXT NOT NULL,
        actualizado_en TIMESTAMPTZ DEFAULT CURRENT_TIMESTAMP
    );
    """
    cur = conn.cursor()
    try:
        cur.execute(sql_pg)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()


def cargar_cerrados_bd() -> dict[str, dict]:
    conn = None
    try:
        conn = obtener_conexion()
        _asegurar_tabla_cerrados_bd(conn)
        cur = conn.cursor()
        try:
            cur.execute("SELECT clave, payload_json FROM public.presupuestos_cerrados_erp")
            rows = cur.fetchall()
        finally:
            cur.close()

        out: dict[str, dict] = {}
        for clave, payload_json in rows or []:
            if not clave or not payload_json:
                continue
            data = json.loads(payload_json) if isinstance(payload_json, str) else payload_json
            if isinstance(data, dict):
                out[str(clave)] = data
        return out
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR cargar_cerrados_bd]: {type(e).__name__}: {e}", flush=True)
        return {}
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def guardar_cerrado_bd(clave: str, paquete: dict) -> bool:
    if not clave or not isinstance(paquete, dict):
        return False
    conn = None
    try:
        conn = obtener_conexion()
        _asegurar_tabla_cerrados_bd(conn)
        anio = str(paquete.get("anio") or "2026").strip()
        op = str(paquete.get("op") or "ACP").strip().upper()
        sem = normalizar_semana(paquete.get("sem")) or "0"
        fecha_cierre = str(paquete.get("fecha_cierre") or date.today())
        payload_str = json.dumps(paquete, ensure_ascii=False, default=str)

        sql_upsert = """
        INSERT INTO public.presupuestos_cerrados_erp
            (clave, anio, op, sem, fecha_cierre, payload_json, actualizado_en)
        VALUES (%s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
        ON CONFLICT (clave) DO UPDATE SET
            anio = EXCLUDED.anio,
            op = EXCLUDED.op,
            sem = EXCLUDED.sem,
            fecha_cierre = EXCLUDED.fecha_cierre,
            payload_json = EXCLUDED.payload_json,
            actualizado_en = CURRENT_TIMESTAMP;
        """
        cur = conn.cursor()
        try:
            cur.execute(sql_upsert, (str(clave), anio, op, sem, fecha_cierre, payload_str))
            conn.commit()
        finally:
            cur.close()
        return True
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR guardar_cerrado_bd] clave={clave}: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def eliminar_cerrado_bd(clave: str) -> bool:
    if not clave:
        return False
    conn = None
    try:
        conn = obtener_conexion()
        _asegurar_tabla_cerrados_bd(conn)
        cur = conn.cursor()
        try:
            cur.execute("DELETE FROM public.presupuestos_cerrados_erp WHERE clave = %s", (str(clave),))
            conn.commit()
        finally:
            cur.close()
        return True
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR eliminar_cerrado_bd]: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _split_facturas(texto: str) -> list[str]:
    partes = re.split(r"[,;/|\n]+", str(texto or ""))
    out = []
    for p in partes:
        limpio = re.sub(r"\s+", "", p.strip().upper())
        if limpio and limpio not in out:
            out.append(limpio)
    return out


def sincronizar_factura_bidireccional(
    codigo_orden: str,
    proveedor: str,
    facturas_texto: str,
    origen: str = "PRESUPUESTOS",
    monto_referencial: float = 0.0,
) -> list[str]:
    cod = str(codigo_orden or "").strip().upper()
    if not cod:
        return []
    prov = str(proveedor or "").strip().upper()
    facturas = _split_facturas(facturas_texto)
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            for fac in facturas:
                cur.execute(
                    """
                    INSERT INTO public.ordenes_facturas_erp
                        (codigo_orden, proveedor, numero_factura, monto_referencial, origen, actualizado_en)
                    VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (codigo_orden, proveedor, numero_factura) DO UPDATE SET
                        monto_referencial = CASE WHEN EXCLUDED.monto_referencial > 0 THEN EXCLUDED.monto_referencial ELSE public.ordenes_facturas_erp.monto_referencial END,
                        actualizado_en = CURRENT_TIMESTAMP;
                    """,
                    (cod, prov, fac, float(monto_referencial or 0.0), origen),
                )
            cur.execute(
                "SELECT DISTINCT numero_factura FROM public.ordenes_facturas_erp WHERE codigo_orden = %s ORDER BY numero_factura;",
                (cod,),
            )
            todas = [r[0] for r in (cur.fetchall() or []) if r and r[0]]
            texto_unificado = ", ".join(todas)
            cur.execute(
                """
                UPDATE public.cuentas_por_pagar_erp
                SET facturas_texto = %s, actualizado_en = CURRENT_TIMESTAMP
                WHERE codigo_orden = %s;
                """,
                (texto_unificado, cod),
            )
            conn.commit()
            return todas
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR sincronizar_factura_bidireccional]: {type(e).__name__}: {e}", flush=True)
        return facturas
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def obtener_facturas_orden_bd(codigo_orden: str) -> list[str]:
    cod = str(codigo_orden or "").strip().upper()
    if not cod:
        return []
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                "SELECT DISTINCT numero_factura FROM public.ordenes_facturas_erp WHERE codigo_orden = %s ORDER BY numero_factura;",
                (cod,),
            )
            return [r[0] for r in (cur.fetchall() or []) if r and r[0]]
        finally:
            cur.close()
    except Exception:
        return []
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def guardar_evidencia_orden_bd(codigo_orden: str, tipo_doc: str, nombre_archivo: str, raw_bytes: bytes, mime_type: str = "application/octet-stream") -> bool:
    cod = str(codigo_orden or "").strip().upper()
    if not cod or not raw_bytes:
        return False
    digest = hashlib.sha256(raw_bytes).hexdigest()
    b64 = base64.b64encode(raw_bytes).decode("ascii")
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                INSERT INTO public.evidencias_ordenes_erp
                    (codigo_orden, tipo_doc, nombre_archivo, sha256, mime_type, contenido_b64)
                VALUES (%s, %s, %s, %s, %s, %s)
                ON CONFLICT (codigo_orden, sha256) DO NOTHING;
                """,
                (cod, tipo_doc, nombre_archivo, digest, mime_type, b64),
            )
            conn.commit()
            return True
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR guardar_evidencia_orden_bd]: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def listar_evidencias_orden_bd(codigo_orden: str) -> list[dict]:
    cod = str(codigo_orden or "").strip().upper()
    if not cod:
        return []
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                SELECT id, tipo_doc, nombre_archivo, mime_type, contenido_b64, creado_en
                FROM public.evidencias_ordenes_erp
                WHERE codigo_orden = %s
                ORDER BY id DESC;
                """,
                (cod,),
            )
            rows = cur.fetchall() or []
            return [
                {
                    "id": r[0],
                    "tipo_doc": r[1],
                    "nombre_archivo": r[2],
                    "mime_type": r[3],
                    "bytes": base64.b64decode(r[4]) if r[4] else b"",
                    "creado_en": str(r[5]),
                }
                for r in rows
            ]
        finally:
            cur.close()
    except Exception:
        return []
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def sincronizar_cuentas_desde_filas_bd(filas: list[dict], anio_def: str = "2026") -> None:
    if not filas:
        return
    asegurar_esquema_erp_bd()
    grupos: dict[tuple[str, str], dict] = {}
    for f in filas:
        cod = str(f.get("ORDEN") or f.get("codigo_orden") or "").strip().upper()
        prov = str(f.get("PROVEEDOR") or "").strip().upper()
        if not cod or not prov:
            continue
        key = (cod, prov)
        if key not in grupos:
            grupos[key] = {
                "codigo_orden": cod,
                "anio": str(f.get("AÑO") or anio_def or "2026").strip(),
                "op": str(f.get("OP") or "ACP").strip().upper(),
                "sem": normalizar_semana(f.get("SEM")) or "0",
                "proveedor": prov,
                "fecha_pedido": str(f.get("FECHA_PEDIDO") or date.today()),
                "monto": 0.0,
                "cancelado": True,
                "metodo_pago": "",
                "facturas": [],
                "obs": [],
            }
        tot = float(f.get("TOTAL") or 0.0)
        grupos[key]["monto"] = round(grupos[key]["monto"] + tot, 2)
        est = str(f.get("ESTADO PAGO") or "Pendiente").strip()
        if est != "Cancelado":
            grupos[key]["cancelado"] = False
        met = str(f.get("MÉTODO PAGO") or "").strip()
        if met and not grupos[key]["metodo_pago"]:
            grupos[key]["metodo_pago"] = met
        for fac in _split_facturas(f.get("NÚMERO DE FACTURA") or f.get("FACTURA") or ""):
            if fac not in grupos[key]["facturas"]:
                grupos[key]["facturas"].append(fac)
        obs = str(f.get("OBSERVACIONES") or "").strip()
        if obs and obs not in grupos[key]["obs"]:
            grupos[key]["obs"].append(obs)

    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            for (cod, prov), g in grupos.items():
                id_cta = f"ERP|{cod}|{prov}"
                estado = "Cancelado" if g["cancelado"] else "Pendiente"
                fecha_pago = str(date.today()) if estado == "Cancelado" else ""
                facturas_exist = obtener_facturas_orden_bd(cod)
                facturas_comb = list(dict.fromkeys(facturas_exist + g["facturas"]))
                facturas_txt = ", ".join(facturas_comb)

                cur.execute(
                    """
                    INSERT INTO public.cuentas_por_pagar_erp
                        (id_cuenta, codigo_orden, origen, anio, op, sem, proveedor, fecha_pedido, fecha_pago, estado_pago, metodo_pago, monto_total, facturas_texto, observaciones, actualizado_en)
                    VALUES (%s, %s, 'ERP', %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (id_cuenta) DO UPDATE SET
                        anio = EXCLUDED.anio,
                        op = EXCLUDED.op,
                        sem = EXCLUDED.sem,
                        fecha_pago = CASE
                            WHEN EXCLUDED.estado_pago = 'Cancelado' AND COALESCE(public.cuentas_por_pagar_erp.fecha_pago, '') = '' THEN %s
                            WHEN EXCLUDED.estado_pago = 'Pendiente' THEN ''
                            ELSE public.cuentas_por_pagar_erp.fecha_pago
                        END,
                        estado_pago = EXCLUDED.estado_pago,
                        metodo_pago = CASE WHEN EXCLUDED.metodo_pago <> '' THEN EXCLUDED.metodo_pago ELSE public.cuentas_por_pagar_erp.metodo_pago END,
                        monto_total = EXCLUDED.monto_total,
                        facturas_texto = CASE WHEN EXCLUDED.facturas_texto <> '' THEN EXCLUDED.facturas_texto ELSE public.cuentas_por_pagar_erp.facturas_texto END,
                        observaciones = CASE WHEN EXCLUDED.observaciones <> '' THEN EXCLUDED.observaciones ELSE public.cuentas_por_pagar_erp.observaciones END,
                        actualizado_en = CURRENT_TIMESTAMP;
                    """,
                    (
                        id_cta,
                        cod,
                        g["anio"],
                        g["op"],
                        g["sem"],
                        prov,
                        g["fecha_pedido"],
                        fecha_pago,
                        estado,
                        g["metodo_pago"],
                        g["monto"],
                        facturas_txt,
                        " | ".join(g["obs"]),
                        str(date.today()),
                    ),
                )
            conn.commit()
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR sincronizar_cuentas_desde_filas_bd]: {type(e).__name__}: {e}", flush=True)
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def registrar_deuda_manual_bd(
    anio: str,
    op: str,
    sem: str,
    proveedor: str,
    fecha_pedido: str,
    monto_total: float,
    metodo_pago: str,
    facturas_texto: str = "",
    observaciones: str = "",
    cancelado: bool = False,
) -> bool:
    asegurar_esquema_erp_bd()
    prov = str(proveedor or "").strip().upper()
    if not prov:
        return False
    cod_manual = f"MAN-{str(anio or '2026').strip()}-{int(date.today().strftime('%Y%m%d'))}-{abs(hash(prov + facturas_texto + str(monto_total))) % 9000 + 1000}"
    id_cta = f"MANUAL|{cod_manual}|{prov}"
    estado = "Cancelado" if cancelado else "Pendiente"
    fecha_pago = str(date.today()) if cancelado else ""
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                INSERT INTO public.cuentas_por_pagar_erp
                    (id_cuenta, codigo_orden, origen, anio, op, sem, proveedor, fecha_pedido, fecha_pago, estado_pago, metodo_pago, monto_total, facturas_texto, observaciones, actualizado_en)
                VALUES (%s, %s, 'MANUAL', %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP);
                """,
                (
                    id_cta,
                    cod_manual,
                    str(anio or "2026").strip(),
                    str(op or "ACP").strip().upper(),
                    normalizar_semana(sem) or "0",
                    prov,
                    str(fecha_pedido or date.today()),
                    fecha_pago,
                    estado,
                    str(metodo_pago or "").strip(),
                    float(monto_total or 0.0),
                    ", ".join(_split_facturas(facturas_texto)),
                    str(observaciones or "").strip(),
                ),
            )
            conn.commit()
            return True
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR registrar_deuda_manual_bd]: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def listar_cuentas_por_pagar_bd() -> list[dict]:
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                SELECT id_cuenta, codigo_orden, origen, anio, op, sem, proveedor,
                       fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                       monto_total, facturas_texto, observaciones
                FROM public.cuentas_por_pagar_erp
                ORDER BY estado_pago DESC, fecha_pedido DESC, codigo_orden DESC;
                """
            )
            rows = cur.fetchall() or []
            return [
                {
                    "id_cuenta": r[0],
                    "codigo_orden": r[1],
                    "origen": r[2],
                    "anio": r[3],
                    "op": r[4],
                    "sem": r[5],
                    "proveedor": r[6],
                    "fecha_pedido": r[7],
                    "fecha_pago": r[8] or "",
                    "estado_pago": r[9] or "Pendiente",
                    "metodo_pago": r[10] or "",
                    "monto_total": float(r[11] or 0.0),
                    "facturas_texto": r[12] or "",
                    "observaciones": r[13] or "",
                }
                for r in rows
            ]
        finally:
            cur.close()
    except Exception as e:
        print(f"[ERROR listar_cuentas_por_pagar_bd]: {type(e).__name__}: {e}", flush=True)
        return []
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def actualizar_cuenta_por_pagar_bd(id_cuenta: str, cancelado: bool, metodo_pago: str, facturas_texto: str) -> bool:
    asegurar_esquema_erp_bd()
    estado = "Cancelado" if cancelado else "Pendiente"
    fecha_pago = str(date.today()) if cancelado else ""
    facturas_limpias = ", ".join(_split_facturas(facturas_texto))
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute(
                """
                UPDATE public.cuentas_por_pagar_erp
                SET estado_pago = %s,
                    fecha_pago = CASE
                        WHEN %s = 'Cancelado' AND COALESCE(fecha_pago, '') = '' THEN %s
                        WHEN %s = 'Pendiente' THEN ''
                        ELSE fecha_pago
                    END,
                    metodo_pago = %s,
                    facturas_texto = %s,
                    actualizado_en = CURRENT_TIMESTAMP
                WHERE id_cuenta = %s
                RETURNING codigo_orden, proveedor;
                """,
                (estado, estado, fecha_pago, estado, str(metodo_pago or "").strip(), facturas_limpias, id_cuenta),
            )
            row = cur.fetchone()
            if row:
                cod, prov = row[0], row[1]
                for fac in _split_facturas(facturas_limpias):
                    cur.execute(
                        """
                        INSERT INTO public.ordenes_facturas_erp
                            (codigo_orden, proveedor, numero_factura, monto_referencial, origen, actualizado_en)
                        VALUES (%s, %s, %s, 0, 'CUENTAS_POR_PAGAR', CURRENT_TIMESTAMP)
                        ON CONFLICT (codigo_orden, proveedor, numero_factura) DO NOTHING;
                        """,
                        (cod, prov, fac),
                    )
            conn.commit()
            return True
        finally:
            cur.close()
    except Exception as e:
        if conn is not None:
            try:
                conn.rollback()
            except Exception:
                pass
        print(f"[ERROR actualizar_cuenta_por_pagar_bd]: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def eliminar_cuenta_manual_bd(id_cuenta: str) -> bool:
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute("DELETE FROM public.cuentas_por_pagar_erp WHERE id_cuenta = %s AND origen = 'MANUAL';", (id_cuenta,))
            conn.commit()
            return True
        finally:
            cur.close()
    except Exception:
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def limpiar_ordenes_vacias_bd(codigos_activos: set[str]) -> None:
    asegurar_esquema_erp_bd()
    conn = None
    try:
        conn = obtener_conexion()
        cur = conn.cursor()
        try:
            cur.execute("SELECT codigo_orden FROM public.ordenes_pedido_erp;")
            existentes = [r[0] for r in (cur.fetchall() or [])]
            for cod in existentes:
                if cod not in codigos_activos:
                    cur.execute("DELETE FROM public.ordenes_pedido_erp WHERE codigo_orden = %s;", (cod,))
                    cur.execute("DELETE FROM public.cuentas_por_pagar_erp WHERE codigo_orden = %s AND origen = 'ERP';", (cod,))
            conn.commit()
        finally:
            cur.close()
    except Exception:
        pass
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def cargar_cierres_desde_presupuestos_bd(anio_def: str = "2026") -> dict[str, dict]:
    return {}
