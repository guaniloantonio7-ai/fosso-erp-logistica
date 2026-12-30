import json
import os
import re
from datetime import date, datetime
from typing import Any

import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

CENTROS_COSTO = [
    "ACP",
    "UNIFRUTTI",
    "ALAYA",
    "DANPER CHEPEN",
    "DANPER MUCHIK",
    "DANPER GRAU",
    "STI",
    "CARRANZA",
    "AGROLMOS",
    "FOOD BANK",
]

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "HALEMA",
    "HALEMA TRUX",
    "HALEMA CIX",
    "MOLINO",
    "PROLACNOR",
    "FRIGONOR",
    "SHUGUR",
    "YUGOCORP",
    "SANTA ISABEL",
    "BODE",
    "JOSAB",
    "SALDAÑA",
    "OVOFRESH",
    "SUPERAVE",
    "HUEVOS",
    "KALIDAD",
    "RAVINES ARROZ",
    "CHARLY",
    "INDUSTRIAS REGINA CHU S.A.C",
    "FOOD BANK",
]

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

METODOS_PAGO_FOSSO = [
    "tarjeta Sr Milagros",
    "telecrédito",
    "Caja chica",
    "Caja pilar",
    "Otros metodos",
]

_MEM_CERRADOS: dict[str, dict[str, Any]] = {}
_MEM_CUENTAS: list[dict[str, Any]] = []
_MEM_ORDENES: dict[str, dict[str, Any]] = {}
_MEM_EVIDENCIAS: dict[str, list[dict[str, Any]]] = {}
_MEM_FACTURAS: dict[str, list[str]] = {}
_MEM_SEQ_ORDEN: dict[str, int] = {}


def _get_db_url() -> str:
    url = os.environ.get("DATABASE_URL") or os.environ.get("SUPABASE_DB_URL") or ""
    if not url:
        try:
            url = str(st.secrets.get("DATABASE_URL") or st.secrets.get("SUPABASE_DB_URL") or "")
        except Exception:
            url = ""
    return url.strip()


def _get_conn():
    url = _get_db_url()
    if not url:
        return None
    return psycopg2.connect(url, cursor_factory=RealDictCursor)


def normalizar_semana(val: Any) -> str:
    txt = "".join(ch for ch in str(val or "") if ch.isdigit())
    return txt.lstrip("0") or ("0" if txt else "")


def normalizar_estado_pago(estado: Any, cancelado: bool | None = None) -> str:
    if cancelado is True:
        return "CANCELADO"
    if cancelado is False:
        return "Pendiente"
    txt = str(estado or "").replace("🟢", "").replace("🔴", "").strip().upper()
    if txt in {"CANCELADO", "PAGADO", "TRUE", "1", "SI", "SÍ"}:
        return "CANCELADO"
    return "Pendiente"


def obtener_proveedores_verduras() -> list[str]:
    return ["SALDAÑA", "AGROVERDURAS NORTE", "VERDURAS TRUJILLO"]


def obtener_rubros_actuales() -> list[str]:
    return list(RUBROS_OFICIALES)


def obtener_eerr(rubro: str) -> str:
    r = str(rubro or "").strip().lower()
    if r in {"administración", "fletes y transporte", "mantenimiento", "epp y seguridad"}:
        return "Gastos operativos - Logística"
    return "Costo de ventas - Materia prima"


def predecir_rubro_insumo(insumo: str, proveedor: str) -> tuple[str, str]:
    txt = f"{insumo or ''} {proveedor or ''}".lower()
    if any(k in txt for k in ["lechuga", "tomate", "cebolla", "culantro", "espinaca", "pepinillo", "repollo", "verdura", "saldaña"]):
        return ("Verduras", "Exonerado IGV")
    if any(k in txt for k in ["pollo", "res", "cerdo", "gallina", "pavita", "carne", "mondongo", "frigonor", "superave"]):
        return ("Carnes", "Gravado IGV")
    if any(k in txt for k in ["arroz", "aceite", "azúcar", "fideos", "menestra", "makro", "molino"]):
        return ("Abarrotes", "Gravado IGV")
    return ("Insumos menores", "Gravado IGV")


def _ensure_tables(conn) -> None:
    with conn.cursor() as cur:
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS fosso_ordenes (
                codigo_orden TEXT PRIMARY KEY,
                anio TEXT,
                op TEXT,
                sem TEXT,
                proveedor TEXT,
                fecha_pedido TEXT,
                estado TEXT,
                updated_at TIMESTAMP DEFAULT NOW()
            );
            CREATE TABLE IF NOT EXISTS fosso_cuentas_por_pagar (
                id_cuenta TEXT PRIMARY KEY,
                codigo_orden TEXT,
                origen TEXT,
                anio TEXT,
                op TEXT,
                sem TEXT,
                rubro TEXT DEFAULT 'Insumos menores',
                proveedor TEXT,
                fecha_pedido TEXT,
                fecha_pago TEXT DEFAULT '',
                estado_pago TEXT DEFAULT 'Pendiente',
                metodo_pago TEXT DEFAULT '',
                monto_total DOUBLE PRECISION DEFAULT 0,
                facturas_texto TEXT DEFAULT '',
                observaciones TEXT DEFAULT '',
                updated_at TIMESTAMP DEFAULT NOW()
            );
            CREATE TABLE IF NOT EXISTS fosso_cerrados (
                clave TEXT PRIMARY KEY,
                payload_json TEXT NOT NULL,
                updated_at TIMESTAMP DEFAULT NOW()
            );
            CREATE TABLE IF NOT EXISTS fosso_evidencias (
                id SERIAL PRIMARY KEY,
                codigo_orden TEXT,
                tipo TEXT,
                nombre_archivo TEXT,
                mime_type TEXT,
                contenido BYTEA,
                created_at TIMESTAMP DEFAULT NOW()
            );
            CREATE TABLE IF NOT EXISTS fosso_facturas_orden (
                codigo_orden TEXT,
                factura TEXT,
                proveedor TEXT,
                origen TEXT,
                PRIMARY KEY (codigo_orden, factura)
            );
            """
        )
        cur.execute(
            """
            ALTER TABLE fosso_cuentas_por_pagar
            ADD COLUMN IF NOT EXISTS rubro TEXT DEFAULT 'Insumos menores';
            """
        )
    conn.commit()


def generar_siguiente_codigo_orden(anio: str = "2026") -> str:
    yr = str(anio or date.today().year).strip()
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT codigo_orden FROM fosso_ordenes WHERE codigo_orden LIKE %s",
                    (f"ORD-{yr}-%",),
                )
                rows = cur.fetchall()
            max_n = 0
            for r in rows:
                m = re.search(r"-(\d+)$", str(r.get("codigo_orden") or ""))
                if m:
                    max_n = max(max_n, int(m.group(1)))
            return f"ORD-{yr}-{max_n + 1}"
        except Exception:
            pass
        finally:
            conn.close()

    nxt = _MEM_SEQ_ORDEN.get(yr, 0) + 1
    _MEM_SEQ_ORDEN[yr] = nxt
    return f"ORD-{yr}-{nxt}"


def registrar_orden_pedido_erp(
    codigo_orden: str,
    anio: str,
    op: str,
    sem: str,
    proveedor: str,
    fecha_pedido: str,
    estado: str = "EN_PRESUPUESTO",
) -> bool:
    cod = str(codigo_orden or "").strip().upper()
    prov = re.sub(r"\s+", " ", str(proveedor or "SIN PROVEEDOR").strip().upper())
    _MEM_ORDENES[cod] = {
        "codigo_orden": cod,
        "anio": str(anio),
        "op": str(op).upper(),
        "sem": normalizar_semana(sem) or "0",
        "proveedor": prov,
        "fecha_pedido": str(fecha_pedido),
        "estado": estado,
    }
    conn = _get_conn()
    if conn is None:
        return True
    try:
        _ensure_tables(conn)
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO fosso_ordenes (codigo_orden, anio, op, sem, proveedor, fecha_pedido, estado, updated_at)
                VALUES (%s, %s, %s, %s, %s, %s, %s, NOW())
                ON CONFLICT (codigo_orden) DO UPDATE SET
                    anio = EXCLUDED.anio,
                    op = EXCLUDED.op,
                    sem = EXCLUDED.sem,
                    proveedor = EXCLUDED.proveedor,
                    fecha_pedido = EXCLUDED.fecha_pedido,
                    estado = EXCLUDED.estado,
                    updated_at = NOW();
                """,
                (cod, str(anio), str(op).upper(), normalizar_semana(sem) or "0", prov, str(fecha_pedido), estado),
            )
        conn.commit()
        return True
    except Exception:
        return False
    finally:
        conn.close()


def limpiar_ordenes_vacias_bd(codigos_activos: set[str]) -> int:
    activos = {str(c).strip().upper() for c in (codigos_activos or set())}
    for k in [k for k in _MEM_ORDENES if k not in activos]:
        del _MEM_ORDENES[k]
    conn = _get_conn()
    if conn is None:
        return 0
    try:
        _ensure_tables(conn)
        with conn.cursor() as cur:
            if activos:
                cur.execute("DELETE FROM fosso_ordenes WHERE NOT (codigo_orden = ANY(%s))", (list(activos),))
            else:
                cur.execute("DELETE FROM fosso_ordenes")
            deleted = cur.rowcount
        conn.commit()
        return deleted
    except Exception:
        return 0
    finally:
        conn.close()


def listar_proveedores_bd() -> list[str]:
    provs = set(PROVEEDORES_MAESTROS)
    for r in _MEM_CUENTAS:
        if r.get("proveedor"):
            provs.add(str(r["proveedor"]).strip().upper())
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute("SELECT DISTINCT UPPER(TRIM(proveedor)) AS p FROM fosso_cuentas_por_pagar WHERE proveedor IS NOT NULL")
                for r in cur.fetchall():
                    if r.get("p"):
                        provs.add(str(r["p"]))
        except Exception:
            pass
        finally:
            conn.close()
    return sorted(provs)


def sincronizar_cuentas_desde_filas_bd(filas_pres: list[dict], anio_def: str = "2026") -> int:
    grupos: dict[str, dict[str, Any]] = {}
    for f in filas_pres or []:
        cod = str(f.get("ORDEN") or "").strip().upper()
        if not cod:
            continue
        prov = re.sub(r"\s+", " ", str(f.get("PROVEEDOR") or "SIN PROVEEDOR").strip().upper())
        rub = str(f.get("RUBRO") or "Insumos menores").strip()
        cant = float(f.get("CANTIDAD") or 0.0)
        prec = float(f.get("PRECIO") or 0.0)
        desc = float(f.get("DESCUENTO") or 0.0)
        tot = float(f.get("TOTAL") if f.get("TOTAL") is not None else round((cant * prec) - desc, 2))
        cancelado = bool(f.get("CANCELADO", False))
        estado = normalizar_estado_pago(f.get("ESTADO PAGO"), cancelado)
        facs = str(f.get("NÚMERO DE FACTURA") or "").strip().upper()
        met = str(f.get("MÉTODO PAGO") or "").strip()
        obs = str(f.get("OBSERVACIONES") or "").strip()

        if cod not in grupos:
            grupos[cod] = {
                "id_cuenta": f"CXP-{cod}",
                "codigo_orden": cod,
                "origen": "PRESUPUESTOS",
                "anio": str(f.get("AÑO") or anio_def).strip(),
                "op": str(f.get("OP") or "ACP").strip().upper(),
                "sem": normalizar_semana(f.get("SEM")) or "0",
                "rubro": rub,
                "proveedor": prov,
                "fecha_pedido": str(f.get("FECHA_PEDIDO") or date.today()),
                "fecha_pago": str(date.today()) if estado == "CANCELADO" else "",
                "estado_pago": estado,
                "metodo_pago": met,
                "monto_total": 0.0,
                "facturas_texto": facs,
                "observaciones": obs,
            }
        grupos[cod]["monto_total"] = round(float(grupos[cod]["monto_total"]) + tot, 2)
        if facs:
            grupos[cod]["facturas_texto"] = facs
        if met:
            grupos[cod]["metodo_pago"] = met
        if estado == "CANCELADO":
            grupos[cod]["estado_pago"] = "CANCELADO"
            grupos[cod]["fecha_pago"] = grupos[cod]["fecha_pago"] or str(date.today())

    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                for g in grupos.values():
                    cur.execute(
                        """
                        INSERT INTO fosso_cuentas_por_pagar (
                            id_cuenta, codigo_orden, origen, anio, op, sem, rubro, proveedor,
                            fecha_pedido, fecha_pago, estado_pago, metodo_pago, monto_total,
                            facturas_texto, observaciones, updated_at
                        )
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,NOW())
                        ON CONFLICT (id_cuenta) DO UPDATE SET
                            rubro = EXCLUDED.rubro,
                            proveedor = EXCLUDED.proveedor,
                            monto_total = EXCLUDED.monto_total,
                            facturas_texto = CASE WHEN EXCLUDED.facturas_texto <> '' THEN EXCLUDED.facturas_texto ELSE fosso_cuentas_por_pagar.facturas_texto END,
                            metodo_pago = CASE WHEN EXCLUDED.metodo_pago <> '' THEN EXCLUDED.metodo_pago ELSE fosso_cuentas_por_pagar.metodo_pago END,
                            estado_pago = CASE WHEN EXCLUDED.estado_pago = 'CANCELADO' THEN 'CANCELADO' ELSE fosso_cuentas_por_pagar.estado_pago END,
                            fecha_pago = CASE WHEN EXCLUDED.estado_pago = 'CANCELADO' AND fosso_cuentas_por_pagar.fecha_pago = '' THEN EXCLUDED.fecha_pago ELSE fosso_cuentas_por_pagar.fecha_pago END,
                            updated_at = NOW();
                        """,
                        (
                            g["id_cuenta"], g["codigo_orden"], g["origen"], g["anio"], g["op"], g["sem"],
                            g["rubro"], g["proveedor"], g["fecha_pedido"], g["fecha_pago"], g["estado_pago"],
                            g["metodo_pago"], g["monto_total"], g["facturas_texto"], g["observaciones"],
                        ),
                    )
            conn.commit()
            return len(grupos)
        except Exception:
            pass
        finally:
            conn.close()

    by_id = {r["id_cuenta"]: dict(r) for r in _MEM_CUENTAS}
    for k, g in grupos.items():
        if k in by_id:
            prev = by_id[k]
            g["estado_pago"] = "CANCELADO" if (g["estado_pago"] == "CANCELADO" or prev.get("estado_pago") == "CANCELADO") else "Pendiente"
            g["fecha_pago"] = prev.get("fecha_pago") or g["fecha_pago"]
            g["metodo_pago"] = g["metodo_pago"] or prev.get("metodo_pago", "")
            g["facturas_texto"] = g["facturas_texto"] or prev.get("facturas_texto", "")
        by_id[k] = g
    _MEM_CUENTAS[:] = list(by_id.values())
    return len(grupos)


def listar_cuentas_por_pagar_bd() -> list[dict]:
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute(
                    """
                    SELECT id_cuenta, codigo_orden, origen, anio, op, sem,
                           COALESCE(rubro, 'Insumos menores') AS rubro,
                           UPPER(TRIM(proveedor)) AS proveedor,
                           fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                           monto_total, facturas_texto, observaciones
                    FROM fosso_cuentas_por_pagar
                    ORDER BY proveedor ASC, fecha_pedido DESC, codigo_orden DESC;
                    """
                )
                rows = [dict(r) for r in cur.fetchall()]
                for r in rows:
                    r["estado_pago"] = normalizar_estado_pago(r.get("estado_pago"))
                return rows
        except Exception:
            pass
        finally:
            conn.close()
    return [dict(r) for r in _MEM_CUENTAS]


def actualizar_cuenta_por_pagar_bd(
    id_cuenta: str,
    cancelado: bool,
    metodo_pago: str = "",
    facturas_texto: str = "",
    rubro: str | None = None,
) -> bool:
    estado = "CANCELADO" if cancelado else "Pendiente"
    fecha_pago = str(date.today()) if cancelado else ""
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                if rubro is not None:
                    cur.execute(
                        """
                        UPDATE fosso_cuentas_por_pagar
                        SET estado_pago = %s, fecha_pago = %s, metodo_pago = %s,
                            facturas_texto = %s, rubro = %s, updated_at = NOW()
                        WHERE id_cuenta = %s;
                        """,
                        (estado, fecha_pago, metodo_pago, facturas_texto, rubro, id_cuenta),
                    )
                else:
                    cur.execute(
                        """
                        UPDATE fosso_cuentas_por_pagar
                        SET estado_pago = %s, fecha_pago = %s, metodo_pago = %s,
                            facturas_texto = %s, updated_at = NOW()
                        WHERE id_cuenta = %s;
                        """,
                        (estado, fecha_pago, metodo_pago, facturas_texto, id_cuenta),
                    )
            conn.commit()
            return True
        except Exception:
            return False
        finally:
            conn.close()

    for r in _MEM_CUENTAS:
        if r.get("id_cuenta") == id_cuenta:
            r["estado_pago"] = estado
            r["fecha_pago"] = fecha_pago
            r["metodo_pago"] = metodo_pago
            r["facturas_texto"] = facturas_texto
            if rubro is not None:
                r["rubro"] = rubro
            return True
    return False


def eliminar_cuentas_por_pagar_bd(ids_cuenta: list[str]) -> int:
    ids = [str(i) for i in (ids_cuenta or []) if i]
    if not ids:
        return 0
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute("DELETE FROM fosso_cuentas_por_pagar WHERE id_cuenta = ANY(%s);", (ids,))
                deleted = cur.rowcount
            conn.commit()
            return deleted
        except Exception:
            return 0
        finally:
            conn.close()

    antes = len(_MEM_CUENTAS)
    ids_set = set(ids)
    _MEM_CUENTAS[:] = [r for r in _MEM_CUENTAS if r.get("id_cuenta") not in ids_set]
    return antes - len(_MEM_CUENTAS)


def registrar_deuda_manual_bd(
    anio: str,
    op: str,
    sem: str,
    proveedor: str,
    fecha_pedido: str,
    monto_total: float,
    metodo_pago: str = "",
    facturas_texto: str = "",
    cancelado: bool = False,
    rubro: str = "Insumos menores",
) -> bool:
    stamp = datetime.now().strftime("%Y%m%d%H%M%S%f")
    id_cta = f"MAN-{stamp}"
    prov = re.sub(r"\s+", " ", str(proveedor or "SIN PROVEEDOR").strip().upper())
    estado = "CANCELADO" if cancelado else "Pendiente"
    fecha_pago = str(date.today()) if cancelado else ""
    fila = {
        "id_cuenta": id_cta,
        "codigo_orden": f"MAN-{anio}-{normalizar_semana(sem) or '0'}",
        "origen": "MANUAL",
        "anio": str(anio),
        "op": str(op).upper(),
        "sem": normalizar_semana(sem) or "0",
        "rubro": str(rubro or "Insumos menores").strip(),
        "proveedor": prov,
        "fecha_pedido": str(fecha_pedido),
        "fecha_pago": fecha_pago,
        "estado_pago": estado,
        "metodo_pago": metodo_pago,
        "monto_total": round(float(monto_total or 0.0), 2),
        "facturas_texto": str(facturas_texto or "").strip().upper(),
        "observaciones": "Registro manual",
    }
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO fosso_cuentas_por_pagar (
                        id_cuenta, codigo_orden, origen, anio, op, sem, rubro, proveedor,
                        fecha_pedido, fecha_pago, estado_pago, metodo_pago, monto_total,
                        facturas_texto, observaciones, updated_at
                    )
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,NOW());
                    """,
                    (
                        fila["id_cuenta"], fila["codigo_orden"], fila["origen"], fila["anio"], fila["op"],
                        fila["sem"], fila["rubro"], fila["proveedor"], fila["fecha_pedido"], fila["fecha_pago"],
                        fila["estado_pago"], fila["metodo_pago"], fila["monto_total"], fila["facturas_texto"],
                        fila["observaciones"],
                    ),
                )
            conn.commit()
            return True
        except Exception:
            return False
        finally:
            conn.close()

    _MEM_CUENTAS.append(fila)
    return True


def sincronizar_factura_bidireccional(codigo_orden: str, proveedor: str, facturas_texto: str, origen: str = "ERP") -> list[str]:
    cod = str(codigo_orden or "").strip().upper()
    prov = re.sub(r"\s+", " ", str(proveedor or "").strip().upper())
    nuevas = [re.sub(r"\s+", " ", x.strip().upper()) for x in re.split(r"[,;]+", str(facturas_texto or "")) if x.strip()]
    existentes = list(_MEM_FACTURAS.get(cod, []))
    for f in nuevas:
        if f not in existentes:
            existentes.append(f)
    _MEM_FACTURAS[cod] = existentes

    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                for f in nuevas:
                    cur.execute(
                        """
                        INSERT INTO fosso_facturas_orden (codigo_orden, factura, proveedor, origen)
                        VALUES (%s, %s, %s, %s)
                        ON CONFLICT (codigo_orden, factura) DO NOTHING;
                        """,
                        (cod, f, prov, origen),
                    )
                cur.execute("SELECT factura FROM fosso_facturas_orden WHERE codigo_orden = %s;", (cod,))
                db_list = [str(r["factura"]) for r in cur.fetchall()]
                if db_list:
                    existentes = sorted(set(existentes + db_list))
                joined = ", ".join(existentes)
                cur.execute(
                    "UPDATE fosso_cuentas_por_pagar SET facturas_texto = %s, updated_at = NOW() WHERE codigo_orden = %s;",
                    (joined, cod),
                )
            conn.commit()
        except Exception:
            pass
        finally:
            conn.close()

    joined = ", ".join(existentes)
    for r in _MEM_CUENTAS:
        if r.get("codigo_orden") == cod:
            r["facturas_texto"] = joined
    return existentes


def guardar_evidencia_orden_bd(codigo_orden: str, tipo: str, nombre_archivo: str, contenido: bytes, mime_type: str) -> bool:
    cod = str(codigo_orden or "").strip().upper()
    _MEM_EVIDENCIAS.setdefault(cod, []).append({
        "codigo_orden": cod,
        "tipo": tipo,
        "nombre_archivo": nombre_archivo,
        "mime_type": mime_type,
        "size": len(contenido or b""),
    })
    conn = _get_conn()
    if conn is None:
        return True
    try:
        _ensure_tables(conn)
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO fosso_evidencias (codigo_orden, tipo, nombre_archivo, mime_type, contenido)
                VALUES (%s, %s, %s, %s, %s);
                """,
                (cod, tipo, nombre_archivo, mime_type, psycopg2.Binary(contenido or b"")),
            )
        conn.commit()
        return True
    except Exception:
        return False
    finally:
        conn.close()


def listar_evidencias_orden_bd(codigo_orden: str) -> list[dict]:
    cod = str(codigo_orden or "").strip().upper()
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT id, codigo_orden, tipo, nombre_archivo, mime_type, created_at FROM fosso_evidencias WHERE codigo_orden = %s ORDER BY id DESC;",
                    (cod,),
                )
                return [dict(r) for r in cur.fetchall()]
        except Exception:
            pass
        finally:
            conn.close()
    return list(_MEM_EVIDENCIAS.get(cod, []))


def guardar_cerrado_bd(clave: str, paquete: dict) -> bool:
    k = str(clave).strip()
    _MEM_CERRADOS[k] = dict(paquete)
    conn = _get_conn()
    if conn is None:
        return True
    try:
        _ensure_tables(conn)
        payload = json.dumps(paquete, ensure_ascii=False, default=str)
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO fosso_cerrados (clave, payload_json, updated_at)
                VALUES (%s, %s, NOW())
                ON CONFLICT (clave) DO UPDATE SET payload_json = EXCLUDED.payload_json, updated_at = NOW();
                """,
                (k, payload),
            )
        conn.commit()
        return True
    except Exception:
        return False
    finally:
        conn.close()


def cargar_cerrados_bd() -> dict[str, dict]:
    conn = _get_conn()
    if conn is not None:
        try:
            _ensure_tables(conn)
            with conn.cursor() as cur:
                cur.execute("SELECT clave, payload_json FROM fosso_cerrados;")
                out = {}
                for r in cur.fetchall():
                    try:
                        out[str(r["clave"])] = json.loads(r["payload_json"])
                    except Exception:
                        pass
                return out
        except Exception:
            pass
        finally:
            conn.close()
    return {k: dict(v) for k, v in _MEM_CERRADOS.items()}
