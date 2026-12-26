import json
import os
from datetime import date

import psycopg2
import streamlit as st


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


def _asegurar_tabla_cerrados_bd(conn) -> None:
    """Crea la tabla de cierres persistentes en PostgreSQL/Supabase si aún no existe."""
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
    """Lee todos los presupuestos cerrados persistidos en BD."""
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
    """Inserta o actualiza un cierre específico en BD (upsert)."""
    if not clave or not isinstance(paquete, dict):
        return False

    conn = None
    try:
        conn = obtener_conexion()
        _asegurar_tabla_cerrados_bd(conn)

        anio = str(paquete.get("anio") or "2026").strip()
        op = str(paquete.get("op") or "ACP").strip().upper()
        sem = str(paquete.get("sem") or "0").strip()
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
    """Elimina un cierre de la BD únicamente cuando el usuario lo solicita."""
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
        print(f"[ERROR eliminar_cerrado_bd] clave={clave}: {type(e).__name__}: {e}", flush=True)
        return False
    finally:
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def cargar_cierres_desde_presupuestos_bd(anio_def: str = "2026") -> dict[str, dict]:
    """Reconstruye paquetes semanales desde los presupuestos ya guardados en BD."""
    fn_cons = globals().get("consultar_presupuestos")
    if not callable(fn_cons):
        return {}
    try:
        regs = fn_cons("Todas", "Todos", "Todos", "Todos", "Todos") or []
    except Exception:
        return {}

    norm_sem = globals().get("normalizar_semana")
    norm_rub = globals().get("obtener_eerr")
    paquetes: dict[str, dict] = {}

    for r in regs:
        if not isinstance(r, dict):
            continue
        ins = str(r.get("insumo") or r.get("Insumo") or r.get("INSUMO") or "").strip()
        if not ins:
            continue
        op = str(r.get("centro_costo") or r.get("OP") or "ACP").strip().upper() or "ACP"
        sem_raw = str(r.get("semana_abastece") or r.get("SEM") or "0").strip()
        sem = norm_sem(sem_raw) if callable(norm_sem) else sem_raw
        sem = sem or "0"
        anio = str(r.get("anio") or r.get("AÑO") or anio_def or "2026").strip() or "2026"
        clave = f"{anio}|{op} {sem}"

        cant = float(r.get("cantidad") or r.get("CANT") or 0.0)
        prec = float(r.get("precio") or r.get("PRECIO") or 0.0)
        desc = float(r.get("descuento") or r.get("DESCUENTO") or 0.0)
        tot_raw = r.get("total") if r.get("total") is not None else r.get("TOTAL")
        tot = float(tot_raw) if tot_raw is not None and str(tot_raw).strip() != "" else round((cant * prec) - desc, 2)
        rub = str(r.get("rubro") or r.get("RUBRO") or "Insumos menores").strip() or "Insumos menores"
        eerr = norm_rub(rub) if callable(norm_rub) else ""

        fila = {
            "AÑO": anio,
            "SEM": sem,
            "OP": op,
            "PROVEEDOR": str(r.get("proveedor") or r.get("PROVEEDOR") or "").strip(),
            "RUBRO": rub,
            "Insumo": ins,
            "UM": str(r.get("unidad") or r.get("UM") or "und").strip() or "und",
            "CANT": cant,
            "PRECIO": prec,
            "DESCUENTO": desc,
            "TOTAL": tot,
            "NÚMERO DE FACTURA": str(r.get("numero_factura") or r.get("NÚMERO DE FACTURA") or "").strip(),
            "ESTADO PAGO": str(r.get("estado_pago") or r.get("ESTADO PAGO") or "Pendiente").strip(),
            "MÉTODO PAGO": str(r.get("metodo_pago") or r.get("MÉTODO PAGO") or "").strip(),
            "EERR": eerr,
            "OBSERVACIONES": str(r.get("documentos_respaldo") or r.get("OBSERVACIONES") or "").strip(),
        }

        if clave not in paquetes:
            paquetes[clave] = {
                "clave": f"{op} {sem}",
                "anio": anio,
                "op": op,
                "sem": sem,
                "fecha_cierre": str(r.get("fecha_pedido") or date.today()),
                "filas": [],
            }
        paquetes[clave]["filas"].append(fila)

    return paquetes
