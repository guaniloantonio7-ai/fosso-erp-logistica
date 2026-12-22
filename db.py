import math
import os
import re
import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

INSUMOS_MAESTROS = [
    "Aceite ajonjolí", "Aji limo", "Aji panca amarillo sin picante", "Aji panca rojo sin picante",
    "Ajo", "Albaca", "Anis Hierba", "Apio y poro", "Arveja fresca con cascara", "Beterraga",
    "Camote morado", "Cebolla china", "Cebolla roja", "Chicha de jora x 1lt", "Choclo desgranado",
    "Comino", "Culantro", "Escabeche", "Espinaca", "Hierba buena", "Hierba luisa", "Huacatay",
    "Lechuga repollada", "Chancaca x3", "Limon", "Maiz morado", "Maní tostado", "Manzanilla Hierba",
    "Menta hierba", "Oregano", "Palillo", "Pepinillo", "Perejil", "Pimienta", "Pimiento rojo",
    "Repollo", "Repollo morado", "Rocoto", "Salsa de ostion", "Tomate", "Vainita", "Wantan",
    "Yuca amarilla", "Zanahoria", "Zapallo", "Zapallo loche", "Toronjil hierba", "Carambola",
    "Manzana de agua", "Manzana israel", "Piña", "Platano bellaco de freir", "Papa blanca",
    "Papa huevo indio", "Huevos x 360 und", "Atún x 48 und gratted", "Fideo cabello de angel x 10kg",
    "Fideo tallarin x 10kg", "Gelatina x 5kg", "Leche x 24 und", "Mantequilla barra sello de oro 10kg",
    "Refresco chicha x 12 und", "Durazno en almibar x 820 gr", "Sal x 25 und x 1kg", "Sibarita x 500gr",
    "Te filtrante cj x 100 te canela y clavo", "Galleta Soda x 40und", "Galleta Vainilla x 40und",
    "Aceite Tondero x12und x1lt", "Arrocillo", "Arroz x49kg", "Azucar rubia cartavio x50kg",
    "Ajinomoto", "Alrveja partida amarilla", "Alrveja partida verde", "Avena", "Cafe de cebada",
    "Cancha paccho", "Canela entera", "Cebada tostada rubia", "Chuño", "Clavo de olor",
    "Frejol Castilla", "Frejol pallar bebe", "Frejol panamito", "Garbanzo", "Harina champuu",
    "Kiwicha", "Lenteja bocona", "Lentejita Serrana", "Maca", "Maiz mote", "Papa seca",
    "Semola", "Quinua", "Siete semillas", "Trigo moron partido", "Harina de primera Doña Angelica x 50kg",
    "Gallina entera", "Pechuga de pollo", "Pierna con encuentro de gallina", "Pierna con encuentro de pollo",
    "Carne molida", "Corazón de res", "Mondongo", "Pata de Res", "Res guiso sin hueso",
    "Sancochado de res", "Chicharron de cerdo", "Chuleta x 160 gr", "Pulpa de cerdo", "Brazuelo",
    "Pescado Bonito grande", "Tilapia", "jamonada", "Salchicha", "Bolsa ziploc pequeña 16x14",
    "Cafe kirma", "Cocoa winter x 1 kg", "Ketchup x 4kg", "Mayonesa x 4 kg", "Mostaza x 4 kg",
    "Papel para baño x 4", "Papel Toalla x 4", "Sustancia de Gallina", "Sustancia de Res",
    "Vinagre blanco x 5lt ARO", "Vinagre tinto x 5lt ARO", "Detergente neutro", "Lejia",
    "Limpiatodo Sapolio x 5 lt", "Bolsa 16x19", "bolsa de basura x 140 lt", "Bolsas Poligrasa",
    "Botella 400ml", "Botella 500ml", "Taper N° 5.dely", "Vita file x 4und",
    "Guantes nitrilo 3.8 L x 100und", "Mascarilla 3 pliegues IPROTEC x 50und",
    "Tocas 10gr x 100und", "Esponja carmelita", "Formato de Requerimiento diario",
    "Pilas AA Duracell", "Plumones indeleble gruesos", "Pan",
]

PROVEEDORES_VERDURAS_MAESTROS = [
    "ARACELY", "BARBOZA", "CELINA", "CHACON", "ERIKA", "JOSE", "LEONELA",
    "LISETH", "MARTINA", "MIRTA", "PAOLA", "RUBEN", "VIKY", "YANINA", "YMER",
]

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX", "MAKRO CIX", "SHUGUR", "YUGOCORP", "QPOLLO", "AGUSTIN",
    "GAS NORTE", "KALIDAD", "PESCADO MOCUPE", "RAVINES ARROZ", "MOLINO",
    "WILLIAMS MENESTRAS", "FRIGONOR", "MENESTRAS CIX", "SUPERAVE", "NASARIO",
    "HALEMA TRUX", "HALEMA CIX", "SANTA ISABEL", "INVERSIONES", "REGINA C",
    "VERDURAS", "FLETE", "UCEDA", "BODE", "JOSAB", "SALDAÑA", "OVOFRESH",
    "CRISTIAN HERRERA", "SOLORGAR", "PROLANOR", "YERIKA", "CRAJ",
]

PROVEEDORES_EXCLUIDOS = {"GTH", "GTAH", "OTROS", "CHARLY", "HUEVOS"}

CENTROS_COSTO = [
    "ACP", "ALAYA", "CHEPEN", "DANPER", "FOODBANK", "UNIFRUTTI", "UNT", "LOGISTICA",
]

METODOS_PAGO = [
    "Caja chica", "Caja pilar", "Tarjeta Sra. Milagros", "Tele crédito", "Otros métodos de pago",
]

ESTADOS_PAGO = ["Cancelado", "Pendiente"]

RUBROS_BASE = [
    "Cárnicos aves", "Delivery", "Embutidos y queso", "EPPs y uniformes",
    "Gas", "Gas de cocina", "Gastos logísticos", "Gastos para festividad",
    "Huevos", "Insumos menores", "Kiosco", "Panadería",
    "Plásticos / envases", "Productos de limpieza", "Servicios por terceros",
    "Utensilios de cocina", "Verduras, frutas y tubérculos",
]

RUBROS = list(RUBROS_BASE)


def get_connection():
    db_url = st.secrets.get("DATABASE_URL") or os.getenv("DATABASE_URL")
    if not db_url:
        raise RuntimeError("Falta DATABASE_URL en .streamlit/secrets.toml o variables de entorno.")
    return psycopg2.connect(db_url, cursor_factory=RealDictCursor)


def asegurar_tablas_erp():
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS proveedores_verduras (
                    nombre TEXT PRIMARY KEY
                );
            """)
            for p in PROVEEDORES_VERDURAS_MAESTROS:
                cur.execute(
                    "INSERT INTO proveedores_verduras (nombre) VALUES (%s) ON CONFLICT DO NOTHING;",
                    (p,),
                )
            cur.execute("""
                CREATE TABLE IF NOT EXISTS rubros_personalizados (
                    nombre TEXT PRIMARY KEY
                );
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS memoria_predictiva_insumos (
                    insumo TEXT PRIMARY KEY,
                    ultimo_proveedor TEXT,
                    unidad TEXT,
                    rubro TEXT,
                    ultimo_precio NUMERIC(12,2) DEFAULT 0,
                    precio_anterior NUMERIC(12,2) DEFAULT 0,
                    actualizado_en TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS ordenes_pedido_pendientes_presupuesto (
                    id SERIAL PRIMARY KEY,
                    codigo_orden TEXT,
                    semana_abastece TEXT,
                    centro_costo TEXT,
                    proveedor TEXT,
                    insumo TEXT,
                    unidad TEXT,
                    cantidad NUMERIC(12,3) DEFAULT 0,
                    precio_sugerido NUMERIC(12,2) DEFAULT 0,
                    observaciones TEXT,
                    estado_enlace TEXT DEFAULT 'Pendiente',
                    creado_en TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
            """)
        conn.commit()
    finally:
        conn.close()


def _normalizar_proveedor(nombre: str) -> str:
    txt = str(nombre or "").strip()
    upper = txt.upper()
    if upper == "MAKRO":
        return "MAKRO TRUX"
    if upper == "MAKRI CIX":
        return "MAKRO CIX"
    return txt


def registrar_proveedor_en_sesion(nombre_proveedor: str, es_verdura: bool = False) -> str:
    prov_limpio = _normalizar_proveedor(nombre_proveedor)
    if not prov_limpio or prov_limpio.upper() in PROVEEDORES_EXCLUIDOS:
        return ""
    if es_verdura:
        creados_v = st.session_state.setdefault("proveedores_verduras_sesion", [])
        if prov_limpio not in creados_v and prov_limpio not in PROVEEDORES_VERDURAS_MAESTROS:
            creados_v.append(prov_limpio)
        try:
            asegurar_tablas_erp()
            conn = get_connection()
            with conn.cursor() as cur:
                cur.execute("INSERT INTO proveedores_verduras (nombre) VALUES (%s) ON CONFLICT DO NOTHING;", (prov_limpio,))
            conn.commit()
            conn.close()
        except Exception:
            pass
    else:
        creados = st.session_state.setdefault("proveedores_creados_sesion", [])
        if prov_limpio not in creados and prov_limpio not in PROVEEDORES_MAESTROS:
            creados.append(prov_limpio)
    return prov_limpio


def obtener_proveedores_verduras() -> list[str]:
    bd = []
    try:
        asegurar_tablas_erp()
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute("SELECT nombre FROM proveedores_verduras ORDER BY nombre ASC;")
            bd = [_normalizar_proveedor(r["nombre"]) for r in cur.fetchall() if r.get("nombre")]
        conn.close()
    except Exception:
        bd = []
    sesion = [_normalizar_proveedor(p) for p in st.session_state.get("proveedores_verduras_sesion", [])]
    return list(dict.fromkeys(PROVEEDORES_VERDURAS_MAESTROS + bd + sesion))


def obtener_rubros_actuales() -> list[str]:
    extra = []
    try:
        asegurar_tablas_erp()
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute("SELECT nombre FROM rubros_personalizados ORDER BY nombre ASC;")
            extra = [str(r["nombre"]).strip() for r in cur.fetchall() if r.get("nombre")]
        conn.close()
    except Exception:
        extra = []
    sesion = list(st.session_state.get("rubros_creados_sesion") or [])
    combinados = list(dict.fromkeys(RUBROS_BASE + extra + sesion))
    RUBROS[:] = combinados
    return combinados


def registrar_nuevo_rubro(nombre_rubro: str) -> str:
    limpio = str(nombre_rubro or "").strip()
    if not limpio:
        return ""
    sesion = st.session_state.setdefault("rubros_creados_sesion", [])
    if limpio not in sesion:
        sesion.append(limpio)
    try:
        asegurar_tablas_erp()
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute("INSERT INTO rubros_personalizados (nombre) VALUES (%s) ON CONFLICT DO NOTHING;", (limpio,))
        conn.commit()
        conn.close()
    except Exception:
        pass
    obtener_rubros_actuales()
    return limpio


def normalizar_semana(valor: str) -> str:
    if valor is None:
        return ""
    m = re.search(r"\d+", str(valor).strip())
    return m.group(0) if m else ""


def obtener_eerr(rubro: str) -> str:
    if rubro in {"Gas", "Gas de cocina", "Gastos logísticos"}:
        return "Costo de ventas - CIF"
    return "Costo de ventas - Materia prima"


def _a_float_seguro(val, defecto: float = 0.0) -> float:
    if val is None:
        return defecto
    if isinstance(val, (int, float)):
        num = float(val)
        return defecto if (math.isnan(num) or math.isinf(num)) else num
    txt = str(val).strip().replace("S/", "").replace("s/", "").replace(" ", "")
    if "," in txt and "." in txt:
        txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        num = float(txt)
        return defecto if (math.isnan(num) or math.isinf(num)) else num
    except ValueError:
        return defecto


def actualizar_memoria_predictiva(insumo: str, proveedor: str, unidad: str, rubro: str, precio: float):
    ins_limpio = (insumo or "").strip()
    if not ins_limpio:
        return
    prov_limpio = _normalizar_proveedor(proveedor)
    precio_seg = max(0.0, _a_float_seguro(precio, 0.0))
    rubros_act = obtener_rubros_actuales()
    rub_limpio = rubro if rubro in rubros_act else "Insumos menores"
    try:
        asegurar_tablas_erp()
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute("SELECT ultimo_precio, ultimo_proveedor FROM memoria_predictiva_insumos WHERE insumo = %s;", (ins_limpio,))
            prev = cur.fetchone()
            precio_ant = float(prev["ultimo_precio"] or 0.0) if prev else 0.0
            prov_final = prov_limpio or (prev["ultimo_proveedor"] if prev else "")
            precio_final = precio_seg if precio_seg > 0 else precio_ant
            nuevo_anterior = precio_ant if (precio_seg > 0 and precio_ant > 0 and abs(precio_seg - precio_ant) > 1e-9) else precio_ant
            cur.execute("""
                INSERT INTO memoria_predictiva_insumos (insumo, ultimo_proveedor, unidad, rubro, ultimo_precio, precio_anterior, actualizado_en)
                VALUES (%s, %s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (insumo) DO UPDATE SET
                    ultimo_proveedor = CASE WHEN EXCLUDED.ultimo_proveedor <> '' THEN EXCLUDED.ultimo_proveedor ELSE memoria_predictiva_insumos.ultimo_proveedor END,
                    unidad = CASE WHEN EXCLUDED.unidad <> '' THEN EXCLUDED.unidad ELSE memoria_predictiva_insumos.unidad END,
                    rubro = EXCLUDED.rubro,
                    precio_anterior = CASE
                        WHEN EXCLUDED.ultimo_precio > 0 AND memoria_predictiva_insumos.ultimo_precio > 0 AND EXCLUDED.ultimo_precio <> memoria_predictiva_insumos.ultimo_precio
                        THEN memoria_predictiva_insumos.ultimo_precio
                        ELSE memoria_predictiva_insumos.precio_anterior
                    END,
                    ultimo_precio = CASE WHEN EXCLUDED.ultimo_precio > 0 THEN EXCLUDED.ultimo_precio ELSE memoria_predictiva_insumos.ultimo_precio END,
                    actualizado_en = CURRENT_TIMESTAMP;
            """, (ins_limpio, prov_final, (unidad or "und").strip() or "und", rub_limpio, precio_final, nuevo_anterior))
        conn.commit()
        conn.close()
    except Exception:
        pass


def obtener_memoria_predictiva() -> dict:
    mapa = {}
    try:
        asegurar_tablas_erp()
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM memoria_predictiva_insumos;")
            for r in cur.fetchall():
                mapa[r["insumo"]] = dict(r)
        conn.close()
    except Exception:
        pass
    return mapa


def actualizar_catalogo_insumo(insumo: str, unidad: str, rubro: str, precio: float = 0.0, proveedor: str = ""):
    insumo_limpio = (insumo or "").strip()
    if not insumo_limpio:
        return
    rubros_act = obtener_rubros_actuales()
    rubro_limpio = rubro if rubro in rubros_act else "Insumos menores"
    eerr = obtener_eerr(rubro_limpio)
    precio_seg = max(0.0, _a_float_seguro(precio, 0.0))
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO catalogo_insumos (insumo, unidad, rubro, clasificacion_eerr, ultimo_precio, actualizado_en)
                VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (insumo) DO UPDATE SET
                    unidad = EXCLUDED.unidad,
                    rubro = EXCLUDED.rubro,
                    clasificacion_eerr = EXCLUDED.clasificacion_eerr,
                    ultimo_precio = CASE WHEN EXCLUDED.ultimo_precio > 0 THEN EXCLUDED.ultimo_precio ELSE catalogo_insumos.ultimo_precio END,
                    actualizado_en = CURRENT_TIMESTAMP
            """, (insumo_limpio, (unidad or "und").strip() or "und", rubro_limpio, eerr, precio_seg))
        conn.commit()
    finally:
        conn.close()
    actualizar_memoria_predictiva(insumo_limpio, proveedor, unidad or "und", rubro_limpio, precio_seg)


def cargar_catalogo_masivo(filas: list):
    if not filas:
        return 0
    rubros_act = obtener_rubros_actuales()
    insertados = 0
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            for f in filas:
                insumo = str(f.get("insumo") or "").strip()
                if not insumo:
                    continue
                unidad = str(f.get("unidad") or "und").strip() or "und"
                rubro = str(f.get("rubro") or "Insumos menores").strip()
                if rubro not in rubros_act:
                    rubro = "Insumos menores"
                precio = max(0.0, _a_float_seguro(f.get("precio"), 0.0))
                prov = _normalizar_proveedor(f.get("proveedor") or "")
                eerr = obtener_eerr(rubro)
                cur.execute("""
                    INSERT INTO catalogo_insumos (insumo, unidad, rubro, clasificacion_eerr, ultimo_precio, actualizado_en)
                    VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (insumo) DO UPDATE SET
                        unidad = CASE WHEN EXCLUDED.unidad <> '' THEN EXCLUDED.unidad ELSE catalogo_insumos.unidad END,
                        rubro = EXCLUDED.rubro,
                        clasificacion_eerr = EXCLUDED.clasificacion_eerr,
                        ultimo_precio = CASE WHEN EXCLUDED.ultimo_precio > 0 THEN EXCLUDED.ultimo_precio ELSE catalogo_insumos.ultimo_precio END,
                        actualizado_en = CURRENT_TIMESTAMP
                """, (insumo, unidad, rubro, eerr, precio))
                actualizar_memoria_predictiva(insumo, prov, unidad, rubro, precio)
                insertados += 1
        conn.commit()
    finally:
        conn.close()
    return insertados


def obtener_catalogo():
    try:
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT * FROM catalogo_insumos ORDER BY insumo ASC")
                rows = cur.fetchall()
        finally:
            conn.close()
    except Exception:
        rows = []

    memoria = obtener_memoria_predictiva()
    mapa = {}
    for nom in INSUMOS_MAESTROS:
        mem = memoria.get(nom, {})
        mapa[nom] = {
            "insumo": nom,
            "unidad": mem.get("unidad") or "und",
            "rubro": mem.get("rubro") or "Insumos menores",
            "ultimo_precio": float(mem.get("ultimo_precio") or 0.0),
            "ultimo_proveedor": mem.get("ultimo_proveedor") or "",
        }
    for r in rows:
        d = dict(r)
        mem = memoria.get(r["insumo"], {})
        d["ultimo_proveedor"] = mem.get("ultimo_proveedor") or ""
        if float(d.get("ultimo_precio") or 0.0) <= 0 and float(mem.get("ultimo_precio") or 0.0) > 0:
            d["ultimo_precio"] = float(mem["ultimo_precio"])
        mapa[r["insumo"]] = d
    return list(mapa.values())


def obtener_proveedores_pedidos():
    try:
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT DISTINCT proveedor FROM ordenes_pedido ORDER BY proveedor ASC")
                bd_provs = [_normalizar_proveedor(r["proveedor"]) for r in cur.fetchall() if r["proveedor"]]
        finally:
            conn.close()
    except Exception:
        bd_provs = []

    creados_sesion = [_normalizar_proveedor(p) for p in st.session_state.get("proveedores_creados_sesion", [])]
    filtrados_bd = [
        p for p in (bd_provs + creados_sesion) if p and p.strip().upper() not in PROVEEDORES_EXCLUIDOS
    ]
    return list(dict.fromkeys(PROVEEDORES_MAESTROS + filtrados_bd))


def guardar_orden_pedido(
    proveedor: str,
    tipo_pedido: str,
    centro_costo: str,
    fecha_pedido,
    semana_abastece: str,
    observaciones: str,
    items: list,
    enlazar_presupuesto: bool = True,
):
    sem_limpia = normalizar_semana(semana_abastece) or "0"
    prov_limpio = registrar_proveedor_en_sesion(proveedor) or _normalizar_proveedor(proveedor) or "GENERAL"
    memoria = obtener_memoria_predictiva()
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) AS total FROM ordenes_pedido")
            num = cur.fetchone()["total"] + 1
            codigo = f"OP-{fecha_pedido.year}-{num:04d}"

            cur.execute("""
                INSERT INTO ordenes_pedido (codigo_orden, proveedor, tipo_pedido, centro_costo, fecha_pedido, semana_abastece, observaciones)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                RETURNING id
            """, (
                codigo, prov_limpio, (tipo_pedido or "General").strip(),
                centro_costo, fecha_pedido, sem_limpia, (observaciones or "").strip(),
            ))
            orden_id = cur.fetchone()["id"]

            asegurar_tablas_erp()
            for it in items:
                cant_seg = max(0.0, _a_float_seguro(it.get("cantidad"), 0.0))
                und_seg = (it.get("unidad") or "und").strip() or "und"
                ins_seg = (it.get("insumo") or "").strip()
                obs_item = (it.get("observaciones") or observaciones or "").strip()
                if not ins_seg:
                    continue
                cur.execute("""
                    INSERT INTO ordenes_pedido_detalle (orden_id, insumo, unidad, cantidad)
                    VALUES (%s, %s, %s, %s)
                """, (orden_id, ins_seg, und_seg, cant_seg))

                precio_pred = float((memoria.get(ins_seg) or {}).get("ultimo_precio") or 0.0)
                if enlazar_presupuesto:
                    cur.execute("""
                        INSERT INTO ordenes_pedido_pendientes_presupuesto
                            (codigo_orden, semana_abastece, centro_costo, proveedor, insumo, unidad, cantidad, precio_sugerido, observaciones, estado_enlace)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, 'Pendiente')
                    """, (codigo, sem_limpia, centro_costo, prov_limpio, ins_seg, und_seg, cant_seg, precio_pred, obs_item))

                actualizar_catalogo_insumo(ins_seg, und_seg, tipo_pedido or "Insumos menores", precio_pred, prov_limpio)
        conn.commit()
        return codigo
    finally:
        conn.close()


def consultar_historial_ordenes(semana: str = "Todas", centro_costo: str = "Todos"):
    query = """
        SELECT o.id AS orden_id, o.codigo_orden, o.proveedor, o.centro_costo,
               o.fecha_pedido, o.semana_abastece, o.observaciones,
               d.id AS detalle_id, d.insumo, d.unidad, d.cantidad
        FROM ordenes_pedido o
        LEFT JOIN ordenes_pedido_detalle d ON d.orden_id = o.id
        WHERE 1=1
    """
    params = []
    if semana and semana != "Todas":
        query += " AND REGEXP_REPLACE(COALESCE(o.semana_abastece, ''), '[^0-9]', '', 'g') = %s"
        params.append(normalizar_semana(semana))
    if centro_costo and centro_costo != "Todos":
        query += " AND o.centro_costo = %s"
        params.append(centro_costo)
    query += " ORDER BY o.id DESC, d.id ASC"
    try:
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute(query, params)
            rows = cur.fetchall()
        conn.close()
        return rows
    except Exception:
        return []


def actualizar_historial_orden(orden_id: int, proveedor: str, centro_costo: str, semana: str, observaciones: str, filas_detalle: list):
    sem_limpia = normalizar_semana(semana) or "0"
    prov_limpio = _normalizar_proveedor(proveedor)
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                UPDATE ordenes_pedido
                SET proveedor = %s, centro_costo = %s, semana_abastece = %s, observaciones = %s
                WHERE id = %s
            """, (prov_limpio, centro_costo, sem_limpia, observaciones, int(orden_id)))
            cur.execute("DELETE FROM ordenes_pedido_detalle WHERE orden_id = %s", (int(orden_id),))
            for f in filas_detalle:
                ins = str(f.get("insumo") or "").strip()
                if not ins:
                    continue
                cur.execute("""
                    INSERT INTO ordenes_pedido_detalle (orden_id, insumo, unidad, cantidad)
                    VALUES (%s, %s, %s, %s)
                """, (int(orden_id), ins, str(f.get("unidad") or "und").strip() or "und", max(0.0, _a_float_seguro(f.get("cantidad"), 0.0))))
        conn.commit()
    finally:
        conn.close()


def obtener_pendientes_orden_para_presupuesto(semana: str = "Todas", centro_costo: str = "Todos"):
    try:
        asegurar_tablas_erp()
        query = "SELECT * FROM ordenes_pedido_pendientes_presupuesto WHERE estado_enlace = 'Pendiente'"
        params = []
        if semana and semana != "Todas":
            query += " AND REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s"
            params.append(normalizar_semana(semana))
        if centro_costo and centro_costo != "Todos":
            query += " AND centro_costo = %s"
            params.append(centro_costo)
        query += " ORDER BY id ASC"
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute(query, params)
            rows = cur.fetchall()
        conn.close()
        return rows
    except Exception:
        return []


def marcar_pendientes_presupuesto_completados(ids: list[int]):
    if not ids:
        return
    try:
        conn = get_connection()
        with conn.cursor() as cur:
            cur.execute(
                "UPDATE ordenes_pedido_pendientes_presupuesto SET estado_enlace = 'Completado' WHERE id = ANY(%s)",
                ([int(i) for i in ids],),
            )
        conn.commit()
        conn.close()
    except Exception:
        pass


def _tiene_columna_documentos(cur) -> bool:
    cur.execute("""
        SELECT 1 FROM information_schema.columns
        WHERE table_name = 'presupuestos' AND column_name = 'documentos_respaldo'
    """)
    return cur.fetchone() is not None


def guardar_presupuesto_filas(filas: list):
    rubros_act = obtener_rubros_actuales()
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            soporta_docs = _tiene_columna_documentos(cur)
            for f in filas:
                ins_limpio = str(f.get("insumo") or "").strip()
                if not ins_limpio:
                    continue

                rub_limpio = str(f.get("rubro") or "Insumos menores").strip()
                if rub_limpio not in rubros_act:
                    rub_limpio = "Insumos menores"
                eerr = obtener_eerr(rub_limpio)

                sem_limpia = normalizar_semana(f.get("semana_abastece")) or "0"
                estado_raw = str(f.get("estado_pago") or "Pendiente").strip()
                estado_p = estado_raw if estado_raw in ESTADOS_PAGO else "Pendiente"

                metodo_raw = str(f.get("metodo_pago") or "").strip()
                if estado_p == "Pendiente":
                    metodo_p = ""
                else:
                    metodo_p = metodo_raw if metodo_raw in METODOS_PAGO else (METODOS_PAGO[0] if METODOS_PAGO else "")

                cant = max(0.0, _a_float_seguro(f.get("cantidad"), 0.0))
                prec = max(0.0, _a_float_seguro(f.get("precio"), 0.0))
                desc = max(0.0, _a_float_seguro(f.get("descuento"), 0.0))
                total = round((cant * prec) - desc, 2)

                und_limpia = str(f.get("unidad") or "und").strip() or "und"
                prov_limpio = registrar_proveedor_en_sesion(f.get("proveedor")) or _normalizar_proveedor(f.get("proveedor"))
                fac_limpia = str(f.get("numero_factura") or "").strip()
                cc_limpio = str(f.get("centro_costo") or CENTROS_COSTO[0]).strip()
                if cc_limpio not in CENTROS_COSTO:
                    cc_limpio = CENTROS_COSTO[0]

                docs_txt = str(f.get("documentos_respaldo") or "")
                fecha_ped = f.get("fecha_pedido")
                fecha_pag = f.get("fecha_pago") if estado_p == "Cancelado" else None

                params_base = (
                    sem_limpia, fecha_ped, fecha_pag, estado_p, metodo_p,
                    fac_limpia, cc_limpio, rub_limpio, eerr, prov_limpio,
                    ins_limpio, und_limpia, cant, prec, desc, total,
                    f.get("archivo_factura_url"),
                )

                if soporta_docs:
                    cur.execute("""
                        INSERT INTO presupuestos (
                            semana_abastece, fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                            numero_factura, centro_costo, rubro, clasificacion_eerr,
                            proveedor, insumo, unidad, cantidad, precio, descuento, total,
                            archivo_factura_url, documentos_respaldo
                        )
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, params_base + (docs_txt,))
                else:
                    cur.execute("""
                        INSERT INTO presupuestos (
                            semana_abastece, fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                            numero_factura, centro_costo, rubro, clasificacion_eerr,
                            proveedor, insumo, unidad, cantidad, precio, descuento, total, archivo_factura_url
                        )
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, params_base)

                actualizar_catalogo_insumo(ins_limpio, und_limpia, rub_limpio, prec, prov_limpio)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def actualizar_pago_presupuesto_bd(presupuesto_id: int, nuevo_estado: str, nuevo_metodo: str, fecha_pago_val):
    estado_limpio = nuevo_estado if nuevo_estado in ESTADOS_PAGO else "Pendiente"
    metodo_raw = (nuevo_metodo or "").strip()
    metodo_final = "" if estado_limpio == "Pendiente" else (metodo_raw if metodo_raw in METODOS_PAGO else METODOS_PAGO[0])
    fecha_final = fecha_pago_val if estado_limpio == "Cancelado" else None
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                UPDATE presupuestos
                SET estado_pago = %s, metodo_pago = %s, fecha_pago = %s
                WHERE id = %s
            """, (estado_limpio, metodo_final, fecha_final, int(presupuesto_id)))
        conn.commit()
    finally:
        conn.close()


def consultar_presupuestos(semana=None, proveedor=None, centro_costo=None, metodo_pago=None, estado_pago=None):
    query = "SELECT * FROM presupuestos WHERE 1=1"
    params = []
    if semana and semana != "Todas":
        query += " AND REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s"
        params.append(normalizar_semana(semana))
    if proveedor and proveedor != "Todos":
        prov_norm = _normalizar_proveedor(proveedor)
        if prov_norm == "MAKRO TRUX":
            query += " AND UPPER(TRIM(COALESCE(proveedor, ''))) IN ('MAKRO TRUX', 'MAKRO')"
        elif prov_norm == "MAKRO CIX":
            query += " AND UPPER(TRIM(COALESCE(proveedor, ''))) IN ('MAKRO CIX', 'MAKRI CIX')"
        else:
            query += " AND proveedor = %s"
            params.append(prov_norm)
    if centro_costo and centro_costo != "Todos":
        query += " AND centro_costo = %s"
        params.append(centro_costo)
    if metodo_pago and metodo_pago != "Todos":
        query += " AND metodo_pago = %s"
        params.append(metodo_pago)
    if estado_pago and estado_pago != "Todos":
        query += " AND estado_pago = %s"
        params.append(estado_pago)
    query += " ORDER BY id DESC"

    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute(query, params)
            rows = cur.fetchall()
            for r in rows:
                r["proveedor"] = _normalizar_proveedor(r.get("proveedor"))
            return rows
    finally:
        conn.close()


def obtener_semanas_presupuestos():
    try:
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT DISTINCT semana_abastece FROM presupuestos ORDER BY semana_abastece DESC")
                semanas = []
                for r in cur.fetchall():
                    n = normalizar_semana(r["semana_abastece"])
                    if n and n not in semanas:
                        semanas.append(n)
                return semanas
        finally:
            conn.close()
    except Exception:
        return []


def eliminar_proveedor_bd(proveedor: str, eliminar_registros: bool = False):
    prov_norm = _normalizar_proveedor(proveedor)
    if not prov_norm:
        return
    creados = st.session_state.get("proveedores_creados_sesion", [])
    if prov_norm in creados:
        creados.remove(prov_norm)
    objetivos = ["MAKRO TRUX", "MAKRO"] if prov_norm == "MAKRO TRUX" else (["MAKRO CIX", "MAKRI CIX"] if prov_norm == "MAKRO CIX" else [prov_norm])
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            if eliminar_registros:
                for obj in objetivos:
                    cur.execute("DELETE FROM ordenes_pedido_detalle WHERE orden_id IN (SELECT id FROM ordenes_pedido WHERE proveedor = %s)", (obj,))
                    cur.execute("DELETE FROM ordenes_pedido WHERE proveedor = %s", (obj,))
                    cur.execute("DELETE FROM presupuestos WHERE proveedor = %s", (obj,))
        conn.commit()
    finally:
        conn.close()


def eliminar_presupuesto_por_id(registro_id: int):
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM presupuestos WHERE id = %s", (int(registro_id),))
        conn.commit()
    finally:
        conn.close()


def eliminar_presupuestos_por_semana(semana: str, proveedor: str = "Todos"):
    sem_num = normalizar_semana(semana)
    if not sem_num:
        return
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            if proveedor and proveedor != "Todos":
                prov_norm = _normalizar_proveedor(proveedor)
                cur.execute(
                    "DELETE FROM presupuestos WHERE REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s AND proveedor = %s",
                    (sem_num, prov_norm),
                )
            else:
                cur.execute(
                    "DELETE FROM presupuestos WHERE REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s",
                    (sem_num,),
                )
        conn.commit()
    finally:
        conn.close()
