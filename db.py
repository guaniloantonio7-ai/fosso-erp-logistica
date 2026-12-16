import math
import os
import re
import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

INSUMOS_MAESTROS = [
    "Aceite ajonjolí",
    "Aji limo",
    "Aji panca amarillo sin picante",
    "Aji panca rojo sin picante",
    "Ajo",
    "Albaca",
    "Anis Hierba",
    "Apio y poro",
    "Arveja fresca con cascara",
    "Beterraga",
    "Camote morado",
    "Cebolla china",
    "Cebolla roja",
    "Chicha de jora x 1lt",
    "Choclo desgranado",
    "Comino",
    "Culantro",
    "Escabeche",
    "Espinaca",
    "Hierba buena",
    "Hierba luisa",
    "Huacatay",
    "Lechuga repollada",
    "Chancaca x3",
    "Limon",
    "Maiz morado",
    "Maní tostado",
    "Manzanilla Hierba",
    "Menta hierba",
    "Oregano",
    "Palillo",
    "Pepinillo",
    "Perejil",
    "Pimienta",
    "Pimiento rojo",
    "Repollo",
    "Repollo morado",
    "Rocoto",
    "Salsa de ostion",
    "Tomate",
    "Vainita",
    "Wantan",
    "Yuca amarilla",
    "Zanahoria",
    "Zapallo",
    "Zapallo loche",
    "Toronjil hierba",
    "Carambola",
    "Manzana de agua",
    "Manzana israel",
    "Piña",
    "Platano bellaco de freir",
    "Papa blanca",
    "Papa huevo indio",
    "Huevos x 360 und",
    "Atún x 48 und gratted",
    "Fideo cabello de angel x 10kg",
    "Fideo tallarin x 10kg",
    "Gelatina x 5kg",
    "Leche x 24 und",
    "Mantequilla barra sello de oro 10kg",
    "Refresco chicha x 12 und",
    "Durazno en almibar x 820 gr",
    "Sal x 25 und x 1kg",
    "Sibarita x 500gr",
    "Te filtrante cj x 100 te canela y clavo",
    "Galleta Soda x 40und",
    "Galleta Vainilla x 40und",
    "Aceite Tondero x12und x1lt",
    "Arrocillo",
    "Arroz x49kg",
    "Azucar rubia cartavio x50kg",
    "Ajinomoto",
    "Alrveja partida amarilla",
    "Alrveja partida verde",
    "Avena",
    "Cafe de cebada",
    "Cancha paccho",
    "Canela entera",
    "Cebada tostada rubia",
    "Chuño",
    "Clavo de olor",
    "Frejol Castilla",
    "Frejol pallar bebe",
    "Frejol panamito",
    "Garbanzo",
    "Harina champuu",
    "Kiwicha",
    "Lenteja bocona",
    "Lentejita Serrana",
    "Maca",
    "Maiz mote",
    "Papa seca",
    "Semola",
    "Quinua",
    "Siete semillas",
    "Trigo moron partido",
    "Harina de primera Doña Angelica x 50kg",
    "Gallina entera",
    "Pechuga de pollo",
    "Pierna con encuentro de gallina",
    "Pierna con encuentro de pollo",
    "Carne molida",
    "Corazón de res",
    "Mondongo",
    "Pata de Res",
    "Res guiso sin hueso",
    "Sancochado de res",
    "Chicharron de cerdo",
    "Chuleta x 160 gr",
    "Pulpa de cerdo",
    "Brazuelo",
    "Pescado Bonito grande",
    "Tilapia",
    "jamonada",
    "Salchicha",
    "Bolsa ziploc pequeña 16x14",
    "Cafe kirma",
    "Cocoa winter x 1 kg",
    "Ketchup x 4kg",
    "Mayonesa x 4 kg",
    "Mostaza x 4 kg",
    "Papel para baño x 4",
    "Papel Toalla x 4",
    "Sustancia de Gallina",
    "Sustancia de Res",
    "Vinagre blanco x 5lt ARO",
    "Vinagre tinto x 5lt ARO",
    "Detergente neutro",
    "Lejia",
    "Limpiatodo Sapolio x 5 lt",
    "Bolsa 16x19",
    "bolsa de basura x 140 lt",
    "Bolsas Poligrasa",
    "Botella 400ml",
    "Botella 500ml",
    "Taper N° 5.dely",
    "Vita file x 4und",
    "Guantes nitrilo 3.8 L x 100und",
    "Mascarilla 3 pliegues IPROTEC x 50und",
    "Tocas 10gr x 100und",
    "Esponja carmelita",
    "Formato de Requerimiento diario",
    "Pilas AA Duracell",
    "Plumones indeleble gruesos",
    "Pan",
]

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "SHUGUR",
    "YUGOCORP",
    "QPOLLO",
    "AGUSTIN",
    "GAS NORTE",
    "KALIDAD",
    "PESCADO MOCUPE",
    "RAVINES ARROZ",
    "MOLINO",
    "WILLIAMS MENESTRAS",
    "FRIGONOR",
    "MENESTRAS CIX",
    "SUPERAVE",
    "NASARIO",
    "HALEMA TRUX",
    "HALEMA CIX",
    "SANTA ISABEL",
    "INVERSIONES",
    "REGINA C",
    "VERDURAS",
    "FLETE",
    "UCEDA",
    "BODE",
    "JOSAB",
    "SALDAÑA",
    "OVOFRESH",
    "CRISTIAN HERRERA",
    "SOLORGAR",
    "PROLANOR",
    "YERIKA",
    "CRAJ",
]

PROVEEDORES_EXCLUIDOS = {"GTH", "GTAH", "OTROS", "CHARLY", "HUEVOS"}

CENTROS_COSTO = [
    "ACP",
    "ALAYA",
    "CHEPEN",
    "DANPER",
    "FOODBANK",
    "UNIFRUTTI",
    "UNT",
    "LOGISTICA",
]

METODOS_PAGO = [
    "Caja chica",
    "Caja pilar",
    "Tarjeta Sra. Milagros",
    "Tele crédito",
    "Otros métodos de pago",
]

ESTADOS_PAGO = ["Cancelado", "Pendiente"]

RUBROS = [
    "Cárnicos aves",
    "Delivery",
    "Embutidos y queso",
    "EPPs y uniformes",
    "Gas de cocina",
    "Gastos para festividad",
    "Huevos",
    "Insumos menores",
    "Kiosco",
    "Panadería",
    "Plásticos / envases",
    "Productos de limpieza",
    "Servicios por terceros",
    "Utensilios de cocina",
    "Verduras, frutas y tubérculos",
]


def _normalizar_proveedor(nombre: str) -> str:
    txt = str(nombre or "").strip()
    upper = txt.upper()
    if upper == "MAKRO":
        return "MAKRO TRUX"
    if upper == "MAKRI CIX":
        return "MAKRO CIX"
    return txt


def registrar_proveedor_en_sesion(nombre_proveedor: str) -> str:
    prov_limpio = _normalizar_proveedor(nombre_proveedor)
    if not prov_limpio or prov_limpio.upper() in PROVEEDORES_EXCLUIDOS:
        return ""
    creados = st.session_state.setdefault("proveedores_creados_sesion", [])
    if prov_limpio not in creados and prov_limpio not in PROVEEDORES_MAESTROS:
        creados.append(prov_limpio)
    return prov_limpio


def normalizar_semana(valor: str) -> str:
    if valor is None:
        return ""
    m = re.search(r"\d+", str(valor).strip())
    return m.group(0) if m else ""


def obtener_eerr(rubro: str) -> str:
    if rubro == "Gas de cocina":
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


def get_connection():
    db_url = st.secrets.get("DATABASE_URL") or os.getenv("DATABASE_URL")
    if not db_url:
        raise RuntimeError("Falta DATABASE_URL en .streamlit/secrets.toml o variables de entorno.")
    return psycopg2.connect(db_url, cursor_factory=RealDictCursor)


def actualizar_catalogo_insumo(insumo: str, unidad: str, rubro: str, precio: float = 0.0):
    insumo_limpio = (insumo or "").strip()
    if not insumo_limpio:
        return
    rubro_limpio = rubro if rubro in RUBROS else "Insumos menores"
    eerr = obtener_eerr(rubro_limpio)
    precio_seg = max(0.0, _a_float_seguro(precio, 0.0))
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO catalogo_insumos (insumo, unidad, rubro, clasificacion_eerr, ultimo_precio, actualizado_en)
                VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (insumo) DO UPDATE SET
                    unidad = EXCLUDED.unidad,
                    rubro = EXCLUDED.rubro,
                    clasificacion_eerr = EXCLUDED.clasificacion_eerr,
                    ultimo_precio = CASE WHEN EXCLUDED.ultimo_precio > 0 THEN EXCLUDED.ultimo_precio ELSE catalogo_insumos.ultimo_precio END,
                    actualizado_en = CURRENT_TIMESTAMP
                """,
                (insumo_limpio, (unidad or "und").strip() or "und", rubro_limpio, eerr, precio_seg),
            )
        conn.commit()
    finally:
        conn.close()


def cargar_catalogo_masivo(filas: list):
    if not filas:
        return 0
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
                if rubro not in RUBROS:
                    rubro = "Insumos menores"
                precio = max(0.0, _a_float_seguro(f.get("precio"), 0.0))
                eerr = obtener_eerr(rubro)
                cur.execute(
                    """
                    INSERT INTO catalogo_insumos (insumo, unidad, rubro, clasificacion_eerr, ultimo_precio, actualizado_en)
                    VALUES (%s, %s, %s, %s, %s, CURRENT_TIMESTAMP)
                    ON CONFLICT (insumo) DO UPDATE SET
                        unidad = CASE WHEN EXCLUDED.unidad <> '' THEN EXCLUDED.unidad ELSE catalogo_insumos.unidad END,
                        rubro = EXCLUDED.rubro,
                        clasificacion_eerr = EXCLUDED.clasificacion_eerr,
                        ultimo_precio = CASE WHEN EXCLUDED.ultimo_precio > 0 THEN EXCLUDED.ultimo_precio ELSE catalogo_insumos.ultimo_precio END,
                        actualizado_en = CURRENT_TIMESTAMP
                    """,
                    (insumo, unidad, rubro, eerr, precio),
                )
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

    mapa = {}
    for nom in INSUMOS_MAESTROS:
        mapa[nom] = {"insumo": nom, "unidad": "und", "rubro": "Insumos menores", "ultimo_precio": 0.0}
    for r in rows:
        mapa[r["insumo"]] = dict(r)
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
):
    sem_limpia = normalizar_semana(semana_abastece) or "0"
    prov_limpio = registrar_proveedor_en_sesion(proveedor) or _normalizar_proveedor(proveedor) or "GENERAL"
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT COUNT(*) AS total FROM ordenes_pedido")
            num = cur.fetchone()["total"] + 1
            codigo = f"OP-{fecha_pedido.year}-{num:04d}"

            cur.execute(
                """
                INSERT INTO ordenes_pedido (codigo_orden, proveedor, tipo_pedido, centro_costo, fecha_pedido, semana_abastece, observaciones)
                VALUES (%s, %s, %s, %s, %s, %s, %s)
                RETURNING id
                """,
                (
                    codigo,
                    prov_limpio,
                    (tipo_pedido or "General").strip(),
                    centro_costo,
                    fecha_pedido,
                    sem_limpia,
                    (observaciones or "").strip(),
                ),
            )
            orden_id = cur.fetchone()["id"]

            for it in items:
                cant_seg = max(0.0, _a_float_seguro(it.get("cantidad"), 0.0))
                und_seg = (it.get("unidad") or "und").strip() or "und"
                ins_seg = (it.get("insumo") or "").strip()
                if not ins_seg:
                    continue
                cur.execute(
                    """
                    INSERT INTO ordenes_pedido_detalle (orden_id, insumo, unidad, cantidad)
                    VALUES (%s, %s, %s, %s)
                    """,
                    (orden_id, ins_seg, und_seg, cant_seg),
                )
                actualizar_catalogo_insumo(ins_seg, und_seg, tipo_pedido or "Insumos menores", 0.0)
        conn.commit()
        return codigo
    finally:
        conn.close()


def _tiene_columna_documentos(cur) -> bool:
    cur.execute(
        """
        SELECT 1
        FROM information_schema.columns
        WHERE table_name = 'presupuestos' AND column_name = 'documentos_respaldo'
        """
    )
    return cur.fetchone() is not None


def guardar_presupuesto_filas(filas: list):
    conn = get_connection()
    try:
        with conn.cursor() as cur:
            soporta_docs = _tiene_columna_documentos(cur)
            for f in filas:
                ins_limpio = str(f.get("insumo") or "").strip()
                if not ins_limpio:
                    continue

                rub_limpio = str(f.get("rubro") or "Insumos menores").strip()
                if rub_limpio not in RUBROS:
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
                    sem_limpia,
                    fecha_ped,
                    fecha_pag,
                    estado_p,
                    metodo_p,
                    fac_limpia,
                    cc_limpio,
                    rub_limpio,
                    eerr,
                    prov_limpio,
                    ins_limpio,
                    und_limpia,
                    cant,
                    prec,
                    desc,
                    total,
                    f.get("archivo_factura_url"),
                )

                try:
                    if soporta_docs:
                        cur.execute(
                            """
                            INSERT INTO presupuestos (
                                semana_abastece, fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                                numero_factura, centro_costo, rubro, clasificacion_eerr,
                                proveedor, insumo, unidad, cantidad, precio, descuento, total,
                                archivo_factura_url, documentos_respaldo
                            )
                            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                            """,
                            params_base + (docs_txt,),
                        )
                    else:
                        cur.execute(
                            """
                            INSERT INTO presupuestos (
                                semana_abastece, fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                                numero_factura, centro_costo, rubro, clasificacion_eerr,
                                proveedor, insumo, unidad, cantidad, precio, descuento, total, archivo_factura_url
                            )
                            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                            """,
                            params_base,
                        )
                except psycopg2.errors.CheckViolation as exc:
                    restriccion = exc.diag.constraint_name or "CHECK"
                    raise RuntimeError(
                        f"Error de validación en base de datos (regla {restriccion}) al guardar '{ins_limpio}' "
                        f"[estado={estado_p}, metodo={metodo_p!r}, cant={cant}, precio={prec}, desc={desc}, total={total}]."
                    ) from exc

                actualizar_catalogo_insumo(ins_limpio, und_limpia, rub_limpio, prec)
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
            cur.execute(
                """
                UPDATE presupuestos
                SET estado_pago = %s,
                    metodo_pago = %s,
                    fecha_pago = %s
                WHERE id = %s
                """,
                (estado_limpio, metodo_final, fecha_final, int(presupuesto_id)),
            )
        conn.commit()
    finally:
        conn.close()


def consultar_presupuestos(semana=None, proveedor=None, centro_costo=None, metodo_pago=None, estado_pago=None):
    query = "SELECT * FROM presupuestos WHERE 1=1"
    params = []
    if semana and semana != "Todas":
        sem_num = normalizar_semana(semana)
        query += " AND REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s"
        params.append(sem_num)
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

    if prov_norm == "MAKRO TRUX":
        objetivos = ["MAKRO TRUX", "MAKRO"]
    elif prov_norm == "MAKRO CIX":
        objetivos = ["MAKRO CIX", "MAKRI CIX"]
    else:
        objetivos = [prov_norm]

    conn = get_connection()
    try:
        with conn.cursor() as cur:
            if eliminar_registros:
                for obj in objetivos:
                    cur.execute(
                        """
                        DELETE FROM ordenes_pedido_detalle
                        WHERE orden_id IN (SELECT id FROM ordenes_pedido WHERE proveedor = %s)
                        """,
                        (obj,),
                    )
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
                if prov_norm == "MAKRO TRUX":
                    cur.execute(
                        """
                        DELETE FROM presupuestos
                        WHERE REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s
                          AND UPPER(TRIM(COALESCE(proveedor, ''))) IN ('MAKRO TRUX', 'MAKRO')
                        """,
                        (sem_num,),
                    )
                elif prov_norm == "MAKRO CIX":
                    cur.execute(
                        """
                        DELETE FROM presupuestos
                        WHERE REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s
                          AND UPPER(TRIM(COALESCE(proveedor, ''))) IN ('MAKRO CIX', 'MAKRI CIX')
                        """,
                        (sem_num,),
                    )
                else:
                    cur.execute(
                        """
                        DELETE FROM presupuestos
                        WHERE REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s
                          AND proveedor = %s
                        """,
                        (sem_num, prov_norm),
                    )
            else:
                cur.execute(
                    """
                    DELETE FROM presupuestos
                    WHERE REGEXP_REPLACE(COALESCE(semana_abastece, ''), '[^0-9]', '', 'g') = %s
                    """,
                    (sem_num,),
                )
        conn.commit()
    finally:
        conn.close()
