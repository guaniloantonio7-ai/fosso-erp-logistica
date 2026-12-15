import os
import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

PROVEEDORES_MAESTROS = [
    "MAKRO",
    "QPOLLO",
    "AGUSTIN",
    "GAS NORTE",
    "KALIDAD",
    "PESCADO MOCUPE",
    "RAVINES ARROZ",
    "CHARLY",
    "MOLINO",
    "WILLIAMS MENESTRAS",
    "FRIGONOR",
    "MENESTRAS CIX",
    "SUPERAVE",
    "HUEVOS",
    "HALEMA TRUX",
    "HALEMA CIX",
    "OTROS",
    "SANTA ISABEL",
    "INVERSIONES",
    "REGINA C",
    "VERDURAS",
    "FLETE",
    "UCEDA",
    "GTH",
    "BODE",
    "JOSAB",
    "SALDAÑA",
    "OVOFRESH",
]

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
    "Insumos menores",
    "Kiosco",
    "Panadería",
    "Plásticos / envases",
    "Productos de limpieza",
    "Servicios por terceros",
    "Utensilios de cocina",
    "Verduras y frutas",
]


def obtener_eerr(rubro: str) -> str:
  if rubro == "Gas de cocina":
    return "Costo de ventas - CIF"
  return "Costo de ventas - Materia prima"


def get_connection():
  db_url = st.secrets.get("DATABASE_URL") or os.getenv("DATABASE_URL")
  if not db_url:
    raise RuntimeError(
        "Falta DATABASE_URL en .streamlit/secrets.toml o variables de entorno."
    )
  return psycopg2.connect(db_url, cursor_factory=RealDictCursor)


def actualizar_catalogo_insumo(
    insumo: str, unidad: str, rubro: str, precio: float = 0.0
):
  insumo_limpio = (insumo or "").strip()
  if not insumo_limpio:
    return
  eerr = obtener_eerr(rubro)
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
          (insumo_limpio, (unidad or "und").strip(), rubro, eerr, precio),
      )
    conn.commit()
  finally:
    conn.close()


def obtener_catalogo():
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      cur.execute("SELECT * FROM catalogo_insumos ORDER BY insumo ASC")
      return cur.fetchall()
  finally:
    conn.close()


def obtener_proveedores_pedidos():
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      cur.execute(
          "SELECT DISTINCT proveedor FROM ordenes_pedido ORDER BY proveedor ASC"
      )
      bd_provs = [r["proveedor"] for r in cur.fetchall() if r["proveedor"]]
  finally:
    conn.close()
  return list(dict.fromkeys(PROVEEDORES_MAESTROS + bd_provs))


def obtener_ultimo_pedido_proveedor(proveedor: str):
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      cur.execute(
          """
                SELECT id, codigo_orden, fecha_pedido, semana_abastece, tipo_pedido, centro_costo
                FROM ordenes_pedido
                WHERE proveedor = %s
                ORDER BY id DESC LIMIT 1
                """,
          (proveedor,),
      )
      orden = cur.fetchone()
      if not orden:
        return None, []
      cur.execute(
          """
                SELECT insumo, unidad, cantidad
                FROM ordenes_pedido_detalle
                WHERE orden_id = %s
                ORDER BY id ASC
                """,
          (orden["id"],),
      )
      detalles = cur.fetchall()
      return orden, detalles
  finally:
    conn.close()


def guardar_orden_pedido(
    proveedor: str,
    tipo_pedido: str,
    centro_costo: str,
    fecha_pedido,
    semana_abastece: str,
    observaciones: str,
    items: list,
):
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
              proveedor.strip(),
              tipo_pedido.strip(),
              centro_costo,
              fecha_pedido,
              semana_abastece.strip(),
              observaciones.strip(),
          ),
      )
      orden_id = cur.fetchone()["id"]

      for it in items:
        cur.execute(
            """
                    INSERT INTO ordenes_pedido_detalle (orden_id, insumo, unidad, cantidad)
                    VALUES (%s, %s, %s, %s)
                    """,
            (orden_id, it["insumo"].strip(), it["unidad"].strip(), it["cantidad"]),
        )
        actualizar_catalogo_insumo(
            it["insumo"], it["unidad"], tipo_pedido or "Insumos menores", 0.0
        )
    conn.commit()
    return codigo
  finally:
    conn.close()


def guardar_presupuesto_filas(filas: list):
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      for f in filas:
        eerr = obtener_eerr(f["rubro"])
        total = round(
            (float(f["cantidad"]) * float(f["precio"]))
            - float(f["descuento"]),
            2,
        )
        cur.execute(
            """
                    INSERT INTO presupuestos (
                        semana_abastece, fecha_pedido, fecha_pago, estado_pago, metodo_pago,
                        numero_factura, centro_costo, rubro, clasificacion_eerr,
                        proveedor, insumo, unidad, cantidad, precio, descuento, total, archivo_factura_url
                    )
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """,
            (
                f["semana_abastece"],
                f["fecha_pedido"],
                f["fecha_pago"],
                f["estado_pago"],
                f["metodo_pago"],
                f["numero_factura"],
                f["centro_costo"],
                f["rubro"],
                eerr,
                f["proveedor"],
                f["insumo"],
                f["unidad"],
                f["cantidad"],
                f["precio"],
                f["descuento"],
                total,
                f.get("archivo_factura_url"),
            ),
        )
        actualizar_catalogo_insumo(
            f["insumo"], f["unidad"], f["rubro"], f["precio"]
        )
    conn.commit()
  finally:
    conn.close()


def consultar_presupuestos(
    semana=None,
    proveedor=None,
    centro_costo=None,
    metodo_pago=None,
    estado_pago=None,
):
  query = "SELECT * FROM presupuestos WHERE 1=1"
  params = []
  if semana and semana != "Todas":
    query += " AND semana_abastece = %s"
    params.append(semana)
  if proveedor and proveedor != "Todos":
    query += " AND proveedor = %s"
    params.append(proveedor)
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
      return cur.fetchall()
  finally:
    conn.close()


def obtener_semanas_presupuestos():
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      cur.execute(
          "SELECT DISTINCT semana_abastece FROM presupuestos ORDER BY"
          " semana_abastece DESC"
      )
      return [
          r["semana_abastece"] for r in cur.fetchall() if r["semana_abastece"]
      ]
  finally:
    conn.close()


def eliminar_proveedor_bd(proveedor: str, eliminar_registros: bool = False):
  prov = (proveedor or "").strip()
  if not prov:
    return
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      if eliminar_registros:
        cur.execute(
            """
                    DELETE FROM ordenes_pedido_detalle
                    WHERE orden_id IN (SELECT id FROM ordenes_pedido WHERE proveedor = %s)
                    """,
            (prov,),
        )
        cur.execute("DELETE FROM ordenes_pedido WHERE proveedor = %s", (prov,))
        cur.execute("DELETE FROM presupuestos WHERE proveedor = %s", (prov,))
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
  sem = (semana or "").strip()
  if not sem:
    return
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      if proveedor and proveedor != "Todos":
        cur.execute(
            "DELETE FROM presupuestos WHERE semana_abastece = %s AND proveedor ="
            " %s",
            (sem, proveedor),
        )
      else:
        cur.execute(
            "DELETE FROM presupuestos WHERE semana_abastece = %s", (sem,)
        )
    conn.commit()
  finally:
    conn.close()
