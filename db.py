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


def eliminar_orden_pedido_por_id(orden_id: int):
  conn = get_connection()
  try:
    with conn.cursor() as cur:
      cur.execute(
          "DELETE FROM ordenes_pedido_detalle WHERE orden_id = %s",
          (int(orden_id),),
      )
      cur.execute("DELETE FROM ordenes_pedido WHERE id = %s", (int(orden_id),))
    conn.commit()
  finally:
    conn.close()
