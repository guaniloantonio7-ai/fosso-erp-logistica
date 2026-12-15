def cargar_catalogo_masivo(filas: list):
  """Inserta o actualiza múltiples insumos en catalogo_insumos de una sola vez."""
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
        unidad = str(f.get("unidad") or "und").strip()
        rubro = str(f.get("rubro") or "Insumos menores").strip()
        if rubro not in RUBROS:
          rubro = "Insumos menores"
        precio = float(f.get("precio") or 0.0)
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
