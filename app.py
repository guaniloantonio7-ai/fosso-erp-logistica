import os
from datetime import date
from exportadores import df_a_excel_bytes, orden_a_imagen_bytes, tabla_a_pdf_bytes
from ia_factura import analizar_factura_con_ia
import pandas as pd
import streamlit as st
from db import (
    CENTROS_COSTO,
    ESTADOS_PAGO,
    METODOS_PAGO,
    RUBROS,
    consultar_presupuestos,
    guardar_orden_pedido,
    guardar_presupuesto_filas,
    obtener_catalogo,
    obtener_eerr,
    obtener_proveedores_pedidos,
    obtener_ultimo_pedido_proveedor,
)

st.set_page_config(page_title="FOSSO - ERP (Logística)", layout="wide")

if "entro_erp" not in st.session_state:
  st.session_state.entro_erp = False
if "items_pedido" not in st.session_state:
  st.session_state.items_pedido = []
if "items_presupuesto" not in st.session_state:
  st.session_state.items_presupuesto = []

LOGO_PATH = "logo_fosso.png"

# ==========================================
# PANTALLA DE INICIO
# ==========================================
if not st.session_state.entro_erp:
  col_izq, col_cen, col_der = st.columns([1, 2, 1])
  with col_cen:
    st.markdown("<br><br>", unsafe_allow_html=True)
    if os.path.exists(LOGO_PATH):
      st.image(LOGO_PATH, use_container_width=True)
    st.markdown(
        "<h1 style='text-align:center;'>FOSSO - ERP (Logística)</h1>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<p style='text-align:center;'>Gestión centralizada de órdenes de"
        " pedido y presupuestos multi-equipo</p>",
        unsafe_allow_html=True,
    )
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("Ingresar al ERP", type="primary", use_container_width=True):
      st.session_state.entro_erp = True
      st.rerun()
  st.stop()

# ==========================================
# NAVEGACIÓN PRINCIPAL
# ==========================================
with st.sidebar:
  if os.path.exists(LOGO_PATH):
    st.image(LOGO_PATH, use_container_width=True)
  st.markdown("### FOSSO - ERP (Logística)")
  modulo = st.radio("Módulos", ["Orden de pedido", "Presupuestos"])
  st.divider()
  if st.button("Volver a portada"):
    st.session_state.entro_erp = False
    st.rerun()

# ==========================================
# MÓDULO 1: ORDEN DE PEDIDO
# ==========================================
if modulo == "Orden de pedido":
  st.title("Orden de pedido")

  proveedores_hist = obtener_proveedores_pedidos()
  catalogo = obtener_catalogo()
  nombres_catalogo = [c["insumo"] for c in catalogo]

  c1, c2, c3, c4, c5 = st.columns(5)
  with c1:
    modo_prov = st.selectbox(
        "Proveedor (modo)", ["Escribir nuevo", "Seleccionar existente"]
    )
    if modo_prov == "Seleccionar existente" and proveedores_hist:
      proveedor = st.selectbox("Proveedor", proveedores_hist)
    else:
      proveedor = st.text_input("Proveedor", placeholder="Nombre del proveedor")

  with c2:
    tipo_pedido = st.selectbox(
        "Tipo de pedido / Rubro", ["General"] + RUBROS + ["Plásticos"]
    )
  with c3:
    centro_costo = st.selectbox("Centro de costo", CENTROS_COSTO)
  with c4:
    fecha_pedido = st.date_input("Fecha de pedido", value=date.today())
  with c5:
    semana_abastece = st.text_input(
        "Semana que abastece", placeholder="Ej. Semana 51"
    )

  observaciones = st.text_input(
      "Observaciones", placeholder="Indicaciones de entrega o despacho"
  )

  # Sugerencia del último pedido por proveedor
  if proveedor:
    ultima_orden, ultimos_detalles = obtener_ultimo_pedido_proveedor(proveedor)
    if ultima_orden and ultimos_detalles:
      st.info(
          f"Último pedido de **{proveedor}**: {ultima_orden['codigo_orden']}"
          f" ({ultima_orden['fecha_pedido']}) — {len(ultimos_detalles)} ítems."
      )
      if st.button("Cargar insumos del pedido anterior para editar cantidades"):
        st.session_state.items_pedido = [
            {
                "insumo": d["insumo"],
                "unidad": d["unidad"],
                "cantidad": float(d["cantidad"]),
            }
            for d in ultimos_detalles
        ]
        st.rerun()

  st.subheader("Agregar insumo")
  col_i, col_u, col_c, col_b = st.columns([3, 1.5, 1.5, 1])
  with col_i:
    sugerencia_sel = st.selectbox(
        "Buscar en historial (opcional)", [""] + nombres_catalogo
    )
    insumo_txt = st.text_input(
        "Insumo",
        value=sugerencia_sel,
        placeholder="Escribe el insumo manualmente",
    )
  with col_u:
    unidad_txt = st.text_input(
        "Unidad de medida", placeholder="Ej. paqt, ciento, kg, und"
    )
  with col_c:
    cantidad_txt = st.text_input("Cantidad", value="1", placeholder="Ej. 1,5 o 2")
  with col_b:
    st.write("")
    st.write("")
    if st.button("Añadir", use_container_width=True):
      try:
        cant_val = float(cantidad_txt.replace(",", ".").strip())
        if insumo_txt.strip() and unidad_txt.strip() and cant_val > 0:
          st.session_state.items_pedido.append({
              "insumo": insumo_txt.strip(),
              "unidad": unidad_txt.strip(),
              "cantidad": cant_val,
          })
          st.rerun()
        else:
          st.warning("Completa insumo, unidad y una cantidad mayor a 0.")
      except ValueError:
        st.error("Cantidad inválida. Usa números como 1, 1.5 o 1,5.")

  if st.session_state.items_pedido:
    df_ped = pd.DataFrame(st.session_state.items_pedido)
    df_ped_vista = df_ped.copy()
    df_ped_vista["cantidad"] = df_ped_vista["cantidad"].apply(
        lambda x: f"{x:g}".replace(".", ",")
    )
    st.dataframe(df_ped_vista, use_container_width=True, hide_index=True)

    col_g, col_l = st.columns([2, 1])
    with col_g:
      if st.button(
          "Guardar orden de pedido", type="primary", use_container_width=True
      ):
        if not proveedor.strip() or not semana_abastece.strip():
          st.error("Ingresa el proveedor y la semana que abastece.")
        else:
          cod = guardar_orden_pedido(
              proveedor=proveedor,
              tipo_pedido=tipo_pedido,
              centro_costo=centro_costo,
              fecha_pedido=fecha_pedido,
              semana_abastece=semana_abastece,
              observaciones=observaciones,
              items=st.session_state.items_pedido,
          )
          st.success(f"Orden de pedido **{cod}** guardada.")

          subtitulo = (
              f"Proveedor: {proveedor} | Centro de costo: {centro_costo} |"
              f" Fecha: {fecha_pedido} | Semana: {semana_abastece}"
          )
          st.download_button(
              "Descargar Excel (.xlsx)",
              data=df_a_excel_bytes(df_ped_vista, "OrdenPedido"),
              file_name=f"{cod}.xlsx",
          )
          st.download_button(
              "Descargar PDF (.pdf)",
              data=tabla_a_pdf_bytes(
                  f"Orden de pedido - {cod}",
                  subtitulo,
                  df_ped_vista,
                  False,
                  LOGO_PATH,
              ),
              file_name=f"{cod}.pdf",
          )
          st.download_button(
              "Descargar Imagen (.png)",
              data=orden_a_imagen_bytes(
                  f"Orden de pedido - {cod}", subtitulo, df_ped_vista
              ),
              file_name=f"{cod}.png",
          )
    with col_l:
      if st.button("Limpiar lista", use_container_width=True):
        st.session_state.items_pedido = []
        st.rerun()

# ==========================================
# MÓDULO 2: PRESUPUESTOS
# ==========================================
elif modulo == "Presupuestos":
  st.title("Presupuestos")

  catalogo = obtener_catalogo()

  st.subheader("1. Datos generales y control de fechas / pago")
  p1, p2, p3, p4 = st.columns(4)
  with p1:
    semana_pres = st.text_input(
        "Semana que abastece", placeholder="Ej. Semana 51"
    )
    fecha_pedido_p = st.date_input(
        "Fecha de pedido", value=date.today(), key="fp_pres"
    )
  with p2:
    estado_pago = st.selectbox("Estado de pago", ESTADOS_PAGO)
    fecha_pago_p = st.date_input("Fecha de pago", value=date.today())
  with p3:
    metodo_pago = st.selectbox("Método de pago", METODOS_PAGO)
    numero_factura = st.text_input(
        "Número de factura", placeholder="Ej. F001-000123"
    )
  with p4:
    centro_costo_p = st.selectbox(
        "Centro de costo", CENTROS_COSTO, key="cc_pres"
    )
    proveedor_p = st.text_input("Proveedor", key="prov_pres")

  st.divider()
  st.subheader("2. Analizar factura con IA (Foto o PDF) y cruzar con historial")
  archivo_subido = st.file_uploader(
      "Sube foto o PDF de la factura", type=["png", "jpg", "jpeg", "pdf"]
  )
  if archivo_subido and st.button(
      "Analizar factura con IA y transcribir ítems"
  ):
    mime = archivo_subido.type or "image/jpeg"
    with st.spinner("Analizando factura y cruzando con insumos históricos..."):
      resultado = analizar_factura_con_ia(
          archivo_subido.getvalue(), mime, catalogo
      )
    if resultado.get("numero_factura") and not numero_factura:
      st.session_state["nf_auto"] = resultado["numero_factura"]
    if resultado.get("proveedor_detectado") and not proveedor_p:
      st.session_state["prov_auto"] = resultado["proveedor_detectado"]

    nuevos = []
    for it in resultado.get("items", []):
      rubro_det = (
          it.get("rubro_sugerido")
          if it.get("rubro_sugerido") in RUBROS
          else "Insumos menores"
      )
      cant = float(it.get("cantidad") or 1)
      prec = float(it.get("precio") or 0)
      desc = float(it.get("descuento") or 0)
      nuevos.append({
          "proveedor": proveedor_p or resultado.get("proveedor_detectado", ""),
          "insumo": it.get("insumo", ""),
          "unidad": it.get("unidad", "und"),
          "cantidad": cant,
          "precio": prec,
          "descuento": desc,
          "rubro": rubro_det,
          "clasificacion_eerr": obtener_eerr(rubro_det),
          "total": round((cant * prec) - desc, 2),
      })
    st.session_state.items_presupuesto.extend(nuevos)
    st.success(
        f"Se transcribieron {len(nuevos)} ítems. Puedes editarlos abajo antes"
        " de guardar."
    )

  st.subheader("3. Agregar / editar ítems del presupuesto")
  r1, r2, r3, r4, r5, r6 = st.columns([2.5, 1.2, 1.2, 1.3, 1.3, 2])
  with r1:
    ins_p = st.text_input("Insumo", key="ins_p_input")
  with r2:
    und_p = st.text_input("Unidad", value="und", key="und_p_input")
  with r3:
    cant_p = st.number_input("Cantidad", min_value=0.0, value=1.0, step=0.5)
  with r4:
    prec_p = st.number_input("Precio", min_value=0.0, value=0.0, step=0.5)
  with r5:
    desc_p = st.number_input("Descuento", min_value=0.0, value=0.0, step=0.5)
  with r6:
    rub_p = st.selectbox("Rubro", RUBROS)
    eerr_p = obtener_eerr(rub_p)
    st.caption(f"Clasificación de EERR: **{eerr_p}**")

  if st.button("Añadir ítem al presupuesto"):
    if ins_p.strip():
      st.session_state.items_presupuesto.append({
          "proveedor": proveedor_p.strip(),
          "insumo": ins_p.strip(),
          "unidad": und_p.strip(),
          "cantidad": float(cant_p),
          "precio": float(prec_p),
          "descuento": float(desc_p),
          "rubro": rub_p,
          "clasificacion_eerr": eerr_p,
          "total": round((float(cant_p) * float(prec_p)) - float(desc_p), 2),
      })
      st.rerun()

  if st.session_state.items_presupuesto:
    df_edit = st.data_editor(
        pd.DataFrame(st.session_state.items_presupuesto),
        num_rows="dynamic",
        use_container_width=True,
    )
    if st.button(
        "Guardar presupuesto en base central",
        type="primary",
        use_container_width=True,
    ):
      filas_a_guardar = []
      for _, row in df_edit.iterrows():
        rub_actual = (
            row["rubro"] if row["rubro"] in RUBROS else "Insumos menores"
        )
        filas_a_guardar.append({
            "semana_abastece": semana_pres.strip() or "Sin semana",
            "fecha_pedido": fecha_pedido_p,
            "fecha_pago": fecha_pago_p if estado_pago == "Cancelado" else None,
            "estado_pago": estado_pago,
            "metodo_pago": metodo_pago,
            "numero_factura": numero_factura.strip(),
            "centro_costo": centro_costo_p,
            "rubro": rub_actual,
            "proveedor": str(row.get("proveedor") or proveedor_p).strip(),
            "insumo": str(row["insumo"]).strip(),
            "unidad": str(row["unidad"]).strip(),
            "cantidad": float(row["cantidad"]),
            "precio": float(row["precio"]),
            "descuento": float(row.get("descuento") or 0),
            "archivo_factura_url": (
                archivo_subido.name if archivo_subido else None
            ),
        })
      guardar_presupuesto_filas(filas_a_guardar)
      st.session_state.items_presupuesto = []
      st.success("Presupuesto guardado y catálogo retroalimentado.")
      st.rerun()

  st.divider()
  st.subheader("4. Consulta y exportación de presupuestos")
  f1, f2, f3, f4 = st.columns(4)
  with f1:
    f_sem = st.text_input("Filtrar por semana", placeholder="Todas")
  with f2:
    f_cc = st.selectbox("Filtrar por centro de costo", ["Todos"] + CENTROS_COSTO)
  with f3:
    f_mp = st.selectbox("Filtrar por método de pago", ["Todos"] + METODOS_PAGO)
  with f4:
    f_ep = st.selectbox("Filtrar por estado de pago", ["Todos"] + ESTADOS_PAGO)

  registros = consultar_presupuestos(
      semana=f_sem.strip() if f_sem.strip() else "Todas",
      centro_costo=f_cc,
      metodo_pago=f_mp,
      estado_pago=f_ep,
  )
  if registros:
    df_reg = pd.DataFrame(registros)
    st.dataframe(df_reg, use_container_width=True, hide_index=True)
    st.download_button(
        "Exportar presupuestos a Excel (.xlsx)",
        data=df_a_excel_bytes(df_reg, "Presupuestos"),
        file_name="presupuestos_fosso.xlsx",
    )
    st.download_button(
        "Exportar presupuestos a PDF (.pdf)",
        data=tabla_a_pdf_bytes(
            "Reporte de presupuestos - FOSSO",
            "Filtro aplicado",
            df_reg[[
                "semana_abastece",
                "proveedor",
                "insumo",
                "unidad",
                "cantidad",
                "precio",
                "descuento",
                "total",
                "estado_pago",
                "metodo_pago",
                "centro_costo",
                "rubro",
                "clasificacion_eerr",
            ]],
            True,
            LOGO_PATH,
        ),
        file_name="presupuestos_fosso.pdf",
    )
  else:
    st.info("No hay presupuestos registrados con ese filtro.")
