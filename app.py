if modulo == "Orden de pedido":
  proveedores_hist = obtener_proveedores_pedidos()
  catalogo = obtener_catalogo()
  mapa_catalogo = {c["insumo"]: c for c in catalogo}
  nombres_catalogo = list(mapa_catalogo.keys())

  # Fila 1 compacta: Proveedor, Rubro, Fundo/CC, Fecha, Semana
  c1, c2, c3, c4, c5 = st.columns([1.6, 1.3, 1.2, 1.1, 1.1])
  with c1:
    modo_prov = st.selectbox(
        "Modo proveedor",
        ["Seleccionar existente", "Escribir nuevo"],
        label_visibility="collapsed",
    )
    if modo_prov == "Seleccionar existente" and proveedores_hist:
      proveedor = st.selectbox("Proveedor", proveedores_hist)
    else:
      proveedor = st.text_input("Proveedor", placeholder="Nombre proveedor")
  with c2:
    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    tipo_pedido = st.selectbox(
        "Tipo / Rubro", ["General"] + RUBROS + ["Plásticos"]
    )
  with c3:
    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    centro_costo = st.selectbox("Fundo / Centro de costo", CENTROS_COSTO)
  with c4:
    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    fecha_pedido = st.date_input("Fecha pedido", value=date.today())
  with c5:
    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    semana_abastece = st.text_input(
        "Semana que abastece", placeholder="Ej. Semana 51"
    )

  observaciones = st.text_input(
      "Observaciones", placeholder="Indicaciones de entrega o despacho"
  )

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
        st.session_state.mensaje_sap = (
            f"Cargados {len(ultimos_detalles)} ítems de"
            f" {ultima_orden['codigo_orden']}"
        )
        st.rerun()

  # Fila de insumos compacta y alineada en una sola línea
  st.markdown("**Agregar insumo**")
  f_hist, f_ins, f_und, f_cnt, f_btn = st.columns([2.0, 2.5, 1.2, 1.1, 1.0])
  with f_hist:
    sugerencia_sel = st.selectbox("Historial", [""] + nombres_catalogo)
  with f_ins:
    insumo_txt = st.text_input(
        "Insumo", value=sugerencia_sel, placeholder="Escribe o elige insumo"
    )
  unidad_sug = (
      mapa_catalogo[insumo_txt]["unidad"] if insumo_txt in mapa_catalogo else ""
  )
  with f_und:
    unidad_txt = st.text_input(
        "Unidad", value=unidad_sug, placeholder="paqt, kg, und"
    )
  with f_cnt:
    cantidad_txt = st.text_input("Cantidad", value="1", placeholder="1,5 o 2")
  with f_btn:
    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    if st.button("Añadir", type="primary", use_container_width=True):
      try:
        cant_val = float(cantidad_txt.replace(",", ".").strip())
        if insumo_txt.strip() and unidad_txt.strip() and cant_val > 0:
          st.session_state.items_pedido.append({
              "insumo": insumo_txt.strip(),
              "unidad": unidad_txt.strip(),
              "cantidad": cant_val,
          })
          st.session_state.mensaje_sap = f"Añadido: {insumo_txt.strip()}"
          st.rerun()
        else:
          st.warning("Completa insumo, unidad y cantidad > 0.")
      except ValueError:
        st.error("Cantidad inválida. Usa números como 1, 1.5 o 1,5.")

  # Carga masiva de lista de insumos (Excel/CSV o pegar texto)
  with st.expander(
      "Subir lista de insumos masiva (Excel / CSV o pegar lista)"
  ):
    t_mas1, t_mas2 = st.tabs(
        ["Subir Excel (.xlsx) / CSV", "Pegar lista rápida"]
    )
    with t_mas1:
      st.caption(
          "El archivo puede tener columnas `insumo`, `unidad` y opcionalmente"
          " `cantidad` y `rubro`."
      )
      arch_ins = st.file_uploader(
          "Selecciona archivo de insumos",
          type=["xlsx", "xls", "csv"],
          key="up_ins_masivo",
      )
      agregar_a_orden = st.checkbox(
          "También agregarlos a la orden actual", value=True, key="chk_add_ord"
      )
      if arch_ins and st.button(
          "Importar lista al catálogo", type="primary", key="btn_imp_arch"
      ):
        try:
          if arch_ins.name.lower().endswith(".csv"):
            df_up = pd.read_csv(arch_ins)
          else:
            df_up = pd.read_excel(arch_ins)
          df_up.columns = [str(c).strip().lower() for c in df_up.columns]
          col_ins = next(
              (c for c in df_up.columns if "insumo" in c or "producto" in c),
              df_up.columns[0],
          )
          col_und = next(
              (c for c in df_up.columns if "und" in c or "unidad" in c), None
          )
          col_cnt = next(
              (c for c in df_up.columns if "cant" in c), None
          )
          col_rub = next((c for c in df_up.columns if "rubro" in c), None)

          filas_cat = []
          for _, r in df_up.iterrows():
            nom = str(r.get(col_ins) or "").strip()
            if not nom or nom.lower() == "nan":
              continue
            und = (
                str(r.get(col_und) or "und").strip()
                if col_und and pd.notna(r.get(col_und))
                else "und"
            )
            rub = (
                str(r.get(col_rub) or tipo_pedido).strip()
                if col_rub and pd.notna(r.get(col_rub))
                else tipo_pedido
            )
            filas_cat.append({"insumo": nom, "unidad": und, "rubro": rub})
            if agregar_a_orden:
              cnt_raw = (
                  str(r.get(col_cnt)).replace(",", ".").strip()
                  if col_cnt and pd.notna(r.get(col_cnt))
                  else "0"
              )
              try:
                cnt_val = float(cnt_raw)
              except ValueError:
                cnt_val = 0.0
              if cnt_val > 0:
                st.session_state.items_pedido.append(
                    {"insumo": nom, "unidad": und, "cantidad": cnt_val}
                )

          total_cat = cargar_catalogo_masivo(filas_cat)
          st.session_state.mensaje_sap = (
              f"Se cargaron {total_cat} insumos al catálogo"
          )
          st.success(
              f"Se importaron **{total_cat}** insumos al historial/catálogo."
          )
          st.rerun()
        except Exception as e:
          st.error(f"No se pudo leer el archivo: {e}")

    with t_mas2:
      st.caption(
          "Escribe o pega un insumo por línea. Ejemplo: `Arroz costeño | saco |"
          " 5` o solo `Aceite vegetal | galon`"
      )
      texto_lista = st.text_area(
          "Lista de insumos",
          placeholder=(
              "Arroz costeño | saco | 5\nAzúcar rubia | saco | 2\nAceite"
              " vegetal | galon | 4"
          ),
          height=110,
          key="txt_lista_ins",
      )
      if st.button("Cargar lista pegada", type="primary", key="btn_imp_txt"):
        lineas = [
            ln.strip() for ln in (texto_lista or "").splitlines() if ln.strip()
        ]
        filas_cat = []
        agregados_ord = 0
        for ln in lineas:
          partes = [p.strip() for p in ln.split("|")]
          nom = partes[0]
          und = partes[1] if len(partes) > 1 and partes[1] else "und"
          filas_cat.append({"insumo": nom, "unidad": und, "rubro": tipo_pedido})
          if len(partes) > 2 and partes[2]:
            try:
              c_val = float(partes[2].replace(",", ".").strip())
              if c_val > 0:
                st.session_state.items_pedido.append(
                    {"insumo": nom, "unidad": und, "cantidad": c_val}
                )
                agregados_ord += 1
            except ValueError:
              pass
        n_cat = cargar_catalogo_masivo(filas_cat)
        st.session_state.mensaje_sap = (
            f"Cargados {n_cat} insumos al catálogo ({agregados_ord} a la orden)"
        )
        st.success(
            f"Se guardaron **{n_cat}** insumos en el catálogo y se añadieron"
            f" **{agregados_ord}** a la orden."
        )
        st.rerun()

  if st.session_state.items_pedido:
    st.caption(
        "Edición directa en tabla: modifica celdas o agrega/elimina filas antes"
        " de guardar."
    )
    df_edit_ped = st.data_editor(
        pd.DataFrame(st.session_state.items_pedido),
        num_rows="dynamic",
        use_container_width=True,
        key="editor_pedido",
    )
    st.session_state.items_pedido = df_edit_ped.dropna(
        subset=["insumo"]
    ).to_dict("records")

    df_ped_vista = pd.DataFrame(st.session_state.items_pedido)
    if not df_ped_vista.empty:
      df_ped_vista["cantidad"] = df_ped_vista["cantidad"].apply(
          lambda x: f"{float(str(x).replace(',', '.')):g}".replace(".", ",")
      )

    btn_g, btn_l = st.columns([2, 1])
    with btn_g:
      if st.button(
          "Guardar orden de pedido", type="primary", use_container_width=True
      ):
        if (
            not proveedor.strip()
            or not semana_abastece.strip()
            or df_ped_vista.empty
        ):
          st.error("Ingresa proveedor, semana que abastece y al menos un ítem.")
        else:
          items_limpios = [
              {
                  "insumo": str(r["insumo"]).strip(),
                  "unidad": str(r["unidad"]).strip(),
                  "cantidad": float(str(r["cantidad"]).replace(",", ".")),
              }
              for _, r in pd.DataFrame(st.session_state.items_pedido).iterrows()
          ]
          cod = guardar_orden_pedido(
              proveedor=proveedor,
              tipo_pedido=tipo_pedido,
              centro_costo=centro_costo,
              fecha_pedido=fecha_pedido,
              semana_abastece=semana_abastece,
              observaciones=observaciones,
              items=items_limpios,
          )
          st.session_state.mensaje_sap = f"Orden {cod} guardada correctamente"
          st.success(f"Orden de pedido **{cod}** guardada.")
          subtitulo = (
              f"Proveedor: {proveedor} | Fundo / Centro de costo:"
              f" {centro_costo} | Fecha: {fecha_pedido} | Semana:"
              f" {semana_abastece}"
          )
          d1, d2, d3 = st.columns(3)
          with d1:
            st.download_button(
                "Descargar Excel (.xlsx)",
                data=df_a_excel_bytes(df_ped_vista, "OrdenPedido"),
                file_name=f"{cod}.xlsx",
                mime=EXCEL_MIME,
                use_container_width=True,
            )
          with d2:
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
                use_container_width=True,
            )
          with d3:
            st.download_button(
                "Descargar Imagen (.png)",
                data=orden_a_imagen_bytes(
                    f"Orden de pedido - {cod}", subtitulo, df_ped_vista
                ),
                file_name=f"{cod}.png",
                use_container_width=True,
            )
    with btn_l:
      if st.button("Limpiar orden", use_container_width=True):
        st.session_state.items_pedido = []
        st.session_state.mensaje_sap = "Lista de orden limpiada"
        st.rerun()
