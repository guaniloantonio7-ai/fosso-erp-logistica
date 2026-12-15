    st.subheader("3. Ítems del presupuesto (edición rápida)")

    if "pres_insumo_sel" not in st.session_state:
        st.session_state.pres_insumo_sel = ""
    if "pres_unidad_val" not in st.session_state:
        st.session_state.pres_unidad_val = "und"
    if "pres_precio_val" not in st.session_state:
        st.session_state.pres_precio_val = 0.0

    def _on_cambiar_insumo_lista():
        elegido = st.session_state.get("sel_ins_pres_v2", "")
        if elegido:
            st.session_state.pres_insumo_sel = elegido
            info = mapa_cat_pres.get(elegido, {})
            if info.get("unidad"):
                st.session_state.pres_unidad_val = str(info["unidad"])
            if info.get("ultimo_precio") is not None:
                st.session_state.pres_precio_val = float(info.get("ultimo_precio") or 0.0)

    r1, r2, r3, r4, r5, r6 = st.columns([2.5, 1.1, 1.1, 1.2, 1.2, 1.9])
    with r1:
        st.selectbox(
            "Seleccionar insumo de lista",
            [""] + nombres_cat_pres,
            key="sel_ins_pres_v2",
            on_change=_on_cambiar_insumo_lista,
        )
        ins_p = st.text_input(
            "Insumo",
            value=st.session_state.pres_insumo_sel,
            placeholder="Escribe o selecciona insumo",
            key="ins_p_input_v2",
        )
    dato_hist = mapa_cat_pres.get(ins_p.strip(), {})
    with r2:
        und_def = dato_hist.get("unidad") if dato_hist.get("unidad") else st.session_state.pres_unidad_val
        und_p = st.text_input("Unidad", value=str(und_def or "und"), key="und_p_input_v2")
    with r3:
        cant_p = st.number_input("Cantidad", min_value=0.0, value=1.0, step=0.5, key="cant_p_input_v2")
    with r4:
        prec_def = float(dato_hist.get("ultimo_precio") or 0.0) if dato_hist else float(st.session_state.pres_precio_val or 0.0)
        prec_p = st.number_input("Precio", min_value=0.0, value=prec_def, step=0.5, key="prec_p_input_v2")
    with r5:
        desc_p = st.number_input("Descuento", min_value=0.0, value=0.0, step=0.5, key="desc_p_input_v2")
    with r6:
        rub_def = dato_hist.get("rubro") if dato_hist.get("rubro") in RUBROS else "Verduras y frutas"
        rub_p = st.selectbox("Rubro", RUBROS, index=RUBROS.index(rub_def), key="rub_p_input_v2")
        eerr_p = obtener_eerr(rub_p)
        st.caption(f"Clasificación EERR: **{eerr_p}**")

    if st.button("Añadir ítem al presupuesto", type="primary", key="btn_add_pres_v2"):
        nombre_limpio = (ins_p or "").strip()
        if not nombre_limpio:
            st.warning("Selecciona o escribe el nombre del insumo antes de añadir.")
        else:
            total_fila = round((float(cant_p) * float(prec_p)) - float(desc_p), 2)
            st.session_state.items_presupuesto.append({
                "semana_abastece": semana_pres or "0",
                "proveedor": (proveedor_p or "").strip(),
                "numero_factura": (numero_factura or "").strip(),
                "insumo": nombre_limpio,
                "unidad": (und_p or "und").strip(),
                "cantidad": float(cant_p),
                "precio": float(prec_p),
                "descuento": float(desc_p),
                "rubro": rub_p,
                "clasificacion_eerr": eerr_p,
                "total": total_fila,
            })
            st.session_state.pres_insumo_sel = ""
            st.session_state.mensaje_sap = f"Ítem añadido al presupuesto: {nombre_limpio}"
            st.rerun()
