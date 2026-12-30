import io
import json
import os
import re
from datetime import date
import pandas as pd
import streamlit as st

import db as db

LOGO_PATH = next((p for p in ["logo_fosso.png", "Logotipo FGSSG con emblema verde y naranja.png"] if os.path.exists(p)), None)
st.set_page_config(page_title="FOSSO ERP - Logística & Finanzas", page_icon=LOGO_PATH or "🟢", layout="wide")

MODULOS = [
    "Orden de pedido",
    "Presupuestos",
    "Cuentas por pagar",
    "Cerrar presupuestos",
    "Control de precios",
]

RUBROS_EXONERADOS_IGV = {"verduras"}

st.session_state.setdefault("entro_erp", False)
st.session_state.setdefault("modulo_activo", "Orden de pedido")
st.session_state.setdefault("nav_modulo_radio", "Orden de pedido")
st.session_state.setdefault("proveedores_extra", [])
st.session_state.setdefault("borrador_orden_items", [])
st.session_state.setdefault("ordenes_en_curso", {})
st.session_state.setdefault("presupuestos_guardados_bd", {})
st.session_state.setdefault("aviso_global", "")


def _es_verdura(rubro: str) -> bool:
    return str(rubro or "").strip().lower() in RUBROS_EXONERADOS_IGV


def _calc_sin_igv(total: float, rubro: str) -> float:
    tot = round(float(total or 0.0), 2)
    return tot if _es_verdura(rubro) else round(tot / 1.18, 2)


def _fmt_soles(val: float) -> str:
    n = round(float(val or 0.0), 2)
    return f"S/ {n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _lista_proveedores() -> list[str]:
    base = list(db.PROVEEDORES_MAESTROS) + list(db.obtener_proveedores_verduras()) + list(st.session_state.proveedores_extra)
    out = []
    for p in base:
        limpio = re.sub(r"\s+", " ", str(p or "").strip().upper())
        if limpio and limpio not in out:
            out.append(limpio)
    return sorted(out)


def _parsear_copia_pega_orden(texto: str) -> list[dict]:
    filas = []
    for linea in str(texto or "").splitlines():
        raw = linea.strip()
        if not raw:
            continue
        partes = [p.strip() for p in re.split(r"\t+|\s{2,}|[|;]", raw) if p.strip()]
        if len(partes) == 1 and "," in raw:
            partes = [p.strip() for p in raw.split(",") if p.strip()]
        if not partes:
            continue
        insumo = partes[0].upper()
        unidad = partes[1].lower() if len(partes) >= 2 else "und"
        cant_txt = partes[2] if len(partes) >= 3 else "1"
        cant_txt = cant_txt.replace(",", ".")
        try:
            cantidad = round(float(re.sub(r"[^0-9.-]", "", cant_txt) or 1), 2)
        except ValueError:
            cantidad = 1.0
        filas.append({"INSUMO": insumo, "UNIDAD": unidad or "und", "CANTIDAD": cantidad, "PROVEEDOR": ""})
    return filas


def _sincronizar_ordenes_y_cuentas(filas_pres: list[dict], anio_def: str = "2026") -> list[dict]:
    grupos: dict[tuple[str, str, str, str], list[dict]] = {}
    for f in filas_pres:
        op = str(f.get("OP") or "ACP").strip().upper()
        sem = db.normalizar_semana(f.get("SEM")) or "0"
        prov = str(f.get("PROVEEDOR") or "SIN PROVEEDOR").strip().upper()
        anio = str(f.get("AÑO") or anio_def).strip()
        grupos.setdefault((anio, op, sem, prov), []).append(f)

    codigos_activos = set()
    filas_actualizadas = []
    ordenes_map = dict(st.session_state.ordenes_en_curso)

    for (anio, op, sem, prov), items in grupos.items():
        clave_grupo = f"{anio}|{op}|{sem}|{prov}"
        cod_orden = None
        for k, v in ordenes_map.items():
            if v.get("clave_grupo") == clave_grupo:
                cod_orden = k
                break
        if not cod_orden:
            cod_orden = db.generar_siguiente_codigo_orden(anio)
            ordenes_map[cod_orden] = {
                "codigo_orden": cod_orden,
                "clave_grupo": clave_grupo,
                "anio": anio,
                "op": op,
                "sem": sem,
                "proveedor": prov,
                "fecha_pedido": str(items[0].get("FECHA_PEDIDO") or date.today()),
            }
        codigos_activos.add(cod_orden)
        db.registrar_orden_pedido_erp(
            codigo_orden=cod_orden,
            anio=anio,
            op=op,
            sem=sem,
            proveedor=prov,
            fecha_pedido=str(items[0].get("FECHA_PEDIDO") or date.today()),
            estado="EN_PRESUPUESTO",
        )
        for it in items:
            copia = dict(it)
            copia["ORDEN"] = cod_orden
            copia["ORDEN_ORIGEN"] = copia.get("ORDEN_ORIGEN") or cod_orden
            filas_actualizadas.append(copia)

    st.session_state.ordenes_en_curso = ordenes_map
    db.limpiar_ordenes_vacias_bd(codigos_activos)
    db.sincronizar_cuentas_desde_filas_bd(filas_actualizadas, anio_def=anio_def)
    return filas_actualizadas


def _evaluar_observaciones_cierre(filas: list[dict], evidencias_count: int) -> list[str]:
    faltantes = []
    if not filas:
        return ["Sin filas"]
    sin_fac = [f for f in filas if not str(f.get("NÚMERO DE FACTURA") or "").strip()]
    sin_prec = [f for f in filas if float(f.get("PRECIO") or 0.0) <= 0]
    sin_tot = [f for f in filas if float(f.get("TOTAL") or 0.0) <= 0]
    if sin_fac:
        faltantes.append(f"Falta factura en {len(sin_fac)} fila(s)")
    if sin_prec:
        faltantes.append(f"Falta precio unitario en {len(sin_prec)} fila(s)")
    if sin_tot:
        faltantes.append(f"Total en 0 en {len(sin_tot)} fila(s)")
    if evidencias_count <= 0:
        faltantes.append("Sin archivos adjuntos")
    return faltantes


# ---------------- PORTADA ----------------
if not st.session_state.entro_erp:
    if LOGO_PATH:
        st.image(LOGO_PATH, width=280)
    st.title("FOSSO ERP — Logística & Finanzas")
    st.caption("Flujo unificado: Orden de pedido → Presupuestos → Cuentas por pagar → Cerrar presupuestos → Control de precios")
    if st.button("Ingresar al ERP", type="primary"):
        st.session_state.entro_erp = True
        st.rerun()
    st.stop()

# ---------------- SIDEBAR ----------------
with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.markdown("### FOSSO ERP")
    st.radio(
        "Módulos",
        MODULOS,
        index=MODULOS.index(st.session_state.modulo_activo),
        key="nav_modulo_radio",
        on_change=lambda: setattr(st.session_state, "modulo_activo", st.session_state.nav_modulo_radio),
    )
    st.divider()
    with st.expander("Agregar proveedor rápido"):
        nuevo_prov = st.text_input("Nombre proveedor", key="txt_nuevo_prov_global")
        if st.button("Guardar proveedor", use_container_width=True):
            limpio = re.sub(r"\s+", " ", nuevo_prov.strip().upper())
            if limpio and limpio not in st.session_state.proveedores_extra:
                st.session_state.proveedores_extra.append(limpio)
                st.success(f"Proveedor {limpio} agregado.")
                st.rerun()

modulo = st.session_state.modulo_activo
proveedores_opts = _lista_proveedores()

st.markdown(
    f"<div style='background:#1B6B3A;color:#fff;padding:10px 16px;border-radius:6px;border-bottom:3px solid #F27D16;margin-bottom:10px;'>"
    f"<strong>FOSSO ERP</strong> | <span>{modulo.upper()}</span></div>",
    unsafe_allow_html=True,
)

# =========================================================
# 1. ORDEN DE PEDIDO
# =========================================================
if modulo == "Orden de pedido":
    c1, c2, c3, c4 = st.columns(4)
    anio_ord = c1.selectbox("Año", ["2026", "2027", "2028"], key="ord_anio")
    op_ord = c2.selectbox("OP / Operación", db.CENTROS_COSTO, key="ord_op")
    sem_ord = db.normalizar_semana(c3.text_input("SEM (solo N°)", value="50", key="ord_sem")) or "0"
    fecha_ord = c4.date_input("Fecha pedido", value=date.today(), key="ord_fecha")

    st.subheader("Copia y pega rápido (se ordena como INSUMO | UNIDAD | CANTIDAD)")
    txt_pega = st.text_area(
        "Pega aquí filas desde Excel o WhatsApp",
        height=110,
        placeholder="Arroz superior\tbolsa\t10\nCamote morado\tkg\t120",
        key="txt_pega_ord",
    )
    if st.button("Ordenar y cargar copia y pega", type="primary"):
        nuevas = _parsear_copia_pega_orden(txt_pega)
        st.session_state.borrador_orden_items.extend(nuevas)
        st.rerun()

    st.subheader("Agregar ítem manual (orden fijo: INSUMO, UNIDAD, CANTIDAD)")
    m1, m2, m3, m4 = st.columns([3, 1.2, 1.2, 1.2])
    ins_m = m1.text_input("INSUMO", key="ord_ins_m")
    und_m = m2.text_input("UNIDAD", value="kg", key="ord_und_m")
    cnt_m = m3.number_input("CANTIDAD", min_value=0.0, value=1.0, step=0.5, key="ord_cnt_m")
    with m4:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("Añadir", use_container_width=True) and ins_m.strip():
            st.session_state.borrador_orden_items.append({
                "INSUMO": ins_m.strip().upper(),
                "UNIDAD": und_m.strip() or "und",
                "CANTIDAD": float(cnt_m),
                "PROVEEDOR": "",
            })
            st.rerun()

    df_ord_base = pd.DataFrame(
        st.session_state.borrador_orden_items,
        columns=["INSUMO", "UNIDAD", "CANTIDAD", "PROVEEDOR"],
    )
    df_ord_edit = st.data_editor(
        df_ord_base,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={
            "PROVEEDOR": st.column_config.SelectboxColumn("PROVEEDOR", options=[""] + proveedores_opts),
        },
        key="editor_orden_secuencial",
    )
    st.session_state.borrador_orden_items = df_ord_edit.to_dict("records")

    st.subheader("Asignar proveedor a bloque o unidad (genera ORD-YYYY-N por proveedor)")
    a1, a2, a3 = st.columns([2, 1.5, 1.5])
    prov_bloque = a1.selectbox("Proveedor para asignar", [""] + proveedores_opts, key="sel_prov_bloque_ord")
    modo_asig = a2.selectbox("Aplicar a", ["Filas sin proveedor", "Todas las filas"], key="modo_asig_ord")
    if a3.button("Asignar proveedor", use_container_width=True) and prov_bloque:
        for row in st.session_state.borrador_orden_items:
            if modo_asig == "Todas las filas" or not str(row.get("PROVEEDOR") or "").strip():
                row["PROVEEDOR"] = prov_bloque
        st.rerun()

    filas_validas = [
        r for r in st.session_state.borrador_orden_items
        if str(r.get("INSUMO") or "").strip()
    ]
    resumen_bloques = {}
    for r in filas_validas:
        p = str(r.get("PROVEEDOR") or "SIN PROVEEDOR").strip().upper()
        resumen_bloques[p] = resumen_bloques.get(p, 0) + 1
    if resumen_bloques:
        st.info("Bloques detectados (cada proveedor generará su propia orden al pasar a Presupuestos): " + ", ".join(f"{k}: {v} ítem(s)" for k, v in resumen_bloques.items()))

    b_col1, b_col2 = st.columns([1.4, 3.6])
    if b_col1.button("Limpiar borrador", use_container_width=True):
        st.session_state.borrador_orden_items = []
        st.rerun()

    if b_col2.button("SIGUIENTE → Enviar a Presupuestos", type="primary", use_container_width=True, disabled=(not filas_validas)):
        filas_pres = []
        for r in filas_validas:
            prov = str(r.get("PROVEEDOR") or "SIN PROVEEDOR").strip().upper()
            ins = str(r.get("INSUMO") or "").strip().upper()
            rub_pred, _, _ = db.predecir_rubro_insumo(ins, prov)
            filas_pres.append({
                "AÑO": anio_ord,
                "OP": op_ord,
                "SEM": sem_ord,
                "FECHA_PEDIDO": str(fecha_ord),
                "ORDEN": "",
                "ORDEN_ORIGEN": "",
                "PROVEEDOR": prov,
                "RUBRO": rub_pred,
                "INSUMO": ins,
                "UNIDAD": str(r.get("UNIDAD") or "und").strip() or "und",
                "CANTIDAD": float(r.get("CANTIDAD") or 0.0),
                "PRECIO": 0.0,
                "DESCUENTO": 0.0,
                "TOTAL": 0.0,
                "COSTO SIN IGV": 0.0,
                "NÚMERO DE FACTURA": "",
                "CANCELADO": False,
                "ESTADO PAGO": "Pendiente",
                "MÉTODO PAGO": "",
                "OBSERVACIONES": "",
            })
        filas_sinc = _sincronizar_ordenes_y_cuentas(filas_pres, anio_def=anio_ord)
        st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
        st.session_state.borrador_orden_items = []
        st.session_state.modulo_activo = "Presupuestos"
        st.session_state.nav_modulo_radio = "Presupuestos"
        st.rerun()

# =========================================================
# 2. PRESUPUESTOS
# =========================================================
elif modulo == "Presupuestos":
    tab_edit, tab_guard = st.tabs(["Editar presupuesto activo", "Presupuestos guardados (OP y SEM)"])
    filas_activas = st.session_state.presupuestos_guardados_bd.get("ACTIVO") or []

    with tab_edit:
        if not filas_activas:
            st.info("No hay presupuesto activo. Crea uno en **Orden de pedido**.")
        else:
            sin_precio_ord = sorted({
                str(f.get("ORDEN") or "")
                for f in filas_activas
                if float(f.get("PRECIO") or 0.0) <= 0
            })
            if sin_precio_ord:
                st.warning(f"Indicador: **{len(sin_precio_ord)}** orden(es) sin precio aún → {', '.join(sin_precio_ord)}")
            else:
                st.success("Todas las órdenes tienen precio unitario asignado.")

            df_p = pd.DataFrame(filas_activas)
            cols_show = [
                "ORDEN", "ORDEN_ORIGEN", "AÑO", "OP", "SEM", "PROVEEDOR", "RUBRO",
                "INSUMO", "UNIDAD", "CANTIDAD", "PRECIO", "DESCUENTO", "TOTAL",
                "COSTO SIN IGV", "NÚMERO DE FACTURA", "CANCELADO", "ESTADO PAGO", "MÉTODO PAGO",
            ]
            for c in cols_show:
                if c not in df_p.columns:
                    df_p[c] = ""

            df_p_edit = st.data_editor(
                df_p[cols_show],
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                column_config={
                    "PROVEEDOR": st.column_config.SelectboxColumn("PROVEEDOR", options=proveedores_opts, required=True),
                    "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=db.RUBROS_OFICIALES, required=True),
                    "CANCELADO": st.column_config.CheckboxColumn("Pago (✓ Cancelado)", default=False),
                    "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + db.METODOS_PAGO_FOSSO),
                },
                key="editor_presupuestos_main",
            )

            filas_recalc = []
            for _, r in df_p_edit.iterrows():
                ins = str(r.get("INSUMO") or "").strip().upper()
                if not ins:
                    continue
                rub = str(r.get("RUBRO") or "Insumos menores").strip()
                cant = round(float(r.get("CANTIDAD") or 0.0), 2)
                prec = round(float(r.get("PRECIO") or 0.0), 2)
                desc = round(float(r.get("DESCUENTO") or 0.0), 2)
                tot = round((cant * prec) - desc, 2)
                cancelado = bool(r.get("CANCELADO", False))
                filas_recalc.append({
                    "ORDEN": str(r.get("ORDEN") or "").strip().upper(),
                    "ORDEN_ORIGEN": str(r.get("ORDEN_ORIGEN") or r.get("ORDEN") or "").strip().upper(),
                    "AÑO": str(r.get("AÑO") or "2026").strip(),
                    "OP": str(r.get("OP") or "ACP").strip().upper(),
                    "SEM": db.normalizar_semana(r.get("SEM")) or "0",
                    "PROVEEDOR": str(r.get("PROVEEDOR") or "SIN PROVEEDOR").strip().upper(),
                    "RUBRO": rub,
                    "INSUMO": ins,
                    "UNIDAD": str(r.get("UNIDAD") or "und").strip() or "und",
                    "CANTIDAD": cant,
                    "PRECIO": prec,
                    "DESCUENTO": desc,
                    "TOTAL": tot,
                    "COSTO SIN IGV": _calc_sin_igv(tot, rub),
                    "NÚMERO DE FACTURA": str(r.get("NÚMERO DE FACTURA") or "").strip().upper(),
                    "CANCELADO": cancelado,
                    "ESTADO PAGO": "🟢 Cancelado" if cancelado else "🔴 Pendiente",
                    "MÉTODO PAGO": str(r.get("MÉTODO PAGO") or "").strip(),
                })

            st.subheader("Adjuntar archivos y facturas múltiples a una orden")
            ordenes_disp = sorted({f["ORDEN"] for f in filas_recalc if f.get("ORDEN")})
            if ordenes_disp:
                ad1, ad2, ad3 = st.columns([1.5, 2.5, 1.5])
                ord_adj = ad1.selectbox("Orden", ordenes_disp, key="sel_ord_adj_pres")
                facs_extra = ad2.text_input("Facturas (separadas por coma)", key="txt_facs_extra_pres")
                arch_adj = ad3.file_uploader("Adjuntar archivo", type=["pdf", "png", "jpg", "jpeg", "xlsx"], key="up_adj_pres")
                if st.button("Guardar facturas / adjunto en orden"):
                    prov_ord = next((f["PROVEEDOR"] for f in filas_recalc if f["ORDEN"] == ord_adj), "")
                    if facs_extra.strip():
                        todas_f = db.sincronizar_factura_bidireccional(ord_adj, prov_ord, facs_extra, origen="PRESUPUESTOS")
                        for f in filas_recalc:
                            if f["ORDEN"] == ord_adj:
                                f["NÚMERO DE FACTURA"] = ", ".join(todas_f)
                    if arch_adj is not None:
                        db.guardar_evidencia_orden_bd(ord_adj, "ADJ_PRES", arch_adj.name, arch_adj.getvalue(), arch_adj.type or "application/octet-stream")
                    st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_recalc
                    st.success(f"Actualizada {ord_adj} y sincronizada con Cuentas por pagar.")
                    st.rerun()

            ac1, ac2, ac3 = st.columns(3)
            if ac1.button("Guardar en Presupuestos guardados (OP y SEM)", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_recalc)
                st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
                for f in filas_sinc:
                    clave_g = f"{f['AÑO']}|{f['OP']}|{f['SEM']}"
                    st.session_state.presupuestos_guardados_bd.setdefault(clave_g, [])
                grupos_g = {}
                for f in filas_sinc:
                    grupos_g.setdefault(f"{f['AÑO']}|{f['OP']}|{f['SEM']}", []).append(f)
                for k_g, g_rows in grupos_g.items():
                    st.session_state.presupuestos_guardados_bd[k_g] = g_rows
                st.success("Guardado permanentemente en sesión/BD (con reasignación de proveedores aplicada).")
                st.rerun()

            if ac2.button("Reasignar proveedores / Sincronizar", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_recalc)
                st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
                st.rerun()

            if ac3.button("CERRAR PRESUPUESTO →", type="primary", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_recalc)
                grupos_c = {}
                for f in filas_sinc:
                    grupos_c.setdefault((f["AÑO"], f["OP"], f["SEM"]), []).append(f)
                for (anio_c, op_c, sem_c), grp in grupos_c.items():
                    clave_c = f"{anio_c}|{op_c} {sem_c}"
                    evs = []
                    for cod_o in sorted({x["ORDEN"] for x in grp if x.get("ORDEN")}):
                        evs.extend(db.listar_evidencias_orden_bd(cod_o))
                    paquete = {
                        "clave": f"{op_c} {sem_c}",
                        "anio": anio_c,
                        "op": op_c,
                        "sem": sem_c,
                        "fecha_cierre": str(date.today()),
                        "evidencias_count": len(evs),
                        "filas": grp,
                    }
                    db.guardar_cerrado_bd(clave_c, paquete)
                st.session_state.modulo_activo = "Cerrar presupuestos"
                st.session_state.nav_modulo_radio = "Cerrar presupuestos"
                st.rerun()

    with tab_guard:
        claves_g = [k for k in st.session_state.presupuestos_guardados_bd.keys() if k != "ACTIVO"]
        if not claves_g:
            st.info("Aún no hay grupos guardados en esta sesión.")
        else:
            sel_g = st.selectbox("Grupo (AÑO|OP|SEM)", sorted(claves_g))
            df_g = pd.DataFrame(st.session_state.presupuestos_guardados_bd[sel_g])
            st.dataframe(df_g, use_container_width=True, hide_index=True)
            if st.button("Eliminar grupo guardado"):
                del st.session_state.presupuestos_guardados_bd[sel_g]
                st.rerun()

# =========================================================
# 3. CUENTAS POR PAGAR
# =========================================================
elif modulo == "Cuentas por pagar":
    cuentas = db.listar_cuentas_por_pagar_bd()
    df_c = pd.DataFrame(cuentas) if cuentas else pd.DataFrame(columns=[
        "id_cuenta", "codigo_orden", "origen", "anio", "op", "sem", "proveedor",
        "fecha_pedido", "fecha_pago", "estado_pago", "metodo_pago", "monto_total", "facturas_texto", "observaciones"
    ])

    f1, f2, f3 = st.columns(3)
    prov_f = f1.selectbox("Proveedor", ["Todos"] + sorted(df_c["proveedor"].dropna().unique().tolist()) if not df_c.empty else ["Todos"])
    est_f = f2.selectbox("Estado", ["Todos", "Pendiente", "Cancelado"])
    op_f = f3.selectbox("OP", ["Todos"] + sorted(df_c["op"].dropna().unique().tolist()) if not df_c.empty else ["Todos"])

    df_view = df_c.copy()
    if not df_view.empty:
        if prov_f != "Todos":
            df_view = df_view[df_view["proveedor"] == prov_f]
        if est_f != "Todos":
            df_view = df_view[df_view["estado_pago"] == est_f]
        if op_f != "Todos":
            df_view = df_view[df_view["op"] == op_f]

    pend_total = float(df_view[df_view["estado_pago"] == "Pendiente"]["monto_total"].sum()) if not df_view.empty else 0.0
    canc_total = float(df_view[df_view["estado_pago"] == "Cancelado"]["monto_total"].sum()) if not df_view.empty else 0.0
    m1, m2, m3 = st.columns(3)
    m1.metric("🔴 Deuda pendiente", _fmt_soles(pend_total))
    m2.metric("🟢 Cancelado", _fmt_soles(canc_total))
    m3.metric("Registros", len(df_view))

    if not df_view.empty:
        df_view["CANCELADO"] = df_view["estado_pago"] == "Cancelado"
        df_view["INDICADOR"] = df_view["estado_pago"].map(lambda s: "🟢 Cancelado" if s == "Cancelado" else "🔴 Pendiente")
        df_c_edit = st.data_editor(
            df_view[[
                "id_cuenta", "codigo_orden", "origen", "op", "sem", "proveedor",
                "fecha_pedido", "fecha_pago", "INDICADOR", "CANCELADO", "metodo_pago", "monto_total", "facturas_texto"
            ]],
            use_container_width=True,
            hide_index=True,
            disabled=["id_cuenta", "codigo_orden", "origen", "op", "sem", "proveedor", "fecha_pedido", "fecha_pago", "INDICADOR", "monto_total"],
            column_config={
                "CANCELADO": st.column_config.CheckboxColumn("Cancelado"),
                "metodo_pago": st.column_config.SelectboxColumn("Método pago", options=[""] + db.METODOS_PAGO_FOSSO),
            },
            key="editor_cxp_main",
        )
        if st.button("Guardar cambios en Cuentas por pagar (sincroniza facturas)", type="primary"):
            for _, r in df_c_edit.iterrows():
                db.actualizar_cuenta_por_pagar_bd(
                    id_cuenta=r["id_cuenta"],
                    cancelado=bool(r["CANCELADO"]),
                    metodo_pago=str(r["metodo_pago"] or ""),
                    facturas_texto=str(r["facturas_texto"] or ""),
                )
            st.success("Cuentas por pagar actualizadas y sincronizadas con Presupuestos.")
            st.rerun()

    st.divider()
    st.subheader("Registrar deuda manual")
    dm1, dm2, dm3, dm4 = st.columns(4)
    dm_op = dm1.selectbox("OP", db.CENTROS_COSTO, key="dm_op")
    dm_sem = db.normalizar_semana(dm2.text_input("SEM", value="50", key="dm_sem")) or "0"
    dm_prov = dm3.selectbox("Proveedor", proveedores_opts, key="dm_prov")
    dm_monto = dm4.number_input("Monto (S/)", min_value=0.0, step=10.0, key="dm_monto")
    dm5, dm6, dm7, dm8 = st.columns(4)
    dm_fecha = dm5.date_input("Fecha pedido", value=date.today(), key="dm_fecha")
    dm_met = dm6.selectbox("Método de pago", db.METODOS_PAGO_FOSSO, key="dm_met")
    dm_fac = dm7.text_input("Factura(s)", key="dm_fac")
    dm_canc = dm8.checkbox("Ya cancelado", key="dm_canc")
    if st.button("Agregar deuda manual"):
        ok = db.registrar_deuda_manual_bd(
            anio=str(dm_fecha.year),
            op=dm_op,
            sem=dm_sem,
            proveedor=dm_prov,
            fecha_pedido=str(dm_fecha),
            monto_total=float(dm_monto),
            metodo_pago=dm_met,
            facturas_texto=dm_fac,
            cancelado=dm_canc,
        )
        if ok:
            st.success("Deuda manual registrada.")
            st.rerun()

# =========================================================
# 4. CERRAR PRESUPUESTOS
# =========================================================
elif modulo == "Cerrar presupuestos":
    cerrados = db.cargar_cerrados_bd()
    if not cerrados:
        st.info("No hay presupuestos cerrados aún.")
    else:
        claves = sorted(cerrados.keys())
        sel_c = st.selectbox("Semana cerrada", claves)
        paq = cerrados[sel_c]
        filas_c = paq.get("filas") or []
        evs_c = []
        for cod_o in sorted({str(x.get("ORDEN") or "") for x in filas_c if x.get("ORDEN")}):
            evs_c.extend(db.listar_evidencias_orden_bd(cod_o))

        faltantes = _evaluar_observaciones_cierre(filas_c, len(evs_c))
        if faltantes:
            st.warning("⚠️ Observaciones pendientes: " + " | ".join(faltantes), icon="⚠️")
        else:
            st.success("✅ Cierre completo (facturas, precios y evidencias verificadas).")

        df_c_view = pd.DataFrame(filas_c)
        if not df_c_view.empty:
            df_c_view["AVISO"] = df_c_view.apply(
                lambda r: "⚠️ Falta factura/precio" if (not str(r.get("NÚMERO DE FACTURA") or "").strip() or float(r.get("PRECIO") or 0.0) <= 0) else "✅ OK",
                axis=1,
            )
            st.dataframe(df_c_view, use_container_width=True, hide_index=True)

        st.subheader("Adjuntar documentos adicionales a una orden de este cierre")
        ords_c = sorted({str(x.get("ORDEN") or "") for x in filas_c if x.get("ORDEN")})
        if ords_c:
            ca1, ca2 = st.columns([2, 3])
            ord_c_sel = ca1.selectbox("Orden", ords_c, key="cierre_ord_adj")
            arch_c = ca2.file_uploader("Subir evidencia", type=["pdf", "png", "jpg", "jpeg", "xlsx"], key="cierre_up_adj")
            if st.button("Anexar documento al cierre") and arch_c is not None:
                db.guardar_evidencia_orden_bd(ord_c_sel, "ANEXO_CIERRE", arch_c.name, arch_c.getvalue(), arch_c.type or "application/octet-stream")
                st.success("Documento anexado.")
                st.rerun()

# =========================================================
# 5. CONTROL DE PRECIOS
# =========================================================
elif modulo == "Control de precios":
    cerrados = db.cargar_cerrados_bd()
    registros = []
    for clave, paq in cerrados.items():
        for f in paq.get("filas") or []:
            prec = float(f.get("PRECIO") or 0.0)
            if prec > 0:
                registros.append({
                    "CLAVE": clave,
                    "SEM": str(f.get("SEM") or paq.get("sem") or ""),
                    "OP": str(f.get("OP") or paq.get("op") or ""),
                    "PROVEEDOR": str(f.get("PROVEEDOR") or ""),
                    "INSUMO": str(f.get("INSUMO") or ""),
                    "PRECIO": prec,
                    "TOTAL": float(f.get("TOTAL") or 0.0),
                })

    if not registros:
        st.info("Cierra al menos una semana con precios unitarios para calcular variación de precios.")
    else:
        df_pr = pd.DataFrame(registros)
        prom_insumo = df_pr.groupby("INSUMO")["PRECIO"].transform("mean")
        df_pr["VAR_VS_PROM_%"] = ((df_pr["PRECIO"] - prom_insumo) / prom_insumo * 100).round(2)
        df_pr["TENDENCIA"] = df_pr["VAR_VS_PROM_%"].apply(lambda v: "🔴 Gastando más" if v > 1 else ("🟢 Ahorrando" if v < -1 else "🟡 Estable"))

        ahorro_sobre = float((df_pr["PRECIO"] - prom_insumo).sum())
        k1, k2, k3 = st.columns(3)
        k1.metric("KPI Variación vs promedio", f"{ahorro_sobre:+.2f} S/", delta="Sobrecosto" if ahorro_sobre > 0 else "Ahorro", delta_color="inverse")
        k2.metric("Ítems con ahorro", int((df_pr["VAR_VS_PROM_%"] < -1).sum()))
        k3.metric("Ítems con sobrecosto", int((df_pr["VAR_VS_PROM_%"] > 1).sum()))

        st.bar_chart(df_pr.set_index("INSUMO")["PRECIO"])
        st.dataframe(df_pr, use_container_width=True, hide_index=True)
