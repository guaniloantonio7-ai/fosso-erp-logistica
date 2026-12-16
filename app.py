import io
import os
import zipfile
from datetime import date
import pandas as pd
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st

from db import (
    PROVEEDORES_MAESTROS,
    CENTROS_COSTO,
    METODOS_PAGO,
    ESTADOS_PAGO,
    RUBROS,
    normalizar_semana,
    obtener_eerr,
    obtener_catalogo as _obtener_catalogo_bd,
    cargar_catalogo_masivo,
    obtener_proveedores_pedidos as _obtener_proveedores_bd,
    registrar_proveedor_en_sesion,
    guardar_orden_pedido,
    guardar_presupuesto_filas,
    actualizar_pago_presupuesto_bd,
    consultar_presupuestos as _consultar_presupuestos_bd,
    obtener_semanas_presupuestos as _obtener_semanas_bd,
    eliminar_proveedor_bd,
    eliminar_presupuesto_por_id,
    eliminar_presupuestos_por_semana,
)
from ia_factura import analizar_factura_con_ia
from exportadores import (
    EXCEL_MIME,
    df_a_excel_bytes,
    tabla_a_pdf_bytes,
    orden_a_imagen_bytes,
    presupuesto_a_excel_formato_fosso,
)

TIPOS_RESPALDO = [
    ("orden_compra", "Orden de compra"),
    ("cotizacion", "Cotización"),
    ("voucher", "Voucher"),
    ("comprobante_pago", "Comprobante de pago"),
    ("guia", "Guía"),
    ("detraccion", "Detracción"),
]

EDITOR_PEDIDO_KEY = "editor_pedido_fijo"
EDITOR_PRES_KEY = "editor_presupuesto_fluido"
EDITOR_PANEL_KEY = "editor_panel_fusionado"


def _normalizar_nombre_proveedor(nombre: str) -> str:
    txt = str(nombre or "").strip()
    upper = txt.upper()
    if upper == "MAKRO":
        return "MAKRO TRUX"
    if upper == "MAKRI CIX":
        return "MAKRO CIX"
    return txt


def _lista_proveedores_actualizada(proveedores_bd: list[str]) -> list[str]:
    base = ["MAKRO TRUX", "MAKRO CIX", "SHUGUR", "YUGOCORP"]
    creados_sesion = list(st.session_state.get("proveedores_creados_sesion") or [])
    combinados = base + list(PROVEEDORES_MAESTROS or []) + list(proveedores_bd or []) + creados_sesion
    resultado = []
    for p in combinados:
        p_norm = _normalizar_nombre_proveedor(p)
        if p_norm and p_norm not in resultado:
            resultado.append(p_norm)
    return resultado


def _crear_proveedor_y_limpiar(key_input: str, key_aviso: str):
    nuevo = registrar_proveedor_en_sesion(st.session_state.get(key_input, ""))
    if not nuevo:
        st.session_state[key_aviso] = "Escribe un nombre de proveedor válido."
        return
    st.session_state[key_input] = ""
    st.session_state[key_aviso] = f"Proveedor '{nuevo}' creado y añadido a los desplegables."
    st.session_state.mensaje_sap = f"Proveedor creado: {nuevo}"


def _sanitizar_semana_key(key_name: str):
    actual = st.session_state.get(key_name, "")
    limpio = normalizar_semana(actual)
    if actual != limpio:
        st.session_state[key_name] = limpio


def _parsear_cantidad(valor) -> float:
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    txt = str(valor).strip().replace("S/", "").replace("s/", "").replace(" ", "")
    if not txt or txt.lower() == "nan":
        return 0.0
    if "." in txt and "," in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return float(txt)
    except ValueError:
        return 0.0


def _es_columna_insumo(txt: str) -> bool:
    return txt.strip().lower() in {
        "insumo",
        "insumos",
        "producto",
        "productos",
        "detalle",
        "descripcion",
        "descripción",
    }


def _normalizar_op_valor(op_val: str, defecto: str = "") -> str:
    txt = str(op_val or "").strip().upper()
    if not txt or txt == "NAN":
        return defecto
    if txt in {"UNIF", "UNIFRUTTI"}:
        return "UNIFRUTTI"
    if txt in {"AGROOLMOS", "AGROLMOS"}:
        return "FOODBANK"
    return txt if txt in CENTROS_COSTO else (txt or defecto)


def _normalizar_fila_presupuesto(
    raw: dict,
    def_sem="0",
    def_op="ACP",
    def_prov="",
    def_fac="",
    def_estado="Pendiente",
    def_metodo="",
) -> dict:
    sem = (
        normalizar_semana(raw.get("SEM") or raw.get("semana_abastece") or raw.get("semana"))
        or normalizar_semana(def_sem)
        or "0"
    )
    op = _normalizar_op_valor(raw.get("OP") or raw.get("centro_costo") or raw.get("fundo"), def_op) or CENTROS_COSTO[0]
    prov = registrar_proveedor_en_sesion(raw.get("PROVEEDOR") or raw.get("proveedor") or def_prov) or _normalizar_nombre_proveedor(def_prov)
    fac = str(raw.get("FACTURA") or raw.get("NÚMERO DE FACTURA") or raw.get("numero_factura") or raw.get("factura") or def_fac or "").strip()
    ins = str(raw.get("INSUMO") or raw.get("Insumo") or raw.get("insumo") or "").strip()
    und = str(raw.get("UNIDAD") or raw.get("UM") or raw.get("unidad") or "und").strip() or "und"
    cant = max(0.0, _parsear_cantidad(raw.get("CANTIDAD") if "CANTIDAD" in raw else (raw.get("CANT") if "CANT" in raw else raw.get("cantidad", 1.0))))
    prec = max(0.0, _parsear_cantidad(raw.get("PRECIO") if "PRECIO" in raw else raw.get("precio", 0.0)))
    desc = max(0.0, _parsear_cantidad(raw.get("DESCUENTO") if "DESCUENTO" in raw else raw.get("descuento", 0.0)))
    rub_raw = str(raw.get("RUBRO") or raw.get("rubro") or "Insumos menores").strip()
    rub = rub_raw if rub_raw in RUBROS else "Insumos menores"
    eerr = obtener_eerr(rub)
    est_raw = str(raw.get("ESTADO PAGO") or raw.get("estado_pago") or def_estado or "Pendiente").strip()
    est = est_raw if est_raw in ESTADOS_PAGO else "Pendiente"
    met_raw = str(raw.get("MÉTODO PAGO") or raw.get("metodo_pago") or def_metodo or "").strip()
    met = "" if est == "Pendiente" else (met_raw if met_raw in METODOS_PAGO else METODOS_PAGO[0])

    total = round(cant * prec, 2)

    return {
        "Eliminar": False,
        "SEM": sem,
        "OP": op,
        "PROVEEDOR": prov,
        "FACTURA": fac,
        "INSUMO": ins,
        "UNIDAD": und,
        "CANTIDAD": cant,
        "PRECIO": prec,
        "DESCUENTO": desc,
        "TOTAL": total,
        "RUBRO": rub,
        "EERR": eerr,
        "ESTADO PAGO": est,
        "MÉTODO PAGO": met,
    }


def _parsear_dataframe_presupuesto(
    df_in: pd.DataFrame,
    def_sem="0",
    def_op="ACP",
    def_prov="",
    def_fac="",
    def_estado="Pendiente",
    def_metodo="",
) -> list[dict]:
    if df_in is None or df_in.empty:
        return []
    df_work = df_in.dropna(how="all").copy()
    if df_work.empty:
        return []

    col_map = {}
    for c in df_work.columns:
        cl = str(c).strip().lower().replace("_", " ")
        if cl in {"sem", "semana", "semana abastece", "sem abastece"}:
            col_map[c] = "SEM"
        elif cl in {"op", "centro costo", "centro de costo", "fundo", "fundo / cc", "operacion", "operación"}:
            col_map[c] = "OP"
        elif cl in {"proveedor", "proveedores"}:
            col_map[c] = "PROVEEDOR"
        elif cl in {"factura", "numero de factura", "número de factura", "n factura", "nro factura", "numero factura", "comprobante"}:
            col_map[c] = "FACTURA"
        elif cl in {"insumo", "insumos", "producto", "productos", "descripcion", "descripción", "detalle"}:
            col_map[c] = "INSUMO"
        elif cl in {"unidad", "und", "um", "u.m.", "u.m"}:
            col_map[c] = "UNIDAD"
        elif cl in {"cantidad", "cant", "cant."}:
            col_map[c] = "CANTIDAD"
        elif cl in {"precio", "p. unit", "p.unit", "precio unitario", "v. unit"}:
            col_map[c] = "PRECIO"
        elif cl in {"descuento", "dscto", "desc", "desc."}:
            col_map[c] = "DESCUENTO"
        elif cl in {"rubro", "categoria", "categoría"}:
            col_map[c] = "RUBRO"
        elif cl in {"estado pago", "estado de pago", "estado"}:
            col_map[c] = "ESTADO PAGO"
        elif cl in {"metodo pago", "método pago", "metodo de pago", "método de pago"}:
            col_map[c] = "MÉTODO PAGO"

    filas = []
    if len(col_map) >= 2 and "INSUMO" in col_map.values():
        df_ren = df_work.rename(columns=col_map)
        for _, r in df_ren.iterrows():
            ins_v = str(r.get("INSUMO") or "").strip()
            if not ins_v or ins_v.lower() == "nan":
                continue
            filas.append(
                _normalizar_fila_presupuesto(
                    r.to_dict(),
                    def_sem=def_sem,
                    def_op=def_op,
                    def_prov=def_prov,
                    def_fac=def_fac,
                    def_estado=def_estado,
                    def_metodo=def_metodo,
                )
            )
        return filas

    for _, r in df_work.iterrows():
        vals = [str(x).strip() if pd.notna(x) else "" for x in r.tolist()]
        if not any(vals):
            continue
        if len(vals) >= 6:
            prov_v = vals[0] or def_prov
            sem_v = vals[1] or def_sem
            op_v = vals[2] or def_op
            fac_v = vals[3] or def_fac
            ins_v = vals[4]
            und_v = vals[5] or "und"
            cant_v = vals[6] if len(vals) > 6 and vals[6] else 1
            prec_v = vals[7] if len(vals) > 7 and vals[7] else 0
            desc_v = vals[8] if len(vals) > 8 and vals[8] else 0
        else:
            prov_v = def_prov
            sem_v = def_sem
            op_v = def_op
            fac_v = def_fac
            ins_v = vals[0]
            und_v = vals[1] if len(vals) > 1 and vals[1] else "und"
            cant_v = vals[2] if len(vals) > 2 and vals[2] else 1
            prec_v = vals[3] if len(vals) > 3 and vals[3] else 0
            desc_v = vals[4] if len(vals) > 4 and vals[4] else 0

        if not ins_v or ins_v.lower() == "nan":
            continue
        filas.append(
            _normalizar_fila_presupuesto(
                {
                    "PROVEEDOR": prov_v,
                    "SEM": sem_v,
                    "OP": op_v,
                    "FACTURA": fac_v,
                    "INSUMO": ins_v,
                    "UNIDAD": und_v,
                    "CANTIDAD": cant_v,
                    "PRECIO": prec_v,
                    "DESCUENTO": desc_v,
                },
                def_sem=def_sem,
                def_op=def_op,
                def_prov=def_prov,
                def_fac=def_fac,
                def_estado=def_estado,
                def_metodo=def_metodo,
            )
        )
    return filas


def _parsear_texto_presupuesto(
    texto: str,
    def_sem="0",
    def_op="ACP",
    def_prov="",
    def_fac="",
    def_estado="Pendiente",
    def_metodo="",
) -> list[dict]:
    lineas = [ln.strip("\r") for ln in (texto or "").splitlines() if ln.strip()]
    if not lineas:
        return []
    partes_lineas = []
    for ln in lineas:
        if "\t" in ln:
            partes_lineas.append([p.strip() for p in ln.split("\t")])
        elif "|" in ln:
            partes_lineas.append([p.strip() for p in ln.split("|")])
        elif ";" in ln:
            partes_lineas.append([p.strip() for p in ln.split(";")])
        else:
            partes_lineas.append([ln.strip()])

    max_len = max(len(p) for p in partes_lineas)
    filas_raw = []
    for idx, p in enumerate(partes_lineas):
        p_pad = p + [""] * (max_len - len(p))
        if idx == 0 and any(
            _es_columna_insumo(x) or x.lower() in {"sem", "semana", "op", "proveedor", "factura", "precio", "cantidad"}
            for x in p_pad
        ):
            continue
        filas_raw.append(p_pad)

    if not filas_raw:
        return []
    df_tmp = pd.DataFrame(filas_raw)
    return _parsear_dataframe_presupuesto(
        df_tmp,
        def_sem=def_sem,
        def_op=def_op,
        def_prov=def_prov,
        def_fac=def_fac,
        def_estado=def_estado,
        def_metodo=def_metodo,
    )


def _parsear_filas_pegadas(texto: str, proveedor_por_defecto: str = "") -> list[dict]:
    lineas = [ln.strip("\r") for ln in (texto or "").splitlines() if ln.strip()]
    parsed = []
    prov_def = _normalizar_nombre_proveedor(proveedor_por_defecto)

    for idx_ln, ln in enumerate(lineas):
        if "\t" in ln:
            partes = [p.strip() for p in ln.split("\t")]
        elif "|" in ln:
            partes = [p.strip() for p in ln.split("|")]
        elif ";" in ln:
            partes = [p.strip() for p in ln.split(";")]
        else:
            partes = [ln.strip()]

        if not partes:
            continue

        c0 = partes[0]
        c1 = partes[1] if len(partes) > 1 else ""

        if idx_ln == 0:
            if c0.lower() in {"proveedor", "proveedores"} and _es_columna_insumo(c1):
                continue
            if _es_columna_insumo(c0):
                continue

        tiene_col_proveedor = False
        if len(partes) >= 5:
            tiene_col_proveedor = True
        elif len(partes) >= 2 and c1 and not c1.lower() in {
            "und", "unidad", "kg", "lt", "paqt", "saco", "balde", "caja", "bolsa", "rollo", "m", "gl"
        }:
            c2_num = _parsear_cantidad(partes[2] if len(partes) > 2 else "")
            if c2_num > 0 or len(c1) > 8:
                tiene_col_proveedor = True

        if tiene_col_proveedor:
            prov_fila = registrar_proveedor_en_sesion(c0) or prov_def
            nom = c1
            und = partes[2] if len(partes) > 2 and partes[2] else "und"
            cnt_val = _parsear_cantidad(partes[3] if len(partes) > 3 and partes[3] else 1)
            obs_val = partes[4] if len(partes) > 4 else ""
        else:
            prov_fila = prov_def
            nom = c0
            und = partes[1] if len(partes) > 1 and partes[1] else "und"
            cnt_val = _parsear_cantidad(partes[2] if len(partes) > 2 and partes[2] else 1)
            obs_val = partes[3] if len(partes) > 3 else ""

        if not nom or nom.lower() == "nan":
            continue
        if cnt_val <= 0:
            cnt_val = 1.0

        parsed.append({
            "PROVEEDOR": prov_fila,
            "INSUMO": nom,
            "UNIDAD": und,
            "CANTIDAD": cnt_val,
            "OBSERVACIONES": obs_val,
        })
    return parsed


def _construir_df_fusionado(df_reg: pd.DataFrame) -> pd.DataFrame:
    cols_orden = [
        "ID",
        "SEM",
        "OP",
        "PROVEEDOR",
        "RUBRO",
        "Insumo",
        "UM",
        "CANT",
        "PRECIO",
        "DESCUENTO",
        "TOTAL",
        "NÚMERO DE FACTURA",
        "ESTADO PAGO",
        "MÉTODO PAGO",
        "EERR",
    ]
    if df_reg is None or df_reg.empty:
        return pd.DataFrame(columns=cols_orden)

    out = pd.DataFrame()
    out["ID"] = pd.to_numeric(df_reg["id"], errors="coerce").fillna(0).astype(int) if "id" in df_reg else range(1, len(df_reg) + 1)
    out["SEM"] = df_reg["SEM"].astype(str) if "SEM" in df_reg else df_reg["semana_abastece"].apply(normalizar_semana).astype(str)
    out["OP"] = df_reg["OP"].astype(str) if "OP" in df_reg else df_reg["centro_costo"].apply(lambda x: _normalizar_op_valor(x, "")).astype(str)
    out["PROVEEDOR"] = df_reg["PROVEEDOR"].astype(str) if "PROVEEDOR" in df_reg else df_reg["proveedor"].apply(_normalizar_nombre_proveedor).astype(str)
    out["RUBRO"] = df_reg["rubro"].fillna("Insumos menores").astype(str) if "rubro" in df_reg else "Insumos menores"
    out["Insumo"] = df_reg["insumo"].fillna("").astype(str) if "insumo" in df_reg else ""
    out["UM"] = df_reg["unidad"].fillna("und").astype(str) if "unidad" in df_reg else "und"
    out["CANT"] = pd.to_numeric(df_reg["cantidad"], errors="coerce").fillna(0.0) if "cantidad" in df_reg else 0.0
    out["PRECIO"] = pd.to_numeric(df_reg["precio"], errors="coerce").fillna(0.0) if "precio" in df_reg else 0.0
    out["DESCUENTO"] = pd.to_numeric(df_reg.get("descuento", 0.0), errors="coerce").fillna(0.0)
    out["TOTAL"] = (out["CANT"] * out["PRECIO"]).round(2)
    out["NÚMERO DE FACTURA"] = (
        df_reg["FACTURA"]
        if "FACTURA" in df_reg
        else df_reg.get("numero_factura", pd.Series([""] * len(df_reg)))
    ).fillna("").astype(str)
    out["ESTADO PAGO"] = df_reg.get("estado_pago", pd.Series(["Pendiente"] * len(df_reg))).fillna("Pendiente").astype(str)
    out["MÉTODO PAGO"] = df_reg.get("metodo_pago", pd.Series([""] * len(df_reg))).fillna("").astype(str)
    out["EERR"] = out["RUBRO"].apply(obtener_eerr).astype(str)
    return out[cols_orden]


def _estilizar_vista_previa_fusionada(df_vista: pd.DataFrame):
    def _estilo_celda(val, col_name=""):
        if col_name == "TOTAL":
            return "background-color: #00B0F0; color: #000000; font-weight: 700;"
        if col_name in {"PROVEEDOR", "RUBRO", "Insumo", "NÚMERO DE FACTURA"}:
            return "background-color: #FDECEA; color: #111827; font-weight: 600;"
        if col_name in {"SEM", "OP"}:
            return "background-color: #E6F4EA; color: #14532D; font-weight: 700;"
        if col_name in {"CANT", "PRECIO", "DESCUENTO"}:
            return "background-color: #F8FAFC; color: #111827;"
        return ""

    df_sin_id = df_vista.drop(columns=["ID"], errors="ignore")
    styled = df_sin_id.style.apply(
        lambda col: [_estilo_celda(v, col.name) for v in col],
        axis=0,
    )
    formatos = {}
    for c_num in ["CANT", "PRECIO", "DESCUENTO", "TOTAL"]:
        if c_num in df_sin_id.columns:
            formatos[c_num] = "{:,.2f}"
    if formatos:
        styled = styled.format(formatos)
    return styled


def _exportar_excel_fusionado_con_formulas(
    df_fusionado: pd.DataFrame,
    subtitulo: str,
    logo_path: str | None = None,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Presupuesto_FOSSO"
    ws.views.sheetView[0].showGridLines = True

    fill_coral = PatternFill(start_color="F87166", end_color="F87166", fill_type="solid")
    fill_verde = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    fill_celeste = PatternFill(start_color="00B0F0", end_color="00B0F0", fill_type="solid")
    fill_total_row = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")

    font_tit = Font(name="Calibri", size=17, bold=True, color="111827")
    font_sub = Font(name="Calibri", size=11, bold=False, color="1F2937")
    font_cab = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_dato = Font(name="Calibri", size=10, bold=False, color="111827")
    font_total = Font(name="Calibri", size=10, bold=True, color="000000")

    borde = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8"),
    )

    fila_top = 1
    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width = 135
            img.height = 50
            ws.add_image(img, "A1")
            fila_top = 4
        except Exception:
            fila_top = 1

    cols = [c for c in df_fusionado.columns if c != "ID"]
    ult_col = get_column_letter(len(cols))

    ws.merge_cells(f"A{fila_top}:{ult_col}{fila_top}")
    c_tit = ws.cell(row=fila_top, column=1, value="Reporte de presupuestos - FOSSO")
    c_tit.font = font_tit
    c_tit.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(f"A{fila_top + 1}:{ult_col}{fila_top + 1}")
    c_sub = ws.cell(row=fila_top + 1, column=1, value=subtitulo)
    c_sub.font = font_sub

    fila_cab = fila_top + 3
    ws.row_dimensions[fila_cab].height = 25
    for idx_c, nombre_c in enumerate(cols, start=1):
        cel = ws.cell(row=fila_cab, column=idx_c, value=nombre_c)
        cel.font = font_cab
        cel.border = borde
        cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if nombre_c in {"SEM", "OP", "ESTADO PAGO", "MÉTODO PAGO", "EERR"}:
            cel.fill = fill_verde
        else:
            cel.fill = fill_coral

    col_cant_letra = get_column_letter(cols.index("CANT") + 1)
    col_prec_letra = get_column_letter(cols.index("PRECIO") + 1)

    fila_ini = fila_cab + 1
    fila_cur = fila_ini
    for _, r in df_fusionado.iterrows():
        ws.row_dimensions[fila_cur].height = 21
        for idx_c, nombre_c in enumerate(cols, start=1):
            val = r[nombre_c]
            cel = ws.cell(row=fila_cur, column=idx_c)
            cel.font = font_total if nombre_c == "TOTAL" else font_dato
            cel.border = borde
            if nombre_c == "TOTAL":
                cel.value = f"={col_cant_letra}{fila_cur}*{col_prec_letra}{fila_cur}"
                cel.fill = fill_celeste
                cel.number_format = '"S/" #,##0.00'
                cel.alignment = Alignment(horizontal="right", vertical="center")
            elif nombre_c in {"PRECIO", "DESCUENTO"}:
                cel.value = val
                cel.number_format = '"S/" #,##0.00'
                cel.alignment = Alignment(horizontal="right", vertical="center")
            elif nombre_c == "CANT":
                cel.value = val
                cel.number_format = "#,##0.00"
                cel.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cel.value = val
                cel.alignment = Alignment(
                    horizontal="center" if nombre_c in {"SEM", "OP", "UM", "NÚMERO DE FACTURA"} else "left",
                    vertical="center",
                )
        fila_cur += 1

    fila_fin = max(fila_cur - 1, fila_ini)
    ws.row_dimensions[fila_cur].height = 24
    for idx_c, nombre_c in enumerate(cols, start=1):
        letra = get_column_letter(idx_c)
        cel = ws.cell(row=fila_cur, column=idx_c)
        cel.fill = fill_celeste if nombre_c == "TOTAL" else fill_total_row
        cel.font = font_total
        cel.border = borde
        if idx_c == 1:
            cel.value = "TOTAL FILTRADO"
            cel.alignment = Alignment(horizontal="left", vertical="center")
        elif nombre_c in {"CANT", "PRECIO", "DESCUENTO", "TOTAL"}:
            cel.value = f"=SUBTOTAL(9,{letra}{fila_ini}:{letra}{fila_fin})"
            cel.number_format = '"S/" #,##0.00' if nombre_c != "CANT" else "#,##0.00"
            cel.alignment = Alignment(horizontal="right", vertical="center")

    fila_res_tit = fila_cur + 2
    rubros_unicos = [x for x in df_fusionado["RUBRO"].dropna().unique().tolist() if str(x).strip()]
    col_rubro_letra = get_column_letter(cols.index("RUBRO") + 1)
    col_total_letra = get_column_letter(cols.index("TOTAL") + 1)

    if rubros_unicos:
        ws.cell(row=fila_res_tit, column=1, value="RUBRO").font = font_cab
        ws.cell(row=fila_res_tit, column=1).fill = fill_coral
        ws.cell(row=fila_res_tit, column=2, value="TOTAL POR RUBRO (SUMIFS)").font = font_cab
        ws.cell(row=fila_res_tit, column=2).fill = fill_verde

        r_sum = fila_res_tit + 1
        for rub_v in rubros_unicos:
            c_r = ws.cell(row=r_sum, column=1, value=rub_v)
            c_r.font = font_dato
            c_r.border = borde
            c_s = ws.cell(
                row=r_sum,
                column=2,
                value=f"=SUMIFS({col_total_letra}{fila_ini}:{col_total_letra}{fila_fin},{col_rubro_letra}{fila_ini}:{col_rubro_letra}{fila_fin},A{r_sum})",
            )
            c_s.font = font_total
            c_s.fill = fill_celeste
            c_s.number_format = '"S/" #,##0.00'
            c_s.border = borde
            r_sum += 1

    ws.auto_filter.ref = f"A{fila_cab}:{ult_col}{fila_fin}"
    for idx_c, nombre_c in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(idx_c)].width = max(len(nombre_c) + 5, 16)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def localizar_logo() -> str | None:
    for cand in [
        "logo_fosso.png",
        "Logotipo FGSSG con emblema verde y naranja.png",
        "Logo FCSSG con emblema verde y naranja.png",
    ]:
        if os.path.exists(cand):
            return cand
    for arch in os.listdir("."):
        if arch.lower().endswith((".png", ".jpg", ".jpeg")) and "logo" in arch.lower():
            return arch
    return None


LOGO_PATH = localizar_logo()

st.set_page_config(
    page_title="FOSSO - ERP (Logística)",
    page_icon=LOGO_PATH if LOGO_PATH else "🟢",
    layout="wide",
)


@st.cache_data(ttl=120, show_spinner=False)
def get_catalogo_cached():
    return _obtener_catalogo_bd()


@st.cache_data(ttl=120, show_spinner=False)
def get_proveedores_cached():
    return _obtener_proveedores_bd()


@st.cache_data(ttl=120, show_spinner=False)
def get_semanas_cached():
    semanas_raw = _obtener_semanas_bd()
    limpias = []
    for s in semanas_raw:
        n = normalizar_semana(s)
        if n and n not in limpias:
            limpias.append(n)
    return limpias


@st.cache_data(ttl=60, show_spinner=False)
def get_presupuestos_cached(semana, proveedor, centro_costo, metodo_pago, estado_pago):
    sem_filtro = normalizar_semana(semana) if semana and semana != "Todas" else semana
    return _consultar_presupuestos_bd(
        semana=sem_filtro,
        proveedor=proveedor,
        centro_costo=centro_costo,
        metodo_pago=metodo_pago,
        estado_pago=estado_pago,
    )


def limpiar_caches_bd():
    get_catalogo_cached.clear()
    get_proveedores_cached.clear()
    get_semanas_cached.clear()
    get_presupuestos_cached.clear()


def _construir_resumen_respaldo(docs_dict: dict) -> str:
    partes = []
    for clave, etiqueta in TIPOS_RESPALDO:
        archivos = docs_dict.get(clave) or []
        if archivos:
            nombres = ", ".join(a["nombre"] for a in archivos)
            partes.append(f"{etiqueta}: {nombres}")
    return " | ".join(partes) if partes else "Sin documentos adjuntos"


def _construir_filas_respaldo(
    df_reg: pd.DataFrame,
    respaldos_guardados: list,
    f_sem: str,
    f_cc: str,
    f_prov: str,
) -> list[dict]:
    mapa_respaldo = {}
    for item in respaldos_guardados:
        clave = (
            normalizar_semana(item.get("semana")),
            _normalizar_op_valor(item.get("centro_costo"), ""),
            _normalizar_nombre_proveedor(item.get("proveedor")).upper(),
            str(item.get("numero_factura") or "").strip().upper(),
        )
        mapa_respaldo[clave] = item

    filas_detalle = []
    for _, r in df_reg.iterrows():
        sem_n = normalizar_semana(r.get("SEM") or r.get("semana_abastece"))
        cc_v = _normalizar_op_valor(r.get("OP") or r.get("centro_costo"), "")
        prov_v = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or r.get("proveedor"))
        fac_v = str(r.get("FACTURA") or r.get("numero_factura") or "").strip()
        obs_v = str(r.get("observaciones") or r.get("observacion") or "").strip()

        doc_bd = str(r.get("documentos_respaldo") or "").strip()
        info_ses = mapa_respaldo.get((sem_n, cc_v, prov_v.upper(), fac_v.upper())) or mapa_respaldo.get(
            (sem_n, cc_v, prov_v.upper(), "")
        )

        if info_ses:
            ocs = ", ".join(a["nombre"] for a in info_ses["docs"].get("orden_compra", [])) or "—"
            cots = ", ".join(a["nombre"] for a in info_ses["docs"].get("cotizacion", [])) or "—"
            vouch = ", ".join(a["nombre"] for a in info_ses["docs"].get("voucher", [])) or "—"
            comps = ", ".join(a["nombre"] for a in info_ses["docs"].get("comprobante_pago", [])) or "—"
            guias = ", ".join(a["nombre"] for a in info_ses["docs"].get("guia", [])) or "—"
            dets = ", ".join(a["nombre"] for a in info_ses["docs"].get("detraccion", [])) or "—"
            resumen = info_ses.get("resumen") or doc_bd or "—"
            if not obs_v:
                obs_v = str(info_ses.get("observaciones") or "").strip()
        else:
            ocs = cots = vouch = comps = guias = dets = "—"
            resumen = doc_bd or r.get("archivo_factura_url") or "—"

        cant_v = _parsear_cantidad(r.get("CANTIDAD") if "CANTIDAD" in r else r.get("cantidad", 0))
        prec_v = _parsear_cantidad(r.get("PRECIO") if "PRECIO" in r else r.get("precio", 0))
        desc_v = _parsear_cantidad(r.get("DESCUENTO") if "DESCUENTO" in r else r.get("descuento", 0))
        tot_v = round(cant_v * prec_v, 2)

        filas_detalle.append({
            "SEM": sem_n,
            "OP": cc_v,
            "PROVEEDOR": prov_v,
            "FACTURA": fac_v or "—",
            "INSUMO": r.get("INSUMO") or r.get("insumo"),
            "UNIDAD": r.get("UNIDAD") or r.get("unidad"),
            "CANTIDAD": round(cant_v, 3),
            "PRECIO": round(prec_v, 2),
            "DESCUENTO": round(desc_v, 2),
            "TOTAL": tot_v,
            "ESTADO PAGO": r.get("ESTADO PAGO") or r.get("estado_pago") or "Pendiente",
            "MÉTODO PAGO": r.get("MÉTODO PAGO") or r.get("metodo_pago") or "",
            "RUBRO": r.get("RUBRO") or r.get("rubro") or "",
            "EERR": r.get("EERR") or r.get("clasificacion_eerr") or "",
            "OBSERVACIONES": obs_v or "—",
            "RESPALDO ADJUNTOS": resumen,
            "O.C. / COT. / VOU. / COMP. / GUÍA / DET.": (
                f"OC: {ocs} | Cot: {cots} | Vou: {vouch} | Comp: {comps} | Guía: {guias} | Det: {dets}"
            ),
        })
    return filas_detalle


def _escribir_hoja_estilizada(
    ws,
    titulo: str,
    subtitulo: str,
    filas_dict: list[dict],
    logo_path: str | None = None,
):
    ws.views.sheetView[0].showGridLines = True

    verde_fosso = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    fila_par = PatternFill(start_color="F6FAF7", end_color="F6FAF7", fill_type="solid")
    fila_impar = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fila_total = PatternFill(start_color="E8F3EC", end_color="E8F3EC", fill_type="solid")

    fuente_titulo = Font(name="Calibri", size=18, bold=True, color="111827")
    fuente_sub = Font(name="Calibri", size=11, bold=False, color="1F2937")
    fuente_cab = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fuente_dato = Font(name="Calibri", size=10, bold=False, color="111827")
    fuente_total = Font(name="Calibri", size=10, bold=True, color="14532D")

    borde_suave = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    borde_cab = Border(
        left=Side(style="thin", color="14532D"),
        right=Side(style="thin", color="14532D"),
        top=Side(style="medium", color="14532D"),
        bottom=Side(style="medium", color="14532D"),
    )

    fila_inicio_encabezado = 1
    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width = 140
            img.height = 52
            ws.add_image(img, "A1")
            fila_inicio_encabezado = 4
        except Exception:
            fila_inicio_encabezado = 1

    if not filas_dict:
        ws.cell(row=fila_inicio_encabezado, column=1, value=titulo).font = fuente_titulo
        ws.cell(row=fila_inicio_encabezado + 1, column=1, value=subtitulo).font = fuente_sub
        ws.cell(row=fila_inicio_encabezado + 3, column=1, value="Sin registros para mostrar.").font = fuente_dato
        return

    columnas = list(filas_dict[0].keys())
    num_cols = len(columnas)
    ultima_col_letra = get_column_letter(num_cols)

    ws.merge_cells(f"A{fila_inicio_encabezado}:{ultima_col_letra}{fila_inicio_encabezado}")
    c_tit = ws.cell(row=fila_inicio_encabezado, column=1, value=titulo)
    c_tit.font = fuente_titulo
    c_tit.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[fila_inicio_encabezado].height = 28

    fila_sub = fila_inicio_encabezado + 1
    ws.merge_cells(f"A{fila_sub}:{ultima_col_letra}{fila_sub}")
    c_sub = ws.cell(row=fila_sub, column=1, value=subtitulo)
    c_sub.font = fuente_sub
    c_sub.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[fila_sub].height = 20

    fila_cab = fila_sub + 2
    ws.row_dimensions[fila_cab].height = 26
    for idx_col, col_name in enumerate(columnas, start=1):
        cell = ws.cell(row=fila_cab, column=idx_col, value=col_name)
        cell.fill = verde_fosso
        cell.font = fuente_cab
        cell.border = borde_cab
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    cols_num_3 = {"CANTIDAD"}
    cols_num_2 = {"PRECIO", "DESCUENTO", "TOTAL"}
    cols_centradas = {"SEM", "OP", "UNIDAD", "ESTADO PAGO", "FACTURA"}

    fila_actual = fila_cab + 1
    for idx_fila, fila in enumerate(filas_dict):
        fill_row = fila_par if idx_fila % 2 == 1 else fila_impar
        ws.row_dimensions[fila_actual].height = 22
        for idx_col, col_name in enumerate(columnas, start=1):
            val = fila.get(col_name)
            cell = ws.cell(row=fila_actual, column=idx_col, value=val)
            cell.fill = fill_row
            cell.font = fuente_dato
            cell.border = borde_suave

            if col_name in cols_num_3:
                cell.number_format = "#,##0.000"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in cols_num_2:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name in cols_centradas:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        fila_actual += 1

    if "TOTAL" in columnas:
        ws.row_dimensions[fila_actual].height = 24
        for idx_col, col_name in enumerate(columnas, start=1):
            cell = ws.cell(row=fila_actual, column=idx_col)
            cell.fill = fila_total
            cell.font = fuente_total
            cell.border = borde_cab
            if idx_col == 1:
                cell.value = "TOTAL"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name in {"CANTIDAD", "PRECIO", "DESCUENTO", "TOTAL"}:
                letra_col = get_column_letter(idx_col)
                primera_fila_datos = fila_cab + 1
                ultima_fila_datos = fila_actual - 1
                cell.value = f"=SUM({letra_col}{primera_fila_datos}:{letra_col}{ultima_fila_datos})"
                cell.number_format = "#,##0.000" if col_name == "CANTIDAD" else "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    for idx_col, col_name in enumerate(columnas, start=1):
        letra_col = get_column_letter(idx_col)
        max_len = len(str(col_name))
        for fila in filas_dict:
            v_str = str(fila.get(col_name) or "")
            if len(v_str) > max_len:
                max_len = len(v_str)
        if col_name in {"RESPALDO ADJUNTOS", "O.C. / COT. / VOU. / COMP. / GUÍA / DET.", "OBSERVACIONES"}:
            ancho = min(max(max_len + 4, 28), 55)
        else:
            ancho = min(max(max_len + 4, 11), 36)
        ws.column_dimensions[letra_col].width = ancho


def _excel_orden_con_cabecera_bytes(
    proveedor_resumen: str,
    centro_costo: str,
    fecha_pedido: date,
    semana_abastece: str,
    observaciones: str,
    df_items_vista: pd.DataFrame,
    logo_path: str | None = None,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OrdenPedido"
    ws.views.sheetView[0].showGridLines = True

    verde_fosso = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    fila_par = PatternFill(start_color="F6FAF7", end_color="F6FAF7", fill_type="solid")
    fila_impar = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fuente_tit = Font(name="Calibri", size=16, bold=True, color="111827")
    fuente_meta_lbl = Font(name="Calibri", size=10, bold=True, color="14532D")
    fuente_meta_val = Font(name="Calibri", size=10, bold=False, color="111827")
    fuente_cab = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fuente_dato = Font(name="Calibri", size=10, bold=False, color="111827")
    borde = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    fila_top = 1
    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width = 130
            img.height = 48
            ws.add_image(img, "A1")
            fila_top = 4
        except Exception:
            fila_top = 1

    ws.merge_cells(f"A{fila_top}:E{fila_top}")
    c_tit = ws.cell(row=fila_top, column=1, value="ORDEN DE PEDIDO - FOSSO")
    c_tit.font = fuente_tit
    c_tit.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[fila_top].height = 26

    meta_filas = [
        ("PROVEEDOR(ES)", proveedor_resumen or "—"),
        ("OP", _normalizar_op_valor(centro_costo, "—")),
        ("FECHA PEDIDO", str(fecha_pedido)),
        ("SEM", normalizar_semana(semana_abastece) or "—"),
        ("OBSERVACIONES", observaciones or "—"),
    ]
    r_idx = fila_top + 1
    for lbl, val in meta_filas:
        ws.cell(row=r_idx, column=1, value=lbl).font = fuente_meta_lbl
        ws.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=5)
        c_v = ws.cell(row=r_idx, column=2, value=val)
        c_v.font = fuente_meta_val
        for col_i in (1, 2, 3, 4, 5):
            ws.cell(row=r_idx, column=col_i).border = borde
        ws.row_dimensions[r_idx].height = 20
        r_idx += 1

    r_idx += 1
    cabeceras = ["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]
    ws.row_dimensions[r_idx].height = 24
    for col_i, h_txt in enumerate(cabeceras, start=1):
        cell = ws.cell(row=r_idx, column=col_i, value=h_txt)
        cell.fill = verde_fosso
        cell.font = fuente_cab
        cell.border = borde
        cell.alignment = Alignment(horizontal="center", vertical="center")

    r_idx += 1
    for idx_f, (_, row_f) in enumerate(df_items_vista.iterrows()):
        fill_r = fila_par if idx_f % 2 == 1 else fila_impar
        ws.row_dimensions[r_idx].height = 21
        vals = [
            _normalizar_nombre_proveedor(row_f.get("proveedor") or row_f.get("PROVEEDOR") or ""),
            str(row_f.get("insumo") or row_f.get("INSUMO") or ""),
            str(row_f.get("unidad") or row_f.get("UNIDAD") or ""),
            row_f.get("cantidad") if "cantidad" in row_f else row_f.get("CANTIDAD"),
            str(row_f.get("observaciones") or row_f.get("OBSERVACIONES") or ""),
        ]
        for col_i, v in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=col_i, value=v)
            c.fill = fill_r
            c.font = fuente_dato
            c.border = borde
            if col_i == 4:
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col_i == 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        r_idx += 1

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 32

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _excel_detallado_con_respaldo_bytes(
    df_reg: pd.DataFrame,
    respaldos_guardados: list,
    f_sem: str,
    f_cc: str,
    f_prov: str,
) -> bytes:
    wb = openpyxl.Workbook()
    ws_det = wb.active
    ws_det.title = "Reporte Presupuesto"

    filas_detalle = _construir_filas_respaldo(
        df_reg=df_reg,
        respaldos_guardados=respaldos_guardados,
        f_sem=f_sem,
        f_cc=f_cc,
        f_prov=f_prov,
    )
    subtitulo = f"SEM: {f_sem} | OP: {f_cc} | PROVEEDOR: {f_prov}"
    _escribir_hoja_estilizada(
        ws=ws_det,
        titulo="Reporte de presupuestos - FOSSO",
        subtitulo=subtitulo,
        filas_dict=filas_detalle,
        logo_path=LOGO_PATH,
    )

    filas_respaldo = []
    for item in respaldos_guardados:
        if f_sem != "Todas" and normalizar_semana(item.get("semana")) != normalizar_semana(f_sem):
            continue
        if f_cc != "Todos" and _normalizar_op_valor(item.get("centro_costo"), "") != _normalizar_op_valor(f_cc, ""):
            continue
        if f_prov != "Todos" and _normalizar_nombre_proveedor(item.get("proveedor")).upper() != f_prov.upper():
            continue
        d = item.get("docs") or {}
        filas_respaldo.append({
            "SEM": normalizar_semana(item.get("semana")),
            "OP": _normalizar_op_valor(item.get("centro_costo"), ""),
            "PROVEEDOR": _normalizar_nombre_proveedor(item.get("proveedor")),
            "FACTURA": item.get("numero_factura"),
            "FECHA REGISTRO": item.get("fecha_registro"),
            "OBSERVACIONES": item.get("observaciones") or "—",
            "ORDEN DE COMPRA": ", ".join(a["nombre"] for a in d.get("orden_compra", [])) or "—",
            "COTIZACIÓN": ", ".join(a["nombre"] for a in d.get("cotizacion", [])) or "—",
            "VOUCHER": ", ".join(a["nombre"] for a in d.get("voucher", [])) or "—",
            "COMPROBANTE DE PAGO": ", ".join(a["nombre"] for a in d.get("comprobante_pago", [])) or "—",
            "GUÍA": ", ".join(a["nombre"] for a in d.get("guia", [])) or "—",
            "DETRACCIÓN": ", ".join(a["nombre"] for a in d.get("detraccion", [])) or "—",
        })

    if filas_respaldo:
        ws_resp = wb.create_sheet(title="Documentos de Respaldo")
        _escribir_hoja_estilizada(
            ws=ws_resp,
            titulo="Respaldo documental - FOSSO",
            subtitulo=subtitulo,
            filas_dict=filas_respaldo,
            logo_path=LOGO_PATH,
        )

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _zip_excel_y_adjuntos_bytes(
    excel_bytes: bytes,
    nombre_excel: str,
    respaldos_guardados: list,
    f_sem: str,
    f_cc: str,
    f_prov: str,
) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(nombre_excel, excel_bytes)
        for item in respaldos_guardados:
            if f_sem != "Todas" and normalizar_semana(item.get("semana")) != normalizar_semana(f_sem):
                continue
            if f_cc != "Todos" and _normalizar_op_valor(item.get("centro_costo"), "") != _normalizar_op_valor(f_cc, ""):
                continue
            if f_prov != "Todos" and _normalizar_nombre_proveedor(item.get("proveedor")).upper() != f_prov.upper():
                continue
            carpeta = (
                f"Sem{normalizar_semana(item.get('semana')) or '0'}_"
                f"{_normalizar_op_valor(item.get('centro_costo'), 'OP')}_"
                f"{_normalizar_nombre_proveedor(item.get('proveedor')) or 'PROV'}_"
                f"{item.get('numero_factura') or 'SIN_FAC'}"
            ).replace("/", "-").replace(" ", "_")
            for clave, etiqueta in TIPOS_RESPALDO:
                for idx_a, arch in enumerate((item.get("docs") or {}).get(clave) or [], start=1):
                    nombre_limpio = arch["nombre"].replace("/", "-").replace("\\", "-")
                    ruta_zip = f"{carpeta}/{etiqueta}/{idx_a:02d}_{nombre_limpio}"
                    zf.writestr(ruta_zip, arch["bytes"])
    return buf.getvalue()


st.markdown(
    """
    <style>
        .stApp {
            background-color: #F4F7F5;
        }
        [data-testid="stSidebar"] {
            background-color: #E9F2EC;
            border-right: 2px solid #C7DDD0;
        }
        [data-testid="stAppViewBlockContainer"] {
            transition: opacity 0.08s ease-in-out !important;
        }
        .stElementContainer, [data-testid="stVerticalBlock"] {
            opacity: 1 !important;
        }
        .sap-topbar {
            background: linear-gradient(90deg, #1B6B3A 0%, #14532D 100%);
            color: #FFFFFF;
            padding: 10px 16px;
            border-radius: 6px;
            border-bottom: 3px solid #F27D16;
            margin-bottom: 10px;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }
        .sap-statusbar {
            background-color: #FFFFFF;
            border: 1px solid #D3E2D9;
            border-left: 5px solid #F27D16;
            border-radius: 6px;
            padding: 7px 14px;
            margin-bottom: 12px;
            font-size: 0.9rem;
        }
        .stButton > button[kind="primary"],
        .stFormSubmitButton > button[kind="primary"] {
            background-color: #1B6B3A !important;
            border-color: #1B6B3A !important;
            color: #FFFFFF !important;
            font-weight: 600;
            border-radius: 4px;
        }
        .stButton > button[kind="primary"]:hover,
        .stFormSubmitButton > button[kind="primary"]:hover {
            background-color: #124A28 !important;
            border-color: #124A28 !important;
        }
        .stButton > button {
            border-radius: 4px;
            border-color: #B8CEC1;
        }
        .stButton > button:hover {
            border-color: #F27D16 !important;
            color: #1B6B3A !important;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

if "entro_erp" not in st.session_state:
    st.session_state.entro_erp = False
if "modulo_activo" not in st.session_state:
    st.session_state.modulo_activo = "Orden de pedido"
if "proveedores_creados_sesion" not in st.session_state:
    st.session_state.proveedores_creados_sesion = []
if "items_pedido" not in st.session_state:
    st.session_state.items_pedido = []
if "cola_nuevos_pedido" not in st.session_state:
    st.session_state.cola_nuevos_pedido = []
if "aviso_pedido_en_sitio" not in st.session_state:
    st.session_state.aviso_pedido_en_sitio = ""
if "items_presupuesto" not in st.session_state:
    st.session_state.items_presupuesto = []
if "cola_nuevos_presupuesto" not in st.session_state:
    st.session_state.cola_nuevos_presupuesto = []
if "aviso_pres_en_sitio" not in st.session_state:
    st.session_state.aviso_pres_en_sitio = ""
if "respaldos_guardados" not in st.session_state:
    st.session_state.respaldos_guardados = []
if "observaciones_presupuesto" not in st.session_state:
    st.session_state.observaciones_presupuesto = ""
if "mensaje_sap" not in st.session_state:
    st.session_state.mensaje_sap = "Listo | Conexión activa con base central"
if "ia_semana" not in st.session_state:
    st.session_state.ia_semana = ""
if "ia_proveedor" not in st.session_state:
    st.session_state.ia_proveedor = ""
if "ia_factura_num" not in st.session_state:
    st.session_state.ia_factura_num = ""


def _fmt_soles(val) -> str:
    n = float(val or 0)
    s = f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", " ")
    return f"S/ {s}"


def _fmt_cant(val) -> str:
    n = float(val or 0)
    if n.is_integer():
        return str(int(n))
    return f"{n:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def _leer_vista_previa_fluida() -> list[dict]:
    filas = [dict(x) for x in st.session_state.items_pedido]
    estado_ed = st.session_state.get(EDITOR_PEDIDO_KEY)

    if isinstance(estado_ed, dict):
        edited_rows = estado_ed.get("edited_rows") or {}
        added_rows = estado_ed.get("added_rows") or []
        deleted_rows = estado_ed.get("deleted_rows") or []

        for idx_str, cambios in edited_rows.items():
            try:
                idx = int(idx_str)
            except ValueError:
                continue
            if 0 <= idx < len(filas) and isinstance(cambios, dict):
                if "PROVEEDOR" in cambios:
                    filas[idx]["PROVEEDOR"] = _normalizar_nombre_proveedor(cambios["PROVEEDOR"])
                if "INSUMO" in cambios:
                    filas[idx]["INSUMO"] = str(cambios["INSUMO"] or "").strip()
                if "UNIDAD" in cambios:
                    filas[idx]["UNIDAD"] = str(cambios["UNIDAD"] or "und").strip() or "und"
                if "CANTIDAD" in cambios:
                    filas[idx]["CANTIDAD"] = _parsear_cantidad(cambios["CANTIDAD"])
                if "OBSERVACIONES" in cambios:
                    filas[idx]["OBSERVACIONES"] = str(cambios["OBSERVACIONES"] or "").strip()

        for nueva in added_rows:
            if isinstance(nueva, dict):
                nom = str(nueva.get("INSUMO") or "").strip()
                if nom:
                    filas.append({
                        "PROVEEDOR": _normalizar_nombre_proveedor(nueva.get("PROVEEDOR")),
                        "INSUMO": nom,
                        "UNIDAD": str(nueva.get("UNIDAD") or "und").strip() or "und",
                        "CANTIDAD": _parsear_cantidad(nueva.get("CANTIDAD")),
                        "OBSERVACIONES": str(nueva.get("OBSERVACIONES") or "").strip(),
                    })

        if deleted_rows:
            borrar_set = set()
            for d_idx in deleted_rows:
                try:
                    borrar_set.add(int(d_idx))
                except ValueError:
                    pass
            filas = [f for i, f in enumerate(filas) if i not in borrar_set]

    for extra in st.session_state.cola_nuevos_pedido:
        nom_e = str(extra.get("INSUMO") or "").strip()
        if nom_e:
            filas.append({
                "PROVEEDOR": _normalizar_nombre_proveedor(extra.get("PROVEEDOR")),
                "INSUMO": nom_e,
                "UNIDAD": str(extra.get("UNIDAD") or "und").strip() or "und",
                "CANTIDAD": _parsear_cantidad(extra.get("CANTIDAD")),
                "OBSERVACIONES": str(extra.get("OBSERVACIONES") or "").strip(),
            })

    return [
        {
            "PROVEEDOR": _normalizar_nombre_proveedor(f.get("PROVEEDOR")),
            "INSUMO": str(f.get("INSUMO") or "").strip(),
            "UNIDAD": str(f.get("UNIDAD") or "und").strip() or "und",
            "CANTIDAD": _parsear_cantidad(f.get("CANTIDAD")),
            "OBSERVACIONES": str(f.get("OBSERVACIONES") or "").strip(),
        }
        for f in filas
        if str(f.get("INSUMO") or "").strip()
    ]


def _leer_presupuesto_fluido() -> list[dict]:
    filas = [
        _normalizar_fila_presupuesto(x)
        for x in st.session_state.items_presupuesto
        if str(x.get("INSUMO") or x.get("insumo") or "").strip()
    ]
    estado_ed = st.session_state.get(EDITOR_PRES_KEY)

    if isinstance(estado_ed, dict):
        edited_rows = estado_ed.get("edited_rows") or {}
        added_rows = estado_ed.get("added_rows") or []
        deleted_rows = estado_ed.get("deleted_rows") or []

        for idx_str, cambios in edited_rows.items():
            try:
                idx = int(idx_str)
            except ValueError:
                continue
            if 0 <= idx < len(filas) and isinstance(cambios, dict):
                merged = dict(filas[idx])
                merged.update(cambios)
                filas[idx] = _normalizar_fila_presupuesto(merged)

        for nueva in added_rows:
            if isinstance(nueva, dict) and str(nueva.get("INSUMO") or "").strip():
                filas.append(_normalizar_fila_presupuesto(nueva))

        if deleted_rows:
            borrar_set = set()
            for d_idx in deleted_rows:
                try:
                    borrar_set.add(int(d_idx))
                except ValueError:
                    pass
            filas = [f for i, f in enumerate(filas) if i not in borrar_set]

    for extra in st.session_state.cola_nuevos_presupuesto:
        if str(extra.get("INSUMO") or extra.get("insumo") or "").strip():
            filas.append(_normalizar_fila_presupuesto(extra))

    return [_normalizar_fila_presupuesto(f) for f in filas if f.get("INSUMO")]


def _limpiar_vista_previa_total():
    st.session_state.items_pedido = []
    st.session_state.cola_nuevos_pedido = []
    st.session_state.aviso_pedido_en_sitio = ""
    if EDITOR_PEDIDO_KEY in st.session_state:
        del st.session_state[EDITOR_PEDIDO_KEY]


def _limpiar_presupuesto_total():
    st.session_state.items_presupuesto = []
    st.session_state.cola_nuevos_presupuesto = []
    st.session_state.aviso_pres_en_sitio = ""
    st.session_state.observaciones_presupuesto = ""
    st.session_state.ia_semana = ""
    st.session_state.ia_proveedor = ""
    st.session_state.ia_factura_num = ""
    if EDITOR_PRES_KEY in st.session_state:
        del st.session_state[EDITOR_PRES_KEY]


# ==========================================
# PANTALLA DE INICIO
# ==========================================
if not st.session_state.entro_erp:
    col_izq, col_cen, col_der = st.columns([1, 1.5, 1])
    with col_cen:
        st.markdown("<br>", unsafe_allow_html=True)
        if LOGO_PATH:
            st.image(LOGO_PATH, use_container_width=True)
        st.markdown(
            "<h1 style='text-align:center; color:#1B6B3A; margin-bottom:4px;'>FOSSO - ERP (Logística)</h1>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<p style='text-align:center; color:#F27D16; font-weight:700; margin-top:0;'>"
            "CONSOLA DE OPERACIONES, ÓRDENES Y PRESUPUESTOS</p>",
            unsafe_allow_html=True,
        )
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("Ingresar al ERP", type="primary", use_container_width=True):
            st.session_state.entro_erp = True
            st.session_state.mensaje_sap = "Sesión iniciada en FOSSO - ERP (Logística)"
            st.rerun()
    st.stop()


# ==========================================
# BARRA LATERAL
# ==========================================
MODULOS = [
    "Orden de pedido",
    "Presupuestos",
    "Panel Excel (Semana / Fundo / Proveedor)",
]

with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.markdown("<h3 style='color:#1B6B3A; margin-bottom:2px;'>FOSSO ERP</h3>", unsafe_allow_html=True)
    st.caption("Módulo Logística y Presupuestos")

    seleccion_menu = st.radio(
        "Módulos",
        MODULOS,
        index=MODULOS.index(st.session_state.modulo_activo),
    )
    st.session_state.modulo_activo = seleccion_menu

    st.divider()
    with st.expander("Crear nuevo proveedor", expanded=False):
        st.text_input(
            "Nombre del proveedor",
            placeholder="Ej. SHUGUR, YUGOCORP...",
            key="txt_crear_prov_sidebar",
        )
        st.button(
            "Guardar proveedor",
            type="primary",
            use_container_width=True,
            key="btn_crear_prov_sidebar",
            on_click=_crear_proveedor_y_limpiar,
            args=("txt_crear_prov_sidebar", "aviso_crear_prov_sidebar"),
        )
        if st.session_state.get("aviso_crear_prov_sidebar"):
            st.caption(st.session_state["aviso_crear_prov_sidebar"])

    st.divider()
    if st.button("Limpiar lista actual", use_container_width=True):
        _limpiar_vista_previa_total()
        _limpiar_presupuesto_total()
        st.session_state.mensaje_sap = "Lista limpiada — listo para nuevo registro"
        st.rerun()
    if st.button("Refrescar datos", use_container_width=True):
        limpiar_caches_bd()
        st.session_state.mensaje_sap = "Datos sincronizados con la base central"
        st.rerun()
    if st.button("Volver a portada", use_container_width=True):
        st.session_state.entro_erp = False
        st.rerun()


# ==========================================
# ENCABEZADO SUPERIOR Y BARRA DE ESTADO
# ==========================================
st.markdown(
    f"""
    <div class='sap-topbar'>
        <div><strong>FOSSO - ERP (LOGÍSTICA)</strong> &nbsp;|&nbsp; <span style='color:#FFD1A3;'>{st.session_state.modulo_activo.upper()}</span></div>
        <div style='font-size:0.85rem;'>MULTI-USUARIO EN TIEMPO REAL</div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    f"<div class='sap-statusbar'><strong>Estado:</strong> {st.session_state.mensaje_sap}</div>",
    unsafe_allow_html=True,
)

modulo = st.session_state.modulo_activo


# ==========================================
# MÓDULO 1: ORDEN DE PEDIDO
# ==========================================
if modulo == "Orden de pedido":
    proveedores_hist = _lista_proveedores_actualizada(get_proveedores_cached())
    catalogo = get_catalogo_cached()
    mapa_catalogo = {c["insumo"]: c for c in catalogo}
    nombres_catalogo = list(mapa_catalogo.keys())

    c1, c2, c3, c4 = st.columns([1.8, 1.3, 1.1, 1.1])
    with c1:
        modo_prov = st.selectbox(
            "Modo proveedor",
            ["Un solo proveedor (opcional)", "Varios proveedores por fila"],
            label_visibility="collapsed",
        )
        if modo_prov == "Un solo proveedor (opcional)":
            origen_prov = st.selectbox(
                "Proveedor general",
                [""] + proveedores_hist + ["+ Escribir nuevo proveedor..."],
                key="sel_prov_ord_gral",
            )
            if origen_prov == "+ Escribir nuevo proveedor...":
                proveedor_general = registrar_proveedor_en_sesion(
                    st.text_input("Nombre proveedor general", placeholder="Ej. SHUGUR o YUGOCORP", key="txt_prov_ord_gral")
                )
            else:
                proveedor_general = _normalizar_nombre_proveedor(origen_prov)
        else:
            st.caption("Modo varios proveedores: selecciona el proveedor en cada fila de la tabla.")
            proveedor_general = ""
    with c2:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        centro_costo = st.selectbox("OP / Centro de costo", CENTROS_COSTO)
    with c3:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        fecha_pedido = st.date_input("Fecha pedido", value=date.today())
    with c4:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        semana_raw = st.text_input(
            "SEM (solo N°)",
            placeholder="Ej. 49, 50 o 52",
            key="sem_ord_input",
            on_change=_sanitizar_semana_key,
            args=("sem_ord_input",),
        )
        semana_abastece = normalizar_semana(semana_raw)

    observaciones = st.text_input("Observaciones generales", placeholder="Indicaciones generales de entrega o despacho")

    st.markdown("**Seleccionar o agregar insumo**")

    if "txt_ins_ord_v3" not in st.session_state:
        st.session_state["txt_ins_ord_v3"] = ""
    if "txt_und_ord_v3" not in st.session_state:
        st.session_state["txt_und_ord_v3"] = ""
    if "txt_cnt_ord_v3" not in st.session_state:
        st.session_state["txt_cnt_ord_v3"] = "1"
    if "txt_obs_ord_v3" not in st.session_state:
        st.session_state["txt_obs_ord_v3"] = ""

    OPCION_NUEVO_INS = "+ Escribir nuevo insumo..."
    OPCION_NUEVO_PROV = "+ Otro proveedor..."

    def _on_cambiar_insumo_ord():
        sel = st.session_state.get("sel_ins_ord_v3", "")
        if sel and sel != OPCION_NUEVO_INS:
            st.session_state["txt_ins_ord_v3"] = sel
            info = mapa_catalogo.get(sel, {})
            st.session_state["txt_und_ord_v3"] = info.get("unidad", "und")
        else:
            st.session_state["txt_ins_ord_v3"] = ""
            st.session_state["txt_und_ord_v3"] = ""

    def _agregar_item_orden(prov_gral_actual: str):
        sel = st.session_state.get("sel_ins_ord_v3", "")
        nom = (
            st.session_state.get("txt_ins_ord_v3", "").strip()
            if sel == OPCION_NUEVO_INS
            else sel.strip()
        )
        und = st.session_state.get("txt_und_ord_v3", "").strip()
        cant_val = _parsear_cantidad(st.session_state.get("txt_cnt_ord_v3", "1"))
        obs_item = st.session_state.get("txt_obs_ord_v3", "").strip()

        sel_pf = st.session_state.get("sel_prov_fila_v3", "")
        if sel_pf == OPCION_NUEVO_PROV:
            prov_fila = registrar_proveedor_en_sesion(st.session_state.get("txt_prov_fila_nueva_v3", ""))
        else:
            prov_fila = _normalizar_nombre_proveedor(sel_pf)
        if not prov_fila:
            prov_fila = _normalizar_nombre_proveedor(prov_gral_actual)

        if not nom or not und or cant_val <= 0:
            st.session_state["ord_aviso_v3"] = "Selecciona o escribe un insumo, indica la unidad y una cantidad mayor a 0."
            return

        st.session_state["ord_aviso_v3"] = ""
        st.session_state.cola_nuevos_pedido.append({
            "PROVEEDOR": prov_fila,
            "INSUMO": nom,
            "UNIDAD": und,
            "CANTIDAD": cant_val,
            "OBSERVACIONES": obs_item,
        })
        st.session_state["txt_cnt_ord_v3"] = "1"
        st.session_state["txt_obs_ord_v3"] = ""
        st.session_state["aviso_pedido_en_sitio"] = (
            f"Añadido a la vista previa: {nom} ({_fmt_cant(cant_val)} {und})"
            + (f" — Proveedor: {prov_fila}" if prov_fila else "")
        )
        st.session_state.mensaje_sap = f"Añadido: {nom}"

    f_pr, f_ins, f_und, f_cnt, f_obs, f_btn = st.columns([1.6, 2.3, 0.9, 0.9, 1.4, 1.0])
    with f_pr:
        sel_prov_fila = st.selectbox(
            "Seleccionar proveedor",
            [""] + proveedores_hist + [OPCION_NUEVO_PROV],
            key="sel_prov_fila_v3",
        )
        if sel_prov_fila == OPCION_NUEVO_PROV:
            st.text_input("Escribir proveedor", placeholder="Nombre proveedor", key="txt_prov_fila_nueva_v3")
    with f_ins:
        sugerencia_sel = st.selectbox(
            "Insumo",
            [""] + nombres_catalogo + [OPCION_NUEVO_INS],
            key="sel_ins_ord_v3",
            on_change=_on_cambiar_insumo_ord,
        )
        if sugerencia_sel == OPCION_NUEVO_INS:
            st.text_input(
                "Nombre del nuevo insumo",
                placeholder="Escribe el nuevo insumo",
                key="txt_ins_ord_v3",
            )
    with f_und:
        st.text_input("Unidad", placeholder="paqt, kg, und", key="txt_und_ord_v3")
    with f_cnt:
        st.text_input("Cantidad", placeholder="1,5 o 2", key="txt_cnt_ord_v3")
    with f_obs:
        st.text_input("Obs. ítem", placeholder="Detalle del insumo", key="txt_obs_ord_v3")
    with f_btn:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        st.button(
            "Añadir",
            type="primary",
            use_container_width=True,
            key="btn_add_ord_v3",
            on_click=_agregar_item_orden,
            args=(proveedor_general,),
        )

    if st.session_state.get("ord_aviso_v3"):
        st.warning(st.session_state["ord_aviso_v3"])

    with st.expander("Pegado rápido desde Excel / tabla (Ctrl+C y Ctrl+V directo)", expanded=True):
        st.caption(
            "Copia filas y columnas directo desde tu Excel o tabla con `Ctrl + C` y pégalas aquí con `Ctrl + V`. "
            "Acepta **PROVEEDOR | INSUMO | UNIDAD | CANTIDAD | OBSERVACIONES** (5 columnas) o **INSUMO | UNIDAD | CANTIDAD | OBSERVACIONES** (4 columnas)."
        )
        texto_pegar_directo = st.text_area(
            "Pega aquí tus filas copiadas (Excel / tabla)",
            placeholder="SHUGUR\tAceite vegetal x 18lt\tbalde\t3\tEntrega lunes\nYUGOCORP\tGuantes nitrilo\tpar\t12\tTalla L",
            height=115,
            key="txt_pegar_excel_directo",
        )
        p_c1, p_c2, p_c3 = st.columns([1.8, 1.5, 1.5])
        with p_c1:
            forzar_prov_pegar = st.checkbox(
                "Forzar proveedor general en todas las filas pegadas",
                value=False,
                key="chk_forzar_prov_pegar",
            )
        with p_c2:
            sync_cat_pegar = st.checkbox(
                "Guardar insumos en catálogo",
                value=True,
                key="chk_save_cat_pegar",
            )
        with p_c3:
            if st.button("Subir filas pegadas a la vista previa", type="primary", use_container_width=True, key="btn_subir_pegado"):
                prov_def_pegar = proveedor_general if (forzar_prov_pegar or proveedor_general) else ""
                filas_pegadas = _parsear_filas_pegadas(texto_pegar_directo, proveedor_por_defecto=prov_def_pegar)
                if forzar_prov_pegar and proveedor_general:
                    for fp in filas_pegadas:
                        fp["PROVEEDOR"] = proveedor_general
                if not filas_pegadas:
                    st.warning("Pega al menos una fila válida antes de subir.")
                else:
                    st.session_state.cola_nuevos_pedido.extend(filas_pegadas)
                    if sync_cat_pegar:
                        cargar_catalogo_masivo([
                            {"insumo": f["INSUMO"], "unidad": f["UNIDAD"], "rubro": "Insumos menores"}
                            for f in filas_pegadas
                        ])
                        limpiar_caches_bd()
                    st.session_state["aviso_pedido_en_sitio"] = (
                        f"Subidas {len(filas_pegadas)} fila(s) pegadas directamente a la vista previa."
                    )
                    st.session_state.mensaje_sap = f"Subidas {len(filas_pegadas)} filas a vista previa"

    with st.expander("Seleccionar varios insumos en bloque (sin agregar uno por uno)", expanded=False):
        st.caption("Elige varios insumos del catálogo y agrégales proveedor, cantidad y observación en un clic.")
        blo_sel = st.multiselect(
            "Elige uno o más insumos",
            options=nombres_catalogo,
            key="ms_insumos_bloque",
        )
        b_c1, b_c2, b_c3, b_c4, b_c5 = st.columns([1.5, 0.9, 1.1, 1.3, 1.2])
        with b_c1:
            prov_bloque_sel = st.selectbox(
                "Seleccionar proveedor",
                [""] + proveedores_hist,
                index=proveedores_hist.index(proveedor_general) + 1 if proveedor_general in proveedores_hist else 0,
                key="sel_prov_bloque",
            )
        with b_c2:
            cant_bloque_txt = st.text_input("Cantidad", value="1", key="cnt_bloque_txt")
        with b_c3:
            forzar_und_bloque = st.checkbox("Forzar unidad", value=False, key="chk_forzar_und_bloque")
            und_bloque_custom = st.text_input("Unidad", value="und", disabled=not forzar_und_bloque, key="und_bloque_custom")
        with b_c4:
            obs_bloque_txt = st.text_input("Observación", placeholder="Opcional", key="obs_bloque_txt")
        with b_c5:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            if st.button("Agregar en bloque", type="primary", use_container_width=True, key="btn_add_bloque"):
                if not blo_sel:
                    st.warning("Selecciona al menos un insumo en la lista desplegable.")
                else:
                    cnt_b = _parsear_cantidad(cant_bloque_txt)
                    if cnt_b <= 0:
                        st.warning("Ingresa una cantidad mayor a 0.")
                    else:
                        prov_b = _normalizar_nombre_proveedor(st.session_state.get("sel_prov_bloque")) or proveedor_general
                        obs_b = st.session_state.get("obs_bloque_txt", "").strip()
                        for nom_b in blo_sel:
                            und_b = (
                                (und_bloque_custom.strip() or "und")
                                if forzar_und_bloque
                                else (mapa_catalogo.get(nom_b, {}).get("unidad") or "und")
                            )
                            st.session_state.cola_nuevos_pedido.append({
                                "PROVEEDOR": prov_b,
                                "INSUMO": nom_b,
                                "UNIDAD": und_b,
                                "CANTIDAD": cnt_b,
                                "OBSERVACIONES": obs_b,
                            })
                        st.session_state["aviso_pedido_en_sitio"] = f"Agregados {len(blo_sel)} insumos en bloque a la vista previa."
                        st.session_state.mensaje_sap = f"Agregados {len(blo_sel)} insumos en bloque"

    with st.expander("Subir archivo Excel (.xlsx) / CSV", expanded=False):
        st.caption(
            "Si el archivo tiene 5 columnas: **PROVEEDOR | INSUMO | UNIDAD | CANTIDAD | OBSERVACIONES**. "
            "Si tiene 4 columnas: **INSUMO | UNIDAD | CANTIDAD | OBSERVACIONES**."
        )
        arch_ins = st.file_uploader("Selecciona archivo de orden (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_ins_masivo")
        guardar_en_catalogo = st.checkbox("Actualizar también el catálogo histórico con estos insumos", value=True, key="chk_save_cat_ord")
        if arch_ins and st.button("Cargar archivo a la orden", type="primary", key="btn_imp_arch"):
            try:
                if arch_ins.name.lower().endswith(".csv"):
                    df_up = pd.read_csv(arch_ins, header=None)
                else:
                    df_up = pd.read_excel(arch_ins, header=None)

                df_up = df_up.dropna(how="all")
                if df_up.empty:
                    st.warning("El archivo está vacío.")
                else:
                    c0_prim = str(df_up.iloc[0, 0] or "").strip().lower()
                    c1_prim = str(df_up.iloc[0, 1] or "").strip().lower() if df_up.shape[1] > 1 else ""
                    if (c0_prim in {"proveedor", "proveedores"} and _es_columna_insumo(c1_prim)) or _es_columna_insumo(c0_prim):
                        df_up = df_up.iloc[1:].reset_index(drop=True)

                    tiene_prov_archivo = df_up.shape[1] >= 5 or (
                        df_up.shape[1] >= 2 and _es_columna_insumo(c1_prim)
                    )

                    filas_cat = []
                    agregados_ord = 0
                    for _, r in df_up.iterrows():
                        if tiene_prov_archivo:
                            prov_val = registrar_proveedor_en_sesion(
                                r.iloc[0] if len(r) > 0 and pd.notna(r.iloc[0]) else ""
                            ) or proveedor_general
                            nom = str(r.iloc[1] if len(r) > 1 and pd.notna(r.iloc[1]) else "").strip()
                            und = str(r.iloc[2] if len(r) > 2 and pd.notna(r.iloc[2]) else "und").strip() or "und"
                            cnt_val = _parsear_cantidad(r.iloc[3] if len(r) > 3 and pd.notna(r.iloc[3]) else 1)
                            obs_raw = r.iloc[4] if len(r) > 4 and pd.notna(r.iloc[4]) else ""
                        else:
                            prov_val = proveedor_general
                            nom = str(r.iloc[0] if len(r) > 0 and pd.notna(r.iloc[0]) else "").strip()
                            und = str(r.iloc[1] if len(r) > 1 and pd.notna(r.iloc[1]) else "und").strip() or "und"
                            cnt_val = _parsear_cantidad(r.iloc[2] if len(r) > 2 and pd.notna(r.iloc[2]) else 1)
                            obs_raw = r.iloc[3] if len(r) > 3 and pd.notna(r.iloc[3]) else ""

                        if not nom or nom.lower() == "nan":
                            continue
                        if prov_val.lower() == "nan":
                            prov_val = ""
                        if cnt_val <= 0:
                            cnt_val = 1.0
                        obs_val = str(obs_raw).strip()
                        if obs_val.lower() == "nan":
                            obs_val = ""

                        st.session_state.cola_nuevos_pedido.append({
                            "PROVEEDOR": prov_val,
                            "INSUMO": nom,
                            "UNIDAD": und,
                            "CANTIDAD": cnt_val,
                            "OBSERVACIONES": obs_val,
                        })
                        agregados_ord += 1
                        if guardar_en_catalogo:
                            filas_cat.append({"insumo": nom, "unidad": und, "rubro": "Insumos menores"})

                    if guardar_en_catalogo and filas_cat:
                        cargar_catalogo_masivo(filas_cat)
                        limpiar_caches_bd()

                    st.session_state["aviso_pedido_en_sitio"] = (
                        f"Cargados {agregados_ord} ítems a la vista previa (PROVEEDOR / INSUMO / UNIDAD / CANTIDAD / OBSERVACIONES)."
                    )
                    st.session_state.mensaje_sap = f"Cargados {agregados_ord} ítems a la orden"
            except Exception as e:
                st.error(f"No se pudo leer el archivo: {e}")

    if st.session_state.get("aviso_pedido_en_sitio"):
        st.info(st.session_state["aviso_pedido_en_sitio"])

    st.divider()
    st.subheader("Vista previa tipo Excel — Orden de pedido (PROVEEDOR / INSUMO / UNIDAD / CANTIDAD / OBSERVACIONES)")
    st.caption(
        f"Haz clic en **PROVEEDOR** para seleccionar o escribir y predecir | Presiona **Enter** para avanzar | "
        f"**OP:** {centro_costo} | **SEM:** {semana_abastece or '—'}"
    )

    if st.session_state.cola_nuevos_pedido:
        base_actual = _leer_vista_previa_fluida()
        st.session_state.items_pedido = base_actual
        st.session_state.cola_nuevos_pedido = []
        if EDITOR_PEDIDO_KEY in st.session_state:
            del st.session_state[EDITOR_PEDIDO_KEY]

    filas_previa = []
    for it in st.session_state.items_pedido:
        nom_it = str(it.get("INSUMO") or it.get("insumo") or "").strip()
        if not nom_it:
            continue
        prov_it = _normalizar_nombre_proveedor(it.get("PROVEEDOR") or it.get("proveedor") or "")
        und_it = str(it.get("UNIDAD") or it.get("unidad") or "und").strip() or "und"
        cnt_it = _parsear_cantidad(it.get("CANTIDAD") if "CANTIDAD" in it else it.get("cantidad"))
        obs_it = str(it.get("OBSERVACIONES") if "OBSERVACIONES" in it else it.get("observaciones") or "").strip()
        filas_previa.append({
            "Eliminar": False,
            "PROVEEDOR": prov_it,
            "INSUMO": nom_it,
            "UNIDAD": und_it,
            "CANTIDAD": cnt_it,
            "OBSERVACIONES": obs_it,
        })

    df_base_previa = pd.DataFrame(
        filas_previa,
        columns=["Eliminar", "PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"],
    )

    opciones_prov_tabla = list(
        dict.fromkeys(
            [""]
            + proveedores_hist
            + ([proveedor_general] if proveedor_general else [])
            + [f["PROVEEDOR"] for f in filas_previa if f.get("PROVEEDOR")]
        )
    )

    df_previa_editada = st.data_editor(
        df_base_previa,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=False,
        column_config={
            "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False),
            "PROVEEDOR": st.column_config.SelectboxColumn(
                "PROVEEDOR",
                options=opciones_prov_tabla,
                required=False,
            ),
            "INSUMO": st.column_config.TextColumn("INSUMO", required=True),
            "UNIDAD": st.column_config.TextColumn("UNIDAD", required=True),
            "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", min_value=0.0, step=0.5, format="%.2f"),
            "OBSERVACIONES": st.column_config.TextColumn("OBSERVACIONES"),
        },
        key=EDITOR_PEDIDO_KEY,
    )

    filas_marcadas = 0
    if isinstance(df_previa_editada, pd.DataFrame) and not df_previa_editada.empty and "Eliminar" in df_previa_editada.columns:
        filas_marcadas = int(df_previa_editada["Eliminar"].fillna(False).astype(bool).sum())

    b_act1, b_act2, _ = st.columns([1.5, 1.7, 1.8])
    with b_act1:
        if st.button(
            f"Eliminar filas marcadas ({filas_marcadas})",
            disabled=(filas_marcadas == 0),
            use_container_width=True,
            key="btn_eliminar_filas_seleccionadas",
        ):
            filas_conservadas = []
            for _, row_ed in df_previa_editada.iterrows():
                if bool(row_ed.get("Eliminar", False)):
                    continue
                nom_c = str(row_ed.get("INSUMO") or "").strip()
                if not nom_c:
                    continue
                filas_conservadas.append({
                    "PROVEEDOR": _normalizar_nombre_proveedor(row_ed.get("PROVEEDOR")),
                    "INSUMO": nom_c,
                    "UNIDAD": str(row_ed.get("UNIDAD") or "und").strip() or "und",
                    "CANTIDAD": _parsear_cantidad(row_ed.get("CANTIDAD")),
                    "OBSERVACIONES": str(row_ed.get("OBSERVACIONES") or "").strip(),
                })
            st.session_state.items_pedido = filas_conservadas
            st.session_state.cola_nuevos_pedido = []
            if EDITOR_PEDIDO_KEY in st.session_state:
                del st.session_state[EDITOR_PEDIDO_KEY]
            st.session_state["aviso_pedido_en_sitio"] = (
                f"Se eliminaron {filas_marcadas} fila(s) seleccionada(s). Quedan {len(filas_conservadas)} fila(s)."
            )
            st.session_state.mensaje_sap = f"Eliminadas {filas_marcadas} fila(s) de la vista previa"
            st.rerun()

    with b_act2:
        if st.button(
            "Aplicar proveedor general a toda la tabla",
            disabled=(not proveedor_general or not isinstance(df_previa_editada, pd.DataFrame) or df_previa_editada.empty),
            use_container_width=True,
            key="btn_aplicar_prov_tabla",
        ):
            actualizadas = []
            for _, row_ed in df_previa_editada.iterrows():
                nom_c = str(row_ed.get("INSUMO") or "").strip()
                if not nom_c:
                    continue
                actualizadas.append({
                    "PROVEEDOR": proveedor_general,
                    "INSUMO": nom_c,
                    "UNIDAD": str(row_ed.get("UNIDAD") or "und").strip() or "und",
                    "CANTIDAD": _parsear_cantidad(row_ed.get("CANTIDAD")),
                    "OBSERVACIONES": str(row_ed.get("OBSERVACIONES") or "").strip(),
                })
            st.session_state.items_pedido = actualizadas
            st.session_state.cola_nuevos_pedido = []
            if EDITOR_PEDIDO_KEY in st.session_state:
                del st.session_state[EDITOR_PEDIDO_KEY]
            st.session_state["aviso_pedido_en_sitio"] = (
                f"Proveedor '{proveedor_general}' aplicado a las {len(actualizadas)} fila(s) de la vista previa."
            )
            st.session_state.mensaje_sap = f"Proveedor '{proveedor_general}' aplicado a toda la tabla"
            st.rerun()

    items_normalizados = []
    if isinstance(df_previa_editada, pd.DataFrame) and not df_previa_editada.empty:
        for _, row_ed in df_previa_editada.iterrows():
            nom_n = str(row_ed.get("INSUMO") or "").strip()
            if not nom_n:
                continue
            prov_n = registrar_proveedor_en_sesion(row_ed.get("PROVEEDOR")) or proveedor_general
            items_normalizados.append({
                "PROVEEDOR": prov_n,
                "INSUMO": nom_n,
                "UNIDAD": str(row_ed.get("UNIDAD") or "und").strip() or "und",
                "CANTIDAD": _parsear_cantidad(row_ed.get("CANTIDAD")),
                "OBSERVACIONES": str(row_ed.get("OBSERVACIONES") or "").strip(),
            })

    if items_normalizados:
        total_cantidades = sum(x["CANTIDAD"] for x in items_normalizados)
        proveedores_unicos = list(dict.fromkeys(x["PROVEEDOR"] for x in items_normalizados if x["PROVEEDOR"]))
        resumen_prov_str = (
            proveedores_unicos[0]
            if len(proveedores_unicos) == 1
            else (", ".join(proveedores_unicos) if proveedores_unicos else "Varios / Sin asignar")
        )

        m_o1, m_o2, m_o3 = st.columns(3)
        with m_o1:
            st.metric("Total de ítems", len(items_normalizados))
        with m_o2:
            st.metric("Suma de cantidades", _fmt_cant(total_cantidades))
        with m_o3:
            st.metric("Proveedores en lista", len(proveedores_unicos))

        obs_general_limpia = (observaciones or "").strip()
        df_ped_vista = pd.DataFrame([
            {
                "proveedor": x["PROVEEDOR"],
                "insumo": x["INSUMO"],
                "unidad": x["UNIDAD"],
                "cantidad": _fmt_cant(x["CANTIDAD"]),
                "observaciones": x["OBSERVACIONES"] or obs_general_limpia,
            }
            for x in items_normalizados
        ])

        subtitulo_ord = (
            f"PROVEEDOR(ES): {resumen_prov_str} | "
            f"OP: {centro_costo} | Fecha: {fecha_pedido} | "
            f"SEM: {semana_abastece or '—'} | Obs: {observaciones or '—'}"
        )
        excel_ord_bytes = _excel_orden_con_cabecera_bytes(
            proveedor_resumen=resumen_prov_str,
            centro_costo=centro_costo,
            fecha_pedido=fecha_pedido,
            semana_abastece=semana_abastece,
            observaciones=observaciones,
            df_items_vista=df_ped_vista,
            logo_path=LOGO_PATH,
        )

        btn_g, btn_l = st.columns([2, 1])
        with btn_g:
            if st.button("Guardar orden de pedido", type="primary", use_container_width=True):
                faltan_prov = [x["INSUMO"] for x in items_normalizados if not x["PROVEEDOR"]]
                if not semana_abastece or not items_normalizados:
                    st.error("Ingresa el número de SEM (ej. 49, 50 o 52) y al menos un ítem.")
                elif faltan_prov:
                    st.error(
                        f"Falta seleccionar PROVEEDOR en {len(faltan_prov)} fila(s): {', '.join(faltan_prov[:4])}. "
                        "Selecciona el proveedor en la tabla o elige un proveedor general."
                    )
                else:
                    try:
                        cods_guardados = []
                        if len(proveedores_unicos) == 1:
                            prov_unico = proveedores_unicos[0]
                            items_limpios = [
                                {
                                    "insumo": x["INSUMO"],
                                    "unidad": x["UNIDAD"],
                                    "cantidad": x["CANTIDAD"],
                                    "observaciones": x["OBSERVACIONES"] or obs_general_limpia,
                                }
                                for x in items_normalizados
                            ]
                            cod = guardar_orden_pedido(
                                proveedor=prov_unico,
                                tipo_pedido="General",
                                centro_costo=centro_costo,
                                fecha_pedido=fecha_pedido,
                                semana_abastece=semana_abastece,
                                observaciones=observaciones,
                                items=items_limpios,
                            )
                            cods_guardados.append(cod)
                        else:
                            for prov_g in proveedores_unicos:
                                sub_items = [
                                    {
                                        "insumo": x["INSUMO"],
                                        "unidad": x["UNIDAD"],
                                        "cantidad": x["CANTIDAD"],
                                        "observaciones": x["OBSERVACIONES"] or obs_general_limpia,
                                    }
                                    for x in items_normalizados
                                    if x["PROVEEDOR"] == prov_g
                                ]
                                cod = guardar_orden_pedido(
                                    proveedor=prov_g,
                                    tipo_pedido="General",
                                    centro_costo=centro_costo,
                                    fecha_pedido=fecha_pedido,
                                    semana_abastece=semana_abastece,
                                    observaciones=observaciones,
                                    items=sub_items,
                                )
                                cods_guardados.append(cod)

                        limpiar_caches_bd()
                        st.session_state.items_pedido = items_normalizados
                        cods_txt = ", ".join(cods_guardados)
                        st.session_state.mensaje_sap = f"Orden(es) {cods_txt} guardada(s) (SEM {semana_abastece}) — vista previa conservada"
                        st.success(f"Orden(es) **{cods_txt}** guardada(s) (SEM **{semana_abastece}**). La vista previa sigue disponible hasta que decidas limpiarla.")
                    except Exception as e:
                        st.error(str(e))
        with btn_l:
            if st.button("Limpiar orden", use_container_width=True):
                _limpiar_vista_previa_total()
                st.session_state.mensaje_sap = "Lista de orden limpiada"
                st.rerun()

        st.caption("Exportar conserva la vista previa activa hasta que pulses **Limpiar orden** o **Limpiar lista actual**.")
        d1, d2, d3 = st.columns(3)
        etiqueta_prov_file = proveedores_unicos[0] if len(proveedores_unicos) == 1 else "VARIOS_PROV"
        nombre_base_ord = f"Orden_{centro_costo}_Sem{semana_abastece or '0'}_{etiqueta_prov_file}".replace(" ", "_")
        with d1:
            st.download_button(
                "Descargar Excel (.xlsx)",
                data=excel_ord_bytes,
                file_name=f"{nombre_base_ord}.xlsx",
                mime=EXCEL_MIME,
                use_container_width=True,
                key="dl_ord_xlsx",
            )
        with d2:
            st.download_button(
                "Descargar PDF (.pdf)",
                data=tabla_a_pdf_bytes(f"Orden de pedido - {resumen_prov_str}", subtitulo_ord, df_ped_vista, False, LOGO_PATH),
                file_name=f"{nombre_base_ord}.pdf",
                use_container_width=True,
                key="dl_ord_pdf",
            )
        with d3:
            st.download_button(
                "Descargar Imagen (.png)",
                data=orden_a_imagen_bytes(f"Orden de pedido - {resumen_prov_str}", subtitulo_ord, df_ped_vista),
                file_name=f"{nombre_base_ord}.png",
                use_container_width=True,
                key="dl_ord_png",
            )
    else:
        st.info("Pega filas directamente desde Excel, agrega insumos o sube un archivo para ver la vista previa tipo Excel.")


# ==========================================
# MÓDULO 2: PRESUPUESTOS
# ==========================================
elif modulo == "Presupuestos":
    catalogo = get_catalogo_cached()
    mapa_cat_pres = {c["insumo"]: c for c in catalogo}
    nombres_cat_pres = list(mapa_cat_pres.keys())
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached())

    st.subheader("1. Datos generales (SEM, OP, Proveedor, Factura y Pago)")
    p1, p2, p3, p4 = st.columns(4)
    with p1:
        sem_pres_raw = st.text_input(
            "SEM (solo N°)",
            value=normalizar_semana(st.session_state.ia_semana),
            placeholder="Ej. 49, 50 o 52",
            key="sem_pres_input",
            on_change=_sanitizar_semana_key,
            args=("sem_pres_input",),
        )
        semana_pres = normalizar_semana(sem_pres_raw)
        fecha_pedido_p = st.date_input("Fecha de pedido", value=date.today(), key="fp_pres")
    with p2:
        estado_pago = st.selectbox("Estado de pago", ESTADOS_PAGO)
        fecha_pago_p = st.date_input("Fecha de pago", value=date.today())
    with p3:
        if estado_pago == "Pendiente":
            st.caption("Estado Pendiente: sin método de pago asignado aún.")
            metodo_pago = ""
        else:
            metodo_pago = st.selectbox("Método de pago", METODOS_PAGO)
        numero_factura = st.text_input("FACTURA", value=st.session_state.ia_factura_num, placeholder="Ej. FA16-01905659")
    with p4:
        centro_costo_p = st.selectbox("OP / Centro de costo", CENTROS_COSTO, key="cc_pres")
        modo_prov_p = st.selectbox("Proveedor (modo)", ["Seleccionar de lista", "Escribir / crear nuevo"])
        ia_prov_norm = _normalizar_nombre_proveedor(st.session_state.ia_proveedor)
        if modo_prov_p == "Seleccionar de lista":
            idx_prov = todos_proveedores.index(ia_prov_norm) if ia_prov_norm in todos_proveedores else 0
            proveedor_p = st.selectbox("Proveedor", todos_proveedores, index=idx_prov, key="prov_sel")
        else:
            proveedor_p = registrar_proveedor_en_sesion(
                st.text_input("Nuevo / otro proveedor", value=ia_prov_norm, placeholder="Ej. SHUGUR, YUGOCORP...", key="prov_txt")
            )

    st.divider()
    st.subheader("2. Importar desde Excel / Pegar filas o Analizar factura con IA")

    tab_excel_pres, tab_pegar_pres, tab_ia_pres = st.tabs([
        "Subir Excel (.xlsx / .csv)",
        "Pegar desde Excel (Ctrl+C / Ctrl+V)",
        "Analizar factura con IA (Foto / PDF)",
    ])

    archivo_subido = None
    with tab_excel_pres:
        st.caption(
            "Sube un Excel o CSV con columnas como **PROVEEDOR | SEM | OP | FACTURA | INSUMO | UNIDAD | CANTIDAD | PRECIO | DESCUENTO | RUBRO** "
            "(o **INSUMO | UNIDAD | CANTIDAD | PRECIO | DESCUENTO**). Se importará y depurará en la vista previa interactiva."
        )
        arch_pres_up = st.file_uploader("Selecciona archivo de presupuesto (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_pres_excel")
        e_c1, e_c2, e_c3 = st.columns([1.6, 1.5, 1.5])
        with e_c1:
            forzar_prov_excel = st.checkbox("Aplicar proveedor seleccionado arriba a filas sin proveedor", value=True, key="chk_forzar_prov_excel")
        with e_c2:
            sync_cat_excel = st.checkbox("Actualizar catálogo de insumos", value=True, key="chk_sync_cat_excel")
        with e_c3:
            if arch_pres_up and st.button("Importar Excel a vista previa", type="primary", use_container_width=True, key="btn_import_pres_excel"):
                try:
                    df_raw = pd.read_csv(arch_pres_up) if arch_pres_up.name.lower().endswith(".csv") else pd.read_excel(arch_pres_up)
                    filas_imp = _parsear_dataframe_presupuesto(
                        df_raw,
                        def_sem=semana_pres or "0",
                        def_op=centro_costo_p,
                        def_prov=proveedor_p if forzar_prov_excel else "",
                        def_fac=numero_factura,
                        def_estado=estado_pago,
                        def_metodo=metodo_pago,
                    )
                    if not filas_imp:
                        st.warning("No se encontraron filas válidas en el archivo.")
                    else:
                        provs_imp = sorted({f["PROVEEDOR"] for f in filas_imp if f["PROVEEDOR"]})
                        st.session_state.cola_nuevos_presupuesto.extend(filas_imp)
                        if sync_cat_excel:
                            cargar_catalogo_masivo([
                                {"insumo": f["INSUMO"], "unidad": f["UNIDAD"], "rubro": f["RUBRO"], "precio": f["PRECIO"]}
                                for f in filas_imp
                            ])
                            limpiar_caches_bd()
                        st.session_state["aviso_pres_en_sitio"] = (
                            f"Importadas {len(filas_imp)} fila(s) desde '{arch_pres_up.name}' "
                            f"({len(provs_imp)} proveedor(es): {', '.join(provs_imp) if provs_imp else 'Sin asignar'})."
                        )
                        st.session_state.mensaje_sap = f"Importadas {len(filas_imp)} filas de presupuesto"
                        st.rerun()
                except Exception as ex:
                    st.error(f"Error al importar Excel: {ex}")

    with tab_pegar_pres:
        st.caption("Pega filas copiadas desde Excel con `Ctrl + C` / `Ctrl + V` para depurarlas en la tabla inferior.")
        txt_pegar_p = st.text_area(
            "Pega aquí tus filas de presupuesto",
            placeholder="SHUGUR\t52\tDANPER\tF001-123\tAceite x 18lt\tbalde\t2\t95.00\t0.00",
            height=110,
            key="txt_pegar_pres_directo",
        )
        if st.button("Cargar filas pegadas a vista previa", type="primary", key="btn_pegar_pres_go"):
            filas_pg = _parsear_texto_presupuesto(
                txt_pegar_p,
                def_sem=semana_pres or "0",
                def_op=centro_costo_p,
                def_prov=proveedor_p,
                def_fac=numero_factura,
                def_estado=estado_pago,
                def_metodo=metodo_pago,
            )
            if not filas_pg:
                st.warning("Pega al menos una fila válida.")
            else:
                st.session_state.cola_nuevos_presupuesto.extend(filas_pg)
                st.session_state["aviso_pres_en_sitio"] = f"Añadidas {len(filas_pg)} fila(s) pegadas a la vista previa."
                st.session_state.mensaje_sap = f"Añadidas {len(filas_pg)} filas pegadas"
                st.rerun()

    with tab_ia_pres:
        archivo_subido = st.file_uploader("Sube foto o PDF de la factura", type=["png", "jpg", "jpeg", "pdf"], key="up_ia_factura_pres")
        if archivo_subido and st.button("Analizar factura con IA y transcribir ítems", type="primary"):
            mime = archivo_subido.type or "image/jpeg"
            try:
                with st.spinner("Analizando factura y cruzando con insumos históricos..."):
                    resultado = analizar_factura_con_ia(archivo_subido.getvalue(), mime, catalogo)

                if resultado.get("numero_factura"):
                    st.session_state.ia_factura_num = str(resultado["numero_factura"]).strip()
                if resultado.get("proveedor_detectado"):
                    st.session_state.ia_proveedor = registrar_proveedor_en_sesion(resultado["proveedor_detectado"])

                sem_ia_num = semana_pres or normalizar_semana(st.session_state.ia_semana) or "0"
                nuevos = []
                for it in resultado.get("items", []):
                    rubro_det = it.get("rubro_sugerido") if it.get("rubro_sugerido") in RUBROS else "Insumos menores"
                    cant = float(it.get("cantidad") or 1)
                    prec = float(it.get("precio") or 0)
                    desc = float(it.get("descuento") or 0)
                    nuevos.append(_normalizar_fila_presupuesto({
                        "SEM": sem_ia_num,
                        "OP": centro_costo_p,
                        "PROVEEDOR": proveedor_p or st.session_state.ia_proveedor or "",
                        "FACTURA": numero_factura.strip() or st.session_state.ia_factura_num or "",
                        "INSUMO": it.get("insumo", ""),
                        "UNIDAD": it.get("unidad", "und"),
                        "CANTIDAD": cant,
                        "PRECIO": prec,
                        "DESCUENTO": desc,
                        "RUBRO": rubro_det,
                        "ESTADO PAGO": estado_pago,
                        "MÉTODO PAGO": metodo_pago,
                    }))
                st.session_state.cola_nuevos_presupuesto.extend(nuevos)
                st.session_state.mensaje_sap = f"IA extrajo {len(nuevos)} ítems — revisa y edita en la vista previa"
                st.rerun()
            except Exception as e:
                st.session_state.mensaje_sap = "Error en análisis IA de factura"
                st.error(str(e))

    st.divider()
    st.subheader("3. Agregar ítem manual y depurar vista previa tipo Excel")

    if "ins_p_input_v4" not in st.session_state:
        st.session_state["ins_p_input_v4"] = ""
    if "und_p_input_v4" not in st.session_state:
        st.session_state["und_p_input_v4"] = "und"
    if "prec_p_input_v4" not in st.session_state:
        st.session_state["prec_p_input_v4"] = 0.0

    def _on_cambiar_insumo_lista_v4():
        elegido = (st.session_state.get("sel_ins_pres_v4") or "").strip()
        if elegido:
            st.session_state["ins_p_input_v4"] = elegido
            info = mapa_cat_pres.get(elegido, {})
            if info.get("unidad"):
                st.session_state["und_p_input_v4"] = str(info["unidad"])
            if info.get("ultimo_precio") is not None:
                st.session_state["prec_p_input_v4"] = float(info.get("ultimo_precio") or 0.0)

    def _agregar_item_presupuesto_v4(sem_val, op_val, prov_val, fac_val, est_val, met_val):
        nombre_efectivo = (
            (st.session_state.get("ins_p_input_v4") or "").strip()
            or (st.session_state.get("sel_ins_pres_v4") or "").strip()
        )
        if not nombre_efectivo:
            st.session_state["pres_aviso_v4"] = "Selecciona o escribe el nombre del insumo antes de añadir."
            return
        st.session_state["pres_aviso_v4"] = ""
        und_val = (st.session_state.get("und_p_input_v4") or "und").strip()
        cant_val = float(st.session_state.get("cant_p_input_v4") or 0.0)
        prec_val = float(st.session_state.get("prec_p_input_v4") or 0.0)
        desc_val = float(st.session_state.get("desc_p_input_v4") or 0.0)
        rub_val = st.session_state.get("rub_p_input_v4") or "Insumos menores"

        st.session_state.cola_nuevos_presupuesto.append(_normalizar_fila_presupuesto({
            "SEM": sem_val or "0",
            "OP": op_val,
            "PROVEEDOR": registrar_proveedor_en_sesion(prov_val),
            "FACTURA": (fac_val or "").strip(),
            "INSUMO": nombre_efectivo,
            "UNIDAD": und_val,
            "CANTIDAD": cant_val,
            "PRECIO": prec_val,
            "DESCUENTO": desc_val,
            "RUBRO": rub_val,
            "ESTADO PAGO": est_val,
            "MÉTODO PAGO": met_val,
        }))
        st.session_state["ins_p_input_v4"] = ""
        st.session_state["sel_ins_pres_v4"] = ""
        st.session_state["aviso_pres_en_sitio"] = f"Añadido a vista previa: {nombre_efectivo}"
        st.session_state.mensaje_sap = f"Ítem añadido al presupuesto: {nombre_efectivo}"

    r1, r2, r3, r4, r5, r6 = st.columns([2.5, 1.1, 1.1, 1.2, 1.2, 1.9])
    with r1:
        ins_lista_v4 = st.selectbox(
            "Seleccionar insumo de lista",
            [""] + nombres_cat_pres,
            key="sel_ins_pres_v4",
            on_change=_on_cambiar_insumo_lista_v4,
        )
        ins_p = st.text_input(
            "Insumo",
            placeholder="Escribe o selecciona insumo",
            key="ins_p_input_v4",
        )
    nombre_actual_preview = (ins_p or "").strip() or (ins_lista_v4 or "").strip()
    dato_hist = mapa_cat_pres.get(nombre_actual_preview, {})

    with r2:
        und_p = st.text_input("Unidad", key="und_p_input_v4")
    with r3:
        cant_p = st.number_input("Cantidad", min_value=0.0, value=1.0, step=0.5, key="cant_p_input_v4")
    with r4:
        prec_p = st.number_input("Precio", min_value=0.0, step=0.5, key="prec_p_input_v4")
    with r5:
        desc_p = st.number_input("Descuento", min_value=0.0, value=0.0, step=0.5, key="desc_p_input_v4")
    with r6:
        rub_def = dato_hist.get("rubro") if dato_hist.get("rubro") in RUBROS else "Verduras, frutas y tubérculos"
        rub_p = st.selectbox("Rubro", RUBROS, index=RUBROS.index(rub_def), key="rub_p_input_v4")
        eerr_p = obtener_eerr(rub_p)
        st.caption(f"Clasificación EERR: **{eerr_p}**")

    st.button(
        "Añadir ítem al presupuesto",
        type="primary",
        key="btn_add_pres_v4",
        on_click=_agregar_item_presupuesto_v4,
        args=(semana_pres, centro_costo_p, proveedor_p, numero_factura, estado_pago, metodo_pago),
    )

    if st.session_state.get("pres_aviso_v4"):
        st.warning(st.session_state["pres_aviso_v4"])
    if st.session_state.get("aviso_pres_en_sitio"):
        st.info(st.session_state["aviso_pres_en_sitio"])

    if st.session_state.cola_nuevos_presupuesto:
        st.session_state.items_presupuesto = _leer_presupuesto_fluido()
        st.session_state.cola_nuevos_presupuesto = []
        if EDITOR_PRES_KEY in st.session_state:
            del st.session_state[EDITOR_PRES_KEY]

    filas_pres_base = [
        _normalizar_fila_presupuesto(
            x,
            def_sem=semana_pres or "0",
            def_op=centro_costo_p,
            def_prov=proveedor_p,
            def_fac=numero_factura,
            def_estado=estado_pago,
            def_metodo=metodo_pago,
        )
        for x in st.session_state.items_presupuesto
        if str(x.get("INSUMO") or x.get("insumo") or "").strip()
    ]

    if filas_pres_base:
        provs_en_pres = sorted({f["PROVEEDOR"] for f in filas_pres_base if f["PROVEEDOR"]})
        filtro_prov_depura = st.selectbox(
            "Filtrar vista previa por proveedor para depurar",
            ["Todos"] + provs_en_pres,
            key="filtro_depura_prov_pres",
        )

        df_pres_tabla = pd.DataFrame(filas_pres_base)
        if filtro_prov_depura != "Todos":
            df_pres_mostrar = df_pres_tabla[df_pres_tabla["PROVEEDOR"] == filtro_prov_depura].copy()
        else:
            df_pres_mostrar = df_pres_tabla.copy()

        opciones_prov_ed = list(dict.fromkeys([""] + todos_proveedores + provs_en_pres))

        df_pres_edit = st.data_editor(
            df_pres_mostrar,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False),
                "SEM": st.column_config.TextColumn("SEM", required=True),
                "OP": st.column_config.SelectboxColumn("OP", options=CENTROS_COSTO, required=True),
                "PROVEEDOR": st.column_config.SelectboxColumn("PROVEEDOR", options=opciones_prov_ed, required=False),
                "FACTURA": st.column_config.TextColumn("FACTURA"),
                "INSUMO": st.column_config.TextColumn("INSUMO", required=True),
                "UNIDAD": st.column_config.TextColumn("UNIDAD", required=True),
                "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", min_value=0.0, step=0.5, format="%.3f"),
                "PRECIO": st.column_config.NumberColumn("PRECIO", min_value=0.0, step=0.1, format="%.2f"),
                "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", min_value=0.0, step=0.1, format="%.2f"),
                "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=RUBROS, required=True),
                "EERR": st.column_config.TextColumn("EERR", disabled=True),
                "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
            },
            key=EDITOR_PRES_KEY,
        )

        filas_actualizadas = []
        if isinstance(df_pres_edit, pd.DataFrame) and not df_pres_edit.empty:
            for _, r_e in df_pres_edit.iterrows():
                if bool(r_e.get("Eliminar", False)):
                    continue
                if not str(r_e.get("INSUMO") or "").strip():
                    continue
                filas_actualizadas.append(_normalizar_fila_presupuesto(r_e.to_dict()))

        if filtro_prov_depura != "Todos":
            otras_filas = [f for f in filas_pres_base if f["PROVEEDOR"] != filtro_prov_depura]
            filas_consolidadas = otras_filas + filas_actualizadas
        else:
            filas_consolidadas = filas_actualizadas

        st.session_state.items_presupuesto = filas_consolidadas

        b_p1, b_p2, b_p3 = st.columns([1.5, 1.6, 1.7])
        with b_p1:
            marcadas_pres = int(df_pres_edit["Eliminar"].fillna(False).astype(bool).sum()) if isinstance(df_pres_edit, pd.DataFrame) and "Eliminar" in df_pres_edit else 0
            if st.button(f"Quitar filas marcadas ({marcadas_pres})", disabled=(marcadas_pres == 0), use_container_width=True, key="btn_quitar_marcadas_pres"):
                st.session_state.items_presupuesto = filas_consolidadas
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                st.rerun()
        with b_p2:
            if st.button("Aplicar cabecera (SEM/OP/PROV/FAC) a filas", use_container_width=True, key="btn_aplicar_cab_pres"):
                aplicadas = []
                for f_item in filas_consolidadas:
                    copia = dict(f_item)
                    if semana_pres:
                        copia["SEM"] = semana_pres
                    if centro_costo_p:
                        copia["OP"] = centro_costo_p
                    if proveedor_p:
                        copia["PROVEEDOR"] = proveedor_p
                    if (numero_factura or "").strip():
                        copia["FACTURA"] = numero_factura.strip()
                    aplicadas.append(_normalizar_fila_presupuesto(copia))
                st.session_state.items_presupuesto = aplicadas
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                st.rerun()
        with b_p3:
            total_previa_pres = sum(x["TOTAL"] for x in filas_consolidadas)
            st.metric("Total vista previa", _fmt_soles(total_previa_pres))

        st.divider()
        st.subheader("4. Respaldo documental, Observaciones y Guardar en base central")

        tab_respaldo, tab_observaciones = st.tabs(["Documentos de respaldo", "Observaciones"])

        docs_subidos_actuales = {}
        with tab_respaldo:
            st.caption("Adjunta uno o varios archivos por documento (PDF, imagen o Excel) para respaldar la factura y exportarlos en el paquete detallado.")
            d_col1, d_col2, d_col3 = st.columns(3)
            with d_col1:
                f_oc = st.file_uploader(
                    "Orden de compra",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
                    accept_multiple_files=True,
                    key="doc_orden_compra",
                )
                f_comp = st.file_uploader(
                    "Comprobante de pago",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
                    accept_multiple_files=True,
                    key="doc_comprobante_pago",
                )
            with d_col2:
                f_cot = st.file_uploader(
                    "Cotización",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
                    accept_multiple_files=True,
                    key="doc_cotizacion",
                )
                f_guia = st.file_uploader(
                    "Guía",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
                    accept_multiple_files=True,
                    key="doc_guia",
                )
            with d_col3:
                f_vouch = st.file_uploader(
                    "Voucher",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
                    accept_multiple_files=True,
                    key="doc_voucher",
                )
                f_det = st.file_uploader(
                    "Detracción",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx", "xls"],
                    accept_multiple_files=True,
                    key="doc_detraccion",
                )

            mapa_uploads = {
                "orden_compra": f_oc,
                "cotizacion": f_cot,
                "voucher": f_vouch,
                "comprobante_pago": f_comp,
                "guia": f_guia,
                "detraccion": f_det,
            }
            estado_chips = []
            for clave, etiqueta in TIPOS_RESPALDO:
                lista_up = mapa_uploads.get(clave) or []
                docs_subidos_actuales[clave] = [
                    {"nombre": up.name, "bytes": up.getvalue()} for up in lista_up
                ]
                if lista_up:
                    estado_chips.append(f"**{etiqueta}**: {len(lista_up)} archivo(s)")
                else:
                    estado_chips.append(f"~~{etiqueta}~~")
            st.markdown("Checklist de respaldo: " + " &nbsp;|&nbsp; ".join(estado_chips))

        with tab_observaciones:
            st.caption("Registra notas, descuentos, incidencias de entrega o comentarios que acompañarán este presupuesto.")
            obs_pres = st.text_area(
                "Observaciones del presupuesto",
                value=st.session_state.observaciones_presupuesto,
                placeholder="Ej. Incluye descuento comercial, factura sujeta a detracción, entrega en almacén central...",
                height=110,
                key="txt_obs_presupuesto",
            )
            st.session_state.observaciones_presupuesto = obs_pres

        resumen_respaldo_actual = _construir_resumen_respaldo(docs_subidos_actuales)
        observaciones_pres_actual = st.session_state.observaciones_presupuesto.strip()

        pg_col, pl_col = st.columns([2, 1])
        with pg_col:
            if st.button("Guardar presupuesto y respaldo en base central", type="primary", use_container_width=True):
                filas_a_guardar = []
                sem_grupo = semana_pres or "0"
                prov_grupo = registrar_proveedor_en_sesion(proveedor_p)
                fac_grupo = (numero_factura or "").strip()

                for f_item in filas_consolidadas:
                    rub_actual = f_item["RUBRO"] if f_item["RUBRO"] in RUBROS else "Insumos menores"
                    sem_final = normalizar_semana(f_item.get("SEM")) or sem_grupo
                    prov_final = registrar_proveedor_en_sesion(f_item.get("PROVEEDOR") or prov_grupo or "")
                    fac_final = str(f_item.get("FACTURA") or fac_grupo or "").strip()
                    op_final = _normalizar_op_valor(f_item.get("OP"), centro_costo_p)
                    est_final = f_item.get("ESTADO PAGO") if f_item.get("ESTADO PAGO") in ESTADOS_PAGO else estado_pago
                    met_final = "" if est_final == "Pendiente" else (f_item.get("MÉTODO PAGO") or metodo_pago)

                    if not sem_grupo and sem_final:
                        sem_grupo = sem_final
                    if not prov_grupo and prov_final:
                        prov_grupo = prov_final
                    if not fac_grupo and fac_final:
                        fac_grupo = fac_final

                    filas_a_guardar.append({
                        "semana_abastece": sem_final,
                        "fecha_pedido": fecha_pedido_p,
                        "fecha_pago": fecha_pago_p if est_final == "Cancelado" else None,
                        "estado_pago": est_final,
                        "metodo_pago": met_final,
                        "numero_factura": fac_final,
                        "centro_costo": op_final,
                        "rubro": rub_actual,
                        "proveedor": prov_final,
                        "insumo": str(f_item["INSUMO"]).strip(),
                        "unidad": str(f_item["UNIDAD"]).strip(),
                        "cantidad": f_item.get("CANTIDAD"),
                        "precio": f_item.get("PRECIO"),
                        "descuento": f_item.get("DESCUENTO") or 0,
                        "archivo_factura_url": archivo_subido.name if archivo_subido else None,
                        "documentos_respaldo": resumen_respaldo_actual,
                    })

                try:
                    guardar_presupuesto_filas(filas_a_guardar)

                    if any(docs_subidos_actuales.values()) or observaciones_pres_actual:
                        st.session_state.respaldos_guardados.append({
                            "semana": sem_grupo,
                            "centro_costo": centro_costo_p,
                            "proveedor": prov_grupo,
                            "numero_factura": fac_grupo,
                            "fecha_registro": str(date.today()),
                            "observaciones": observaciones_pres_actual,
                            "docs": docs_subidos_actuales,
                            "resumen": resumen_respaldo_actual,
                        })

                    limpiar_caches_bd()
                    _limpiar_presupuesto_total()
                    st.session_state.mensaje_sap = "Presupuesto, respaldo y observaciones guardados"
                    st.success("Presupuesto guardado con su respaldo documental y observaciones.")
                    st.rerun()
                except Exception as e:
                    st.session_state.mensaje_sap = "Error al guardar presupuesto en base de datos"
                    st.error(str(e))
        with pl_col:
            if st.button("Limpiar presupuesto", use_container_width=True):
                _limpiar_presupuesto_total()
                st.session_state.mensaje_sap = "Lista de presupuesto limpiada"
                st.rerun()


# ==========================================
# MÓDULO 3: PANEL TIPO EXCEL (SEMANA / OP / PROVEEDOR / INSUMO)
# ==========================================
elif modulo == "Panel Excel (Semana / Fundo / Proveedor)":
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached())
    semanas_bd = get_semanas_cached()
    catalogo_panel = get_catalogo_cached()
    insumos_panel_lista = sorted({c["insumo"] for c in catalogo_panel if c.get("insumo")})

    st.subheader("Panel de monitoreo tipo Excel — Vista previa editable y exportación con fórmulas")

    f1, f2, f3, f4, f5 = st.columns(5)
    with f1:
        f_sem = st.selectbox("SEM", ["Todas"] + semanas_bd)
    with f2:
        f_cc = st.selectbox("OP / Centro de costo", ["Todos"] + CENTROS_COSTO)
    with f3:
        f_prov = st.selectbox("Proveedor", ["Todos"] + todos_proveedores)
    with f4:
        f_mp = st.selectbox("Método de pago", ["Todos", "Sin asignar"] + METODOS_PAGO)
    with f5:
        f_ep = st.selectbox("Estado de pago", ["Todos"] + ESTADOS_PAGO)

    g1, g2, g3 = st.columns([2.2, 1.5, 1.3])
    with g1:
        f_ins_sel = st.selectbox("Insumo (lista)", ["Todos"] + insumos_panel_lista)
    with g2:
        f_ins_txt = st.text_input("Buscar insumo o factura", placeholder="Ej. Huevos, E001-21...")
    with g3:
        f_rubro = st.selectbox("Rubro", ["Todos"] + RUBROS)

    mp_filtro = "" if f_mp == "Sin asignar" else f_mp
    registros = get_presupuestos_cached(
        semana=f_sem,
        proveedor=f_prov,
        centro_costo=f_cc,
        metodo_pago=mp_filtro,
        estado_pago=f_ep,
    )

    df_reg = pd.DataFrame()
    if registros:
        df_reg = pd.DataFrame(registros)
        df_reg["SEM"] = df_reg["semana_abastece"].apply(normalizar_semana)
        df_reg["OP"] = df_reg["centro_costo"].apply(lambda x: _normalizar_op_valor(x, ""))
        df_reg["PROVEEDOR"] = df_reg["proveedor"].apply(_normalizar_nombre_proveedor)
        df_reg["FACTURA"] = df_reg["numero_factura"].fillna("")
        df_reg["metodo_pago"] = df_reg["metodo_pago"].fillna("")

        if f_ins_sel != "Todos":
            df_reg = df_reg[df_reg["insumo"].astype(str).str.lower() == f_ins_sel.lower()]
        if f_ins_txt.strip():
            q = f_ins_txt.strip().lower()
            df_reg = df_reg[
                df_reg["insumo"].astype(str).str.lower().str.contains(q, na=False)
                | df_reg["FACTURA"].astype(str).str.lower().str.contains(q, na=False)
                | df_reg["PROVEEDOR"].astype(str).str.lower().str.contains(q, na=False)
            ]
        if f_rubro != "Todos":
            df_reg = df_reg[df_reg["rubro"].astype(str) == f_rubro]

    if not df_reg.empty:
        df_fusionado = _construir_df_fusionado(df_reg)
        df_editable_panel = df_fusionado.drop(columns=["ID"], errors="ignore").copy()

        st.markdown("**Vista previa editable tipo Excel (llena `NÚMERO DE FACTURA`, `CANT`, `PRECIO`, `RUBRO`, `ESTADO PAGO` o `MÉTODO PAGO` y guarda)**")
        df_panel_edit = st.data_editor(
            df_editable_panel,
            num_rows="fixed",
            use_container_width=True,
            hide_index=True,
            column_config={
                "SEM": st.column_config.TextColumn("SEM", required=True),
                "OP": st.column_config.SelectboxColumn("OP", options=CENTROS_COSTO, required=True),
                "PROVEEDOR": st.column_config.SelectboxColumn("PROVEEDOR", options=list(dict.fromkeys(todos_proveedores + df_editable_panel["PROVEEDOR"].tolist())), required=True),
                "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=RUBROS, required=True),
                "Insumo": st.column_config.TextColumn("Insumo", required=True),
                "UM": st.column_config.TextColumn("UM", required=True),
                "CANT": st.column_config.NumberColumn("CANT", min_value=0.0, step=0.5, format="%.2f"),
                "PRECIO": st.column_config.NumberColumn("PRECIO", min_value=0.0, step=0.1, format="%.2f"),
                "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", min_value=0.0, step=0.1, format="%.2f"),
                "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                "NÚMERO DE FACTURA": st.column_config.TextColumn("NÚMERO DE FACTURA"),
                "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
                "EERR": st.column_config.TextColumn("EERR", disabled=True),
            },
            key=EDITOR_PANEL_KEY,
        )

        # Recalcular TOTAL = CANT * PRECIO y EERR en vivo en la vista previa
        df_panel_calc = df_panel_edit.copy()
        df_panel_calc["CANT"] = pd.to_numeric(df_panel_calc["CANT"], errors="coerce").fillna(0.0)
        df_panel_calc["PRECIO"] = pd.to_numeric(df_panel_calc["PRECIO"], errors="coerce").fillna(0.0)
        df_panel_calc["DESCUENTO"] = pd.to_numeric(df_panel_calc["DESCUENTO"], errors="coerce").fillna(0.0)
        df_panel_calc["TOTAL"] = (df_panel_calc["CANT"] * df_panel_calc["PRECIO"]).round(2)
        df_panel_calc["EERR"] = df_panel_calc["RUBRO"].apply(obtener_eerr)

        m1, m2, m3, m4 = st.columns(4)
        total_general = float(df_panel_calc["TOTAL"].sum())
        total_pendiente = float(df_panel_calc[df_panel_calc["ESTADO PAGO"] == "Pendiente"]["TOTAL"].sum())
        total_cancelado = float(df_panel_calc[df_panel_calc["ESTADO PAGO"] == "Cancelado"]["TOTAL"].sum())
        with m1:
            st.metric("Ítems en vista", len(df_panel_calc))
        with m2:
            st.metric("Total filtrado", _fmt_soles(total_general))
        with m3:
            st.metric("Cancelado", _fmt_soles(total_cancelado))
        with m4:
            st.metric("Pendiente", _fmt_soles(total_pendiente))

        if st.button("Guardar cambios de la vista previa en base de datos", type="primary", key="btn_guardar_cambios_panel"):
            try:
                ids_originales = df_fusionado["ID"].tolist()
                filas_reemplazo = []
                for idx_r, r_ed in df_panel_calc.iterrows():
                    orig_row = df_reg.iloc[idx_r] if idx_r < len(df_reg) else {}
                    est_v = str(r_ed.get("ESTADO PAGO") or "Pendiente").strip()
                    met_v = "" if est_v == "Pendiente" else str(r_ed.get("MÉTODO PAGO") or "").strip()
                    rub_v = str(r_ed.get("RUBRO") or "Insumos menores").strip()
                    filas_reemplazo.append({
                        "semana_abastece": normalizar_semana(r_ed.get("SEM")) or "0",
                        "fecha_pedido": orig_row.get("fecha_pedido") if isinstance(orig_row, dict) else getattr(orig_row, "fecha_pedido", date.today()),
                        "fecha_pago": orig_row.get("fecha_pago") if isinstance(orig_row, dict) else getattr(orig_row, "fecha_pago", None),
                        "estado_pago": est_v,
                        "metodo_pago": met_v,
                        "numero_factura": str(r_ed.get("NÚMERO DE FACTURA") or "").strip(),
                        "centro_costo": _normalizar_op_valor(r_ed.get("OP"), "ACP"),
                        "rubro": rub_v,
                        "proveedor": _normalizar_nombre_proveedor(r_ed.get("PROVEEDOR")),
                        "insumo": str(r_ed.get("Insumo") or "").strip(),
                        "unidad": str(r_ed.get("UM") or "und").strip() or "und",
                        "cantidad": float(r_ed.get("CANT") or 0.0),
                        "precio": float(r_ed.get("PRECIO") or 0.0),
                        "descuento": float(r_ed.get("DESCUENTO") or 0.0),
                        "archivo_factura_url": orig_row.get("archivo_factura_url") if isinstance(orig_row, dict) else getattr(orig_row, "archivo_factura_url", None),
                        "documentos_respaldo": orig_row.get("documentos_respaldo") if isinstance(orig_row, dict) else getattr(orig_row, "documentos_respaldo", None),
                    })

                for id_ant in ids_originales:
                    if int(id_ant) > 0:
                        eliminar_presupuesto_por_id(int(id_ant))
                guardar_presupuesto_filas(filas_reemplazo)
                limpiar_caches_bd()
                if EDITOR_PANEL_KEY in st.session_state:
                    del st.session_state[EDITOR_PANEL_KEY]
                st.session_state.mensaje_sap = f"Guardados {len(filas_reemplazo)} registro(s) actualizados desde el panel"
                st.success("Cambios guardados correctamente en la base de datos.")
                st.rerun()
            except Exception as ex:
                st.error(f"No se pudieron guardar los cambios: {ex}")

        st.markdown("**Vista previa fusionada con colores (Coral/Celeste + Verde FOSSO)**")
        st.dataframe(
            _estilizar_vista_previa_fusionada(df_panel_calc),
            use_container_width=True,
            hide_index=True,
        )

        st.info(
            f"**Total filtrado (`=SUBTOTAL(9, TOTAL)`):** {_fmt_soles(total_general)}  |  "
            f"**Registros filtrados (`=SUBTOTAL(3, Insumo)`):** {len(df_panel_calc)}"
        )

        resumen_rubro = (
            df_panel_calc.groupby("RUBRO", as_index=False)
            .agg(ITEMS=("Insumo", "count"), TOTAL_RUBRO=("TOTAL", "sum"))
            .assign(
                **{
                    "Fórmula SUMIFS (Excel)": lambda d: d["RUBRO"].apply(
                        lambda r: f'=SUMIFS(J:J, D:D, "{r}")'
                    )
                }
            )
        )
        st.markdown("**Resumen por Rubro (con fórmula SUMIFS)**")
        st.dataframe(
            resumen_rubro.style.format({"TOTAL_RUBRO": "S/ {:,.2f}"}),
            use_container_width=True,
            hide_index=True,
        )

        with st.expander("Actualizar estado de pago y método de pago"):
            ids_disp = df_reg["id"].tolist()
            id_sel = st.selectbox("ID de registro", ids_disp)
            fila_actual = df_reg[df_reg["id"] == id_sel].iloc[0]

            c_est, c_met, c_fec = st.columns(3)
            with c_est:
                idx_est = ESTADOS_PAGO.index(fila_actual["estado_pago"]) if fila_actual["estado_pago"] in ESTADOS_PAGO else 1
                nuevo_est = st.selectbox("Estado de pago", ESTADOS_PAGO, index=idx_est)
            with c_met:
                if nuevo_est == "Pendiente":
                    st.caption("Pendiente: método de pago queda vacío.")
                    nuevo_met = ""
                else:
                    met_act = fila_actual["metodo_pago"]
                    idx_met = METODOS_PAGO.index(met_act) if met_act in METODOS_PAGO else 0
                    nuevo_met = st.selectbox("Método de pago", METODOS_PAGO, index=idx_met)
            with c_fec:
                nueva_fp = st.date_input("Fecha de pago (si es Cancelado)", value=date.today(), key="fp_upd_panel")

            if st.button("Guardar cambio de pago", type="primary"):
                actualizar_pago_presupuesto_bd(int(id_sel), nuevo_est, nuevo_met, nueva_fp)
                limpiar_caches_bd()
                st.session_state.mensaje_sap = f"Pago actualizado para ID {id_sel}: {nuevo_est}"
                st.success("Estado y método de pago actualizados.")
                st.rerun()

        with st.expander("Eliminar registro, lista/semana o proveedor (con confirmación)"):
            tab_del1, tab_del2, tab_del3 = st.tabs([
                "Eliminar fila / registro",
                "Eliminar lista / semana",
                "Eliminar proveedor",
            ])

            with tab_del1:
                ids_disp = df_reg["id"].tolist()
                id_del = st.selectbox("Selecciona el ID de presupuesto a eliminar", ids_disp, key="del_id_pres")
                conf_id = st.checkbox("Confirmo eliminar este registro permanentemente", key="conf_del_id")
                if st.button("Eliminar registro", key="btn_del_id"):
                    if conf_id:
                        eliminar_presupuesto_por_id(int(id_del))
                        limpiar_caches_bd()
                        st.session_state.mensaje_sap = f"Registro de presupuesto #{id_del} eliminado"
                        st.success(f"Registro #{id_del} eliminado.")
                        st.rerun()
                    else:
                        st.warning("Marca la casilla de confirmación primero.")

            with tab_del2:
                sem_del = st.selectbox("SEM a eliminar", semanas_bd if semanas_bd else ["0"], key="del_sem_lista")
                prov_sem_del = st.selectbox("Alcance de proveedor", ["Todos"] + todos_proveedores, key="del_prov_sem")
                conf_sem = st.checkbox("Confirmo eliminar toda esta lista / semana filtrada", key="conf_del_sem")
                if st.button("Eliminar lista / semana", type="primary", key="btn_del_sem"):
                    if conf_sem:
                        eliminar_presupuestos_por_semana(normalizar_semana(sem_del), prov_sem_del)
                        limpiar_caches_bd()
                        st.session_state.mensaje_sap = f"Lista eliminada: SEM {sem_del} ({prov_sem_del})"
                        st.success("Lista / semana eliminada de la base de datos.")
                        st.rerun()
                    else:
                        st.warning("Marca la casilla de confirmación primero.")

            with tab_del3:
                prov_a_borrar = st.selectbox("Proveedor a eliminar", todos_proveedores, key="del_prov_sel")
                borrar_hist_prov = st.checkbox("Borrar también sus órdenes de pedido y presupuestos registrados", key="conf_del_prov_hist")
                conf_prov = st.checkbox(f"Confirmo eliminar a '{prov_a_borrar}'", key="conf_del_prov")
                if st.button("Eliminar proveedor", key="btn_del_prov"):
                    if conf_prov:
                        eliminar_proveedor_bd(prov_a_borrar, eliminar_registros=borrar_hist_prov)
                        limpiar_caches_bd()
                        st.session_state.mensaje_sap = f"Proveedor {prov_a_borrar} eliminado"
                        st.success(f"Proveedor **{prov_a_borrar}** eliminado.")
                        st.rerun()
                    else:
                        st.warning("Marca la casilla de confirmación primero.")

        rubro_export = str(df_reg["rubro"].iloc[0]).upper() if "rubro" in df_reg and not df_reg.empty else "PRESUPUESTO"
        col_prov_export = f_prov if f_prov != "Todos" else "PROVEEDOR"

        df_export_ren = df_reg.copy()
        df_export_ren["SEM"] = df_panel_calc["SEM"].values
        df_export_ren["OP"] = df_panel_calc["OP"].values
        df_export_ren["FACTURA"] = df_panel_calc["NÚMERO DE FACTURA"].values
        df_export_ren["insumo"] = df_panel_calc["Insumo"].values
        df_export_ren["unidad"] = df_panel_calc["UM"].values
        df_export_ren["cantidad"] = df_panel_calc["CANT"].values
        df_export_ren["precio"] = df_panel_calc["PRECIO"].values
        df_export_ren["descuento"] = df_panel_calc["DESCUENTO"].values
        df_export_ren["rubro"] = df_panel_calc["RUBRO"].values
        df_export_ren["estado_pago"] = df_panel_calc["ESTADO PAGO"].values
        df_export_ren["metodo_pago"] = df_panel_calc["MÉTODO PAGO"].values

        subtitulo_panel = f"SEM: {f_sem} | OP: {f_cc} | PROVEEDOR: {f_prov} | RUBRO: {f_rubro}"
        excel_fusionado_bytes = _exportar_excel_fusionado_con_formulas(
            df_fusionado=df_panel_calc,
            subtitulo=subtitulo_panel,
            logo_path=LOGO_PATH,
        )
        excel_formato_fosso = presupuesto_a_excel_formato_fosso(
            df_presupuesto=df_export_ren,
            rubro_titulo=rubro_export,
            proveedor_titulo=col_prov_export,
            sheet_name="Presupuesto_FOSSO",
        )
        nombre_det_xlsx = f"reporte_presupuesto_fosso_{f_cc}_{col_prov_export}_sem{f_sem}".replace(" ", "_") + ".xlsx"
        excel_detallado_bytes = _excel_detallado_con_respaldo_bytes(
            df_reg=df_export_ren,
            respaldos_guardados=st.session_state.respaldos_guardados,
            f_sem=f_sem,
            f_cc=f_cc,
            f_prov=f_prov,
        )
        zip_paquete_bytes = _zip_excel_y_adjuntos_bytes(
            excel_bytes=excel_detallado_bytes,
            nombre_excel=nombre_det_xlsx,
            respaldos_guardados=st.session_state.respaldos_guardados,
            f_sem=f_sem,
            f_cc=f_cc,
            f_prov=f_prov,
        )

        st.markdown("**Exportación de presupuesto y respaldo documental**")
        e1, e2, e3 = st.columns(3)
        with e1:
            st.download_button(
                "Excel Fusionado con Fórmulas (.xlsx)",
                data=excel_fusionado_bytes,
                file_name=f"Presupuesto_Fusionado_{f_cc}_{col_prov_export}_sem{f_sem}".replace(" ", "_") + ".xlsx",
                mime=EXCEL_MIME,
                type="primary",
                use_container_width=True,
            )
        with e2:
            st.download_button(
                "Excel detallado + respaldo (.xlsx)",
                data=excel_detallado_bytes,
                file_name=nombre_det_xlsx,
                mime=EXCEL_MIME,
                use_container_width=True,
            )
        with e3:
            st.download_button(
                "Paquete ZIP (Excel + adjuntos)",
                data=zip_paquete_bytes,
                file_name=f"expediente_respaldo_{f_cc}_{col_prov_export}_sem{f_sem}".replace(" ", "_") + ".zip",
                mime="application/zip",
                use_container_width=True,
            )

        e4, e5 = st.columns(2)
        with e4:
            st.download_button(
                "Descargar Excel formato FOSSO (.xlsx)",
                data=excel_formato_fosso,
                file_name=f"presupuesto_{f_cc}_{col_prov_export}_sem{f_sem}".replace(" ", "_") + ".xlsx",
                mime=EXCEL_MIME,
                use_container_width=True,
            )
        with e5:
            st.download_button(
                "Exportar presupuestos a PDF (.pdf)",
                data=tabla_a_pdf_bytes(
                    "Reporte de presupuestos - FOSSO",
                    subtitulo_panel,
                    df_panel_calc,
                    True,
                    LOGO_PATH,
                ),
                file_name="presupuestos_fosso.pdf",
                use_container_width=True,
            )
    else:
        st.info("No hay presupuestos registrados con ese filtro.")
