import hashlib
import io
import os
import re
import zipfile
from datetime import date
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill
import streamlit as st

from db import (
    PROVEEDORES_MAESTROS,
    CENTROS_COSTO,
    METODOS_PAGO,
    ESTADOS_PAGO,
    normalizar_semana,
    obtener_eerr,
    obtener_rubros_actuales,
    registrar_nuevo_rubro,
    obtener_proveedores_verduras,
    obtener_memoria_predictiva,
    obtener_catalogo as _obtener_catalogo_bd,
    obtener_proveedores_pedidos as _obtener_proveedores_bd,
    registrar_proveedor_en_sesion,
    guardar_orden_pedido,
    consultar_historial_ordenes,
    actualizar_historial_orden,
    obtener_pendientes_orden_para_presupuesto,
    marcar_pendientes_presupuesto_completados,
    guardar_presupuesto_filas,
    consultar_presupuestos as _consultar_presupuestos_bd,
    obtener_semanas_presupuestos as _obtener_semanas_bd,
    eliminar_presupuesto_por_id,
)
from ia_factura import analizar_factura_con_ia
from exportadores import (
    EXCEL_MIME,
    presupuesto_a_excel_formato_fosso,
)

TIPOS_EVIDENCIA = [
    ("factura", "Factura"),
    ("boleta", "Boleta"),
    ("detraccion", "Detracción"),
    ("guia", "Guía"),
    ("cotizacion", "Cotización"),
    ("voucher", "Voucher"),
]

EDITOR_PEDIDO_KEY = "editor_pedido_fijo"
EDITOR_PRES_KEY = "editor_presupuesto_fluido"
EDITOR_PANEL_KEY = "editor_panel_fusionado"
CARPETA_EVIDENCIAS_LOCAL = "evidencias_erp"


def _normalizar_nombre_proveedor(nombre: str) -> str:
    txt = str(nombre or "").strip()
    if not txt or txt.lower() == "nan":
        return ""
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


def _crear_proveedor_y_limpiar(key_input: str, key_aviso: str, es_verdura: bool = False):
    nuevo = registrar_proveedor_en_sesion(st.session_state.get(key_input, ""), es_verdura=es_verdura)
    if not nuevo:
        st.session_state[key_aviso] = "Escribe un nombre válido."
        return
    st.session_state[key_input] = ""
    tipo_txt = "proveedor de verduras" if es_verdura else "proveedor"
    st.session_state[key_aviso] = f"{tipo_txt.capitalize()} '{nuevo}' añadido."
    st.session_state.mensaje_sap = f"Creado {tipo_txt}: {nuevo}"


def _sanitizar_semana_key(key_name: str):
    actual = st.session_state.get(key_name, "")
    limpio = normalizar_semana(actual)
    if actual != limpio:
        st.session_state[key_name] = limpio


def _parsear_cantidad_coma_excel(valor, decimales: int = 2) -> float:
    """
    Maneja decimales igual que Excel y evita el bug de 1.9800000000000002 -> 19800000000000002:
    - Si es número real (int/float), lo redondea directo.
    - Si tiene ',' y '.' (ej. '1.651,00' o '1,651.00'), el último separador es el decimal.
    - Si solo tiene ',' (ej. '1,98'), la coma es decimal.
    - Si solo tiene '.' (ej. '1.9800000000000002' o '4.4'), el punto es decimal.
    - Siempre redondea a `decimales` (por defecto 2).
    """
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        if pd.isna(valor):
            return 0.0
        return round(float(valor), decimales)

    txt = str(valor).replace("\xa0", " ").strip()
    if not txt or txt.lower() in {"nan", "none", "-"}:
        return 0.0

    negativo = False
    if txt.startswith("(") and txt.endswith(")"):
        negativo = True
        txt = txt[1:-1].strip()
    elif txt.startswith("-"):
        negativo = True
        txt = txt[1:].strip()

    txt = re.sub(r"S/\s*", "", txt, flags=re.IGNORECASE).replace(" ", "")

    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")
    elif "." in txt:
        if txt.count(".") > 1:
            txt = txt.replace(".", "")

    try:
        num = float(txt)
        num = -abs(num) if negativo else num
        return round(num, decimales)
    except ValueError:
        return 0.0


def _fmt_numero_excel(val, decimales: int = 2) -> str:
    """Formatea números como Excel: punto para miles y coma para decimales."""
    n = round(float(val or 0.0), decimales)
    signo = "-" if n < 0 else ""
    base = f"{abs(n):,.{decimales}f}"
    return signo + base.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_soles(val) -> str:
    return f"S/ {_fmt_numero_excel(val, 2)}"


def _separar_factura_y_observacion(valor_fac: str) -> tuple[str, str]:
    txt = str(valor_fac or "").strip()
    if not txt or txt.lower() == "nan":
        return "", ""
    es_comprobante = bool(re.fullmatch(r"[FEBTfe0-9]{1,4}\s*-\s*\d{1,10}", txt))
    if es_comprobante:
        return re.sub(r"\s+", "", txt.upper()), ""
    m = re.search(r"\b([FEBTfe0-9]{1,4}-\d{1,10})\b", txt)
    if m and len(txt) > len(m.group(1)) + 2:
        fac = m.group(1).upper()
        obs = (txt[:m.start()] + txt[m.end():]).strip(" -|/;,")
        return fac, obs
    return "", txt


def _mapear_rubro_migracion(rubro_raw: str, rubros_act: list[str]) -> str:
    limpio = str(rubro_raw or "").strip()
    clave = limpio.lower()
    if not clave or clave == "nan":
        return "Insumos menores"
    if clave in {"abarrotes", "menestras", "menestra", "abarrote"}:
        return "Insumos menores"
    if clave in {"huevo", "huevos"}:
        return "Huevos"
    if clave in {"gas", "gas cocina"}:
        return "Gas"
    if clave == "gas de cocina":
        return "Gas de cocina"
    if clave in {"gastos logisticos", "gastos logísticos", "flete"}:
        return "Gastos logísticos"
    if limpio in rubros_act:
        return limpio
    return "Insumos menores"


def _es_columna_insumo(txt: str) -> bool:
    return txt.strip().lower() in {
        "insumo", "insumos", "producto", "productos", "detalle", "descripcion", "descripción",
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


def _formato_variacion_precio(precio_actual: float, precio_anterior: float) -> str:
    if precio_anterior <= 0 or precio_actual <= 0:
        return "Sin base"
    diff = precio_actual - precio_anterior
    pct = (diff / precio_anterior) * 100.0
    signo = "+" if diff >= 0 else "-"
    return f"({signo}S/ {_fmt_numero_excel(abs(diff), 2)} | {signo}{_fmt_numero_excel(abs(pct), 1)}%)"


def _hash_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:16]


def _construir_resumen_evidencias(evidencias_dict: dict) -> str:
    partes = []
    for clave, etiqueta in TIPOS_EVIDENCIA:
        archivos = evidencias_dict.get(clave) or []
        if archivos:
            nombres = ", ".join(a["nombre"] for a in archivos)
            partes.append(f"{etiqueta}: {nombres}")
    return " | ".join(partes) if partes else "Sin evidencias adjuntas"


def _comprimir_evidencias_zip(evidencias_dict: dict, excel_bytes: bytes | None = None, nombre_excel: str = "Presupuesto.xlsx") -> bytes:
    buf = io.BytesIO()
    hashes_vistos = set()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        if excel_bytes:
            zf.writestr(nombre_excel, excel_bytes)
        for clave, etiqueta in TIPOS_EVIDENCIA:
            carpeta = etiqueta.replace("/", "_").replace(" ", "_")
            for arch in evidencias_dict.get(clave) or []:
                raw = arch.get("bytes")
                if not raw:
                    continue
                h = arch.get("sha256") or _hash_bytes(raw)
                if h in hashes_vistos:
                    continue
                hashes_vistos.add(h)
                nombre_limpio = os.path.basename(arch.get("nombre") or "evidencia")
                zf.writestr(f"evidencias/{carpeta}/{nombre_limpio}", raw)
    return buf.getvalue()


def _archivar_evidencias_en_memoria_erp(
    semana: str,
    centro_costo: str,
    proveedor: str,
    numero_factura: str,
    evidencias_dict: dict,
    observaciones: str = "",
) -> dict:
    ev_compacta = {}
    total_archivos = 0
    bytes_originales = 0
    for clave, _ in TIPOS_EVIDENCIA:
        vistos = set()
        lista_limpia = []
        for a in evidencias_dict.get(clave) or []:
            raw = a.get("bytes")
            if not raw:
                continue
            h = a.get("sha256") or _hash_bytes(raw)
            if h in vistos:
                continue
            vistos.add(h)
            lista_limpia.append({"nombre": a["nombre"], "sha256": h, "bytes": raw})
            total_archivos += 1
            bytes_originales += len(raw)
        ev_compacta[clave] = lista_limpia

    zip_bytes = _comprimir_evidencias_zip(ev_compacta)
    zip_hash = _hash_bytes(zip_bytes)

    ruta_local = None
    try:
        os.makedirs(CARPETA_EVIDENCIAS_LOCAL, exist_ok=True)
        nombre_archivo = f"SEM{normalizar_semana(semana) or '0'}_{centro_costo}_{zip_hash}.zip"
        ruta_cand = os.path.join(CARPETA_EVIDENCIAS_LOCAL, nombre_archivo)
        if not os.path.exists(ruta_cand):
            with open(ruta_cand, "wb") as f:
                f.write(zip_bytes)
        ruta_local = ruta_cand
    except Exception:
        ruta_local = None

    registro = {
        "id_paquete": zip_hash,
        "semana": normalizar_semana(semana) or "0",
        "centro_costo": centro_costo,
        "proveedor": proveedor or "VARIOS",
        "numero_factura": numero_factura or "",
        "fecha_archivo": str(date.today()),
        "observaciones": observaciones or "",
        "resumen": _construir_resumen_evidencias(ev_compacta),
        "cantidad_archivos": total_archivos,
        "kb_originales": round(bytes_originales / 1024, 1),
        "kb_comprimidos": round(len(zip_bytes) / 1024, 1),
        "zip_bytes": zip_bytes,
        "ruta_local": ruta_local,
    }

    archivo_erp = st.session_state.setdefault("archivo_evidencias_erp", [])
    if not any(x.get("id_paquete") == zip_hash for x in archivo_erp):
        archivo_erp.append(registro)
    return registro


def _normalizar_fila_presupuesto(
    raw: dict,
    def_sem="0",
    def_op="ACP",
    def_prov="",
    def_fac="",
    def_estado="Pendiente",
    def_metodo="",
    rubros_act: list[str] | None = None,
    registrar_prov: bool = True,
) -> dict:
    if rubros_act is None:
        rubros_act = obtener_rubros_actuales()
    sem = (
        normalizar_semana(raw.get("SEM") or raw.get("semana_abastece") or raw.get("semana"))
        or normalizar_semana(def_sem)
        or "0"
    )
    op = _normalizar_op_valor(raw.get("OP") or raw.get("centro_costo") or raw.get("fundo"), def_op) or CENTROS_COSTO[0]
    prov_raw = raw.get("PROVEEDOR") if "PROVEEDOR" in raw else raw.get("proveedor", def_prov)
    prov = _normalizar_nombre_proveedor(prov_raw)
    if prov and registrar_prov:
        registrar_proveedor_en_sesion(prov)

    fac_raw = raw.get("FACTURA") if "FACTURA" in raw else (
        raw.get("NÚMERO DE FACTURA") if "NÚMERO DE FACTURA" in raw else raw.get("numero_factura", def_fac)
    )
    fac, obs_extra = _separar_factura_y_observacion(fac_raw)
    obs_raw = str(raw.get("OBSERVACIONES") or raw.get("observaciones") or "").strip()
    obs = " | ".join([p for p in [obs_raw, obs_extra] if p])

    ins = str(raw.get("INSUMO") or raw.get("Insumo") or raw.get("insumo") or "").strip()
    und = str(raw.get("UNIDAD") or raw.get("UM") or raw.get("unidad") or "und").strip() or "und"
    cant = max(0.0, _parsear_cantidad_coma_excel(
        raw.get("CANTIDAD") if "CANTIDAD" in raw else (raw.get("CANT") if "CANT" in raw else raw.get("cantidad", 1.0)),
        decimales=2,
    ))
    prec = max(0.0, _parsear_cantidad_coma_excel(
        raw.get("PRECIO") if "PRECIO" in raw else raw.get("precio", 0.0),
        decimales=2,
    ))
    desc = max(0.0, _parsear_cantidad_coma_excel(
        raw.get("DESCUENTO") if "DESCUENTO" in raw else raw.get("descuento", 0.0),
        decimales=2,
    ))

    rub_raw = str(raw.get("RUBRO") or raw.get("rubro") or "Insumos menores").strip()
    rub = _mapear_rubro_migracion(rub_raw, rubros_act)
    eerr = obtener_eerr(rub)

    est_raw = str(raw.get("ESTADO PAGO") or raw.get("estado_pago") or def_estado or "Pendiente").strip()
    est = est_raw if est_raw in ESTADOS_PAGO else "Pendiente"
    met_raw = str(raw.get("MÉTODO PAGO") or raw.get("metodo_pago") or def_metodo or "").strip()
    met = "" if est == "Pendiente" else (met_raw if met_raw in METODOS_PAGO else METODOS_PAGO[0])

    if "TOTAL" in raw and raw.get("TOTAL") not in (None, ""):
        total_con_igv = _parsear_cantidad_coma_excel(raw.get("TOTAL"), decimales=2)
    else:
        total_con_igv = round((cant * prec) - desc, 2)
    costo_sin_igv = round(total_con_igv / 1.18, 2) if total_con_igv > 0 else 0.0

    return {
        "Eliminar": False,
        "SEM": sem,
        "OP": op,
        "PROVEEDOR": prov,
        "FACTURA": fac,
        "INSUMO": ins,
        "UNIDAD": und,
        "CANTIDAD": round(cant, 2),
        "PRECIO": round(prec, 2),
        "DESCUENTO": round(desc, 2),
        "COSTO SIN IGV": round(costo_sin_igv, 2),
        "TOTAL": round(total_con_igv, 2),
        "RUBRO": rub,
        "EERR": eerr,
        "ESTADO PAGO": est,
        "MÉTODO PAGO": met,
        "OBSERVACIONES": obs,
    }


def _parsear_excel_migracion_fosso(
    df_raw: pd.DataFrame,
    rubros_act: list[str],
    def_sem="0",
    def_op="ACP",
    def_estado="Pendiente",
    def_metodo="",
) -> tuple[list[dict], list[str]]:
    if df_raw is None or df_raw.empty:
        return [], []
    filas = []
    proveedores_nuevos = []

    for _, row in df_raw.iterrows():
        raw_vals = row.tolist()
        vals_str = [str(x).strip() if pd.notna(x) else "" for x in raw_vals]
        if not any(vals_str) or all(v.lower() in {"", "nan"} for v in vals_str):
            continue

        c0 = vals_str[0] if len(vals_str) > 0 else ""
        c1 = vals_str[1] if len(vals_str) > 1 else ""
        c2 = vals_str[2] if len(vals_str) > 2 else ""

        if c0.upper() == "PROVEEDOR" and c2.lower() in {"insumo", "insumos"}:
            continue
        if not c2 or c2.lower() == "nan":
            continue

        prov = _normalizar_nombre_proveedor(c0)
        if prov and prov not in proveedores_nuevos:
            proveedores_nuevos.append(prov)

        rub = _mapear_rubro_migracion(c1, rubros_act)
        um = (vals_str[3] if len(vals_str) > 3 and vals_str[3].lower() != "nan" else "") or "und"
        cant = _parsear_cantidad_coma_excel(raw_vals[4] if len(raw_vals) > 4 else 0, decimales=2)
        prec = _parsear_cantidad_coma_excel(raw_vals[5] if len(raw_vals) > 5 else 0, decimales=2)
        total_raw = raw_vals[6] if len(raw_vals) > 6 else None
        fac_raw = vals_str[7] if len(vals_str) > 7 else ""
        fac, obs = _separar_factura_y_observacion(fac_raw)

        total_con_igv = (
            _parsear_cantidad_coma_excel(total_raw, decimales=2)
            if (total_raw is not None and pd.notna(total_raw) and str(total_raw).strip() != "")
            else round(cant * prec, 2)
        )
        if prec <= 0 and cant > 0 and total_con_igv > 0:
            prec = round(total_con_igv / cant, 2)

        filas.append(_normalizar_fila_presupuesto({
            "SEM": def_sem,
            "OP": def_op,
            "PROVEEDOR": prov,
            "FACTURA": fac,
            "INSUMO": c2,
            "UNIDAD": um,
            "CANTIDAD": cant,
            "PRECIO": prec,
            "DESCUENTO": 0.0,
            "TOTAL": total_con_igv,
            "RUBRO": rub,
            "ESTADO PAGO": def_estado,
            "MÉTODO PAGO": def_metodo,
            "OBSERVACIONES": obs,
        }, def_sem, def_op, prov, fac, def_estado, def_metodo, rubros_act=rubros_act, registrar_prov=False))

    return filas, proveedores_nuevos


def _leer_excel_rapido(uploaded_file) -> pd.DataFrame:
    nombre = (uploaded_file.name or "").lower()
    raw_bytes = uploaded_file.getvalue()
    bio = io.BytesIO(raw_bytes)
    if nombre.endswith(".csv"):
        return pd.read_csv(bio, header=None, dtype=object, sep=None, engine="python")
    return pd.read_excel(bio, header=None, engine="openpyxl")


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
        if idx_ln == 0 and (_es_columna_insumo(c0) or (c0.lower() == "proveedor" and _es_columna_insumo(c1))):
            continue
        if len(partes) >= 5:
            prov_fila = registrar_proveedor_en_sesion(c0) or prov_def
            nom, und = c1, (partes[2] or "und")
            cnt_val = _parsear_cantidad_coma_excel(partes[3] or 1, decimales=2)
            obs_val = partes[4]
        else:
            prov_fila = prov_def
            nom, und = c0, (partes[1] if len(partes) > 1 and partes[1] else "und")
            cnt_val = _parsear_cantidad_coma_excel(partes[2] if len(partes) > 2 and partes[2] else 1, decimales=2)
            obs_val = partes[3] if len(partes) > 3 else ""
        if not nom or nom.lower() == "nan":
            continue
        parsed.append({
            "PROVEEDOR": prov_fila, "INSUMO": nom, "UNIDAD": und,
            "CANTIDAD": cnt_val if cnt_val > 0 else 1.0, "OBSERVACIONES": obs_val,
        })
    return parsed


def _construir_df_fusionado(df_reg: pd.DataFrame) -> pd.DataFrame:
    cols_orden = [
        "ID", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM",
        "CANT", "PRECIO", "DESCUENTO", "COSTO SIN IGV", "TOTAL",
        "NÚMERO DE FACTURA", "OBSERVACIONES", "ESTADO PAGO", "MÉTODO PAGO", "EERR",
    ]
    if df_reg is None or df_reg.empty:
        return pd.DataFrame(columns=cols_orden)
    out = pd.DataFrame()
    out["ID"] = pd.to_numeric(df_reg["id"], errors="coerce").fillna(0).astype(int) if "id" in df_reg else range(1, len(df_reg) + 1)
    out["SEM"] = df_reg["SEM"].astype(str)
    out["OP"] = df_reg["OP"].astype(str)
    out["PROVEEDOR"] = df_reg["PROVEEDOR"].astype(str)
    out["RUBRO"] = df_reg["rubro"].fillna("Insumos menores").astype(str)
    out["Insumo"] = df_reg["insumo"].fillna("").astype(str)
    out["UM"] = df_reg["unidad"].fillna("und").astype(str)
    out["CANT"] = pd.to_numeric(df_reg["cantidad"], errors="coerce").fillna(0.0).round(2)
    out["PRECIO"] = pd.to_numeric(df_reg["precio"], errors="coerce").fillna(0.0).round(2)
    out["DESCUENTO"] = pd.to_numeric(df_reg.get("descuento", 0.0), errors="coerce").fillna(0.0).round(2)
    out["TOTAL"] = ((out["CANT"] * out["PRECIO"]) - out["DESCUENTO"]).round(2)
    out["COSTO SIN IGV"] = (out["TOTAL"] / 1.18).round(2)
    out["NÚMERO DE FACTURA"] = df_reg["FACTURA"].fillna("").astype(str)
    out["OBSERVACIONES"] = df_reg.get("documentos_respaldo", pd.Series([""] * len(df_reg))).fillna("").astype(str)
    out["ESTADO PAGO"] = df_reg.get("estado_pago", pd.Series(["Pendiente"] * len(df_reg))).fillna("Pendiente").astype(str)
    out["MÉTODO PAGO"] = df_reg.get("metodo_pago", pd.Series([""] * len(df_reg))).fillna("").astype(str)
    out["EERR"] = out["RUBRO"].apply(obtener_eerr).astype(str)
    return out[cols_orden]


def _excel_orden_con_cabecera_bytes(proveedor_resumen, centro_costo, fecha_pedido, semana_abastece, observaciones, df_items_vista) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OrdenPedido"
    verde_fosso = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    fuente_cab = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    ws.append(["PROVEEDOR(ES)", proveedor_resumen or "—"])
    ws.append(["OP", _normalizar_op_valor(centro_costo, "—")])
    ws.append(["FECHA PEDIDO", str(fecha_pedido)])
    ws.append(["SEM", normalizar_semana(semana_abastece) or "—"])
    ws.append(["OBSERVACIONES", observaciones or "—"])
    ws.append([])
    cab = ["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]
    ws.append(cab)
    for col_i in range(1, 6):
        c = ws.cell(row=ws.max_row, column=col_i)
        c.fill = verde_fosso
        c.font = fuente_cab
    for _, r in df_items_vista.iterrows():
        ws.append([
            r.get("proveedor", ""), r.get("insumo", ""), r.get("unidad", ""),
            r.get("cantidad", ""), r.get("observaciones", ""),
        ])
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def localizar_logo() -> str | None:
    for cand in ["logo_fosso.png", "Logotipo FGSSG con emblema verde y naranja.png"]:
        if os.path.exists(cand):
            return cand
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
    return _consultar_presupuestos_bd(sem_filtro, proveedor, centro_costo, metodo_pago, estado_pago)


def limpiar_caches_bd():
    get_catalogo_cached.clear()
    get_proveedores_cached.clear()
    get_semanas_cached.clear()
    get_presupuestos_cached.clear()


# Estado inicial
st.session_state.setdefault("entro_erp", False)
st.session_state.setdefault("modulo_activo", "Orden de pedido")
st.session_state.setdefault("nav_modulo_radio", "Orden de pedido")
st.session_state.setdefault("proveedores_creados_sesion", [])
st.session_state.setdefault("proveedores_verduras_sesion", [])
st.session_state.setdefault("rubros_creados_sesion", [])
st.session_state.setdefault("items_pedido", [])
st.session_state.setdefault("cola_nuevos_pedido", [])
st.session_state.setdefault("items_presupuesto", [])
st.session_state.setdefault("cola_nuevos_presupuesto", [])
st.session_state.setdefault("archivo_evidencias_erp", [])
st.session_state.setdefault("observaciones_presupuesto", "")
st.session_state.setdefault("panel_importado_df", None)
st.session_state.setdefault("ia_semana", "")
st.session_state.setdefault("ia_proveedor", "")
st.session_state.setdefault("ia_factura_num", "")
st.session_state.setdefault("aviso_importacion_pres", "")
st.session_state.setdefault("mensaje_sap", "Listo | Conexión activa con base central")

MODULOS = [
    "Orden de pedido",
    "Presupuestos",
    "Panel de Vista previa",
]


def _sincronizar_modulo_radio():
    st.session_state.modulo_activo = st.session_state.nav_modulo_radio


def _ir_a_modulo(nombre_modulo: str):
    st.session_state.modulo_activo = nombre_modulo
    st.session_state.nav_modulo_radio = nombre_modulo


if not st.session_state.entro_erp:
    col_izq, col_cen, col_der = st.columns([1, 1.5, 1])
    with col_cen:
        st.markdown("<br>", unsafe_allow_html=True)
        if LOGO_PATH:
            st.image(LOGO_PATH, use_container_width=True)
        st.markdown("<h1 style='text-align:center; color:#1B6B3A;'>FOSSO - ERP (Logística)</h1>", unsafe_allow_html=True)
        if st.button("Ingresar al ERP", type="primary", use_container_width=True):
            st.session_state.entro_erp = True
            st.rerun()
    st.stop()


# SIDEBAR
with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.markdown("<h3 style='color:#1B6B3A; margin-bottom:2px;'>FOSSO ERP</h3>", unsafe_allow_html=True)
    st.radio("Módulos", MODULOS, key="nav_modulo_radio", on_change=_sincronizar_modulo_radio)
    st.divider()
    with st.expander("Crear nuevo proveedor", expanded=False):
        st.text_input("Nombre del proveedor", key="txt_crear_prov_sidebar")
        st.button(
            "Guardar proveedor", type="primary", use_container_width=True,
            on_click=_crear_proveedor_y_limpiar, args=("txt_crear_prov_sidebar", "aviso_crear_prov_sidebar", False),
        )
        if st.session_state.get("aviso_crear_prov_sidebar"):
            st.caption(st.session_state["aviso_crear_prov_sidebar"])
    with st.expander("Crear nuevo rubro", expanded=False):
        nuevo_rub_txt = st.text_input("Nombre del rubro", placeholder="Ej. Embalajes", key="txt_crear_rubro_sidebar")
        if st.button("Guardar rubro", use_container_width=True, key="btn_crear_rubro_sidebar"):
            r_ok = registrar_nuevo_rubro(nuevo_rub_txt)
            if r_ok:
                st.success(f"Rubro '{r_ok}' agregado.")
                st.rerun()
    st.divider()
    if st.button("Refrescar datos", use_container_width=True):
        limpiar_caches_bd()
        st.rerun()

modulo = st.session_state.modulo_activo
rubros_actuales = obtener_rubros_actuales()
memoria_pred = obtener_memoria_predictiva()

st.markdown(
    f"""
    <div style='background:linear-gradient(90deg,#1B6B3A 0%,#14532D 100%);color:#FFF;padding:10px 16px;border-radius:6px;border-bottom:3px solid #F27D16;margin-bottom:8px;'>
        <strong>FOSSO - ERP (LOGÍSTICA)</strong> &nbsp;|&nbsp; <span style='color:#FFD1A3;'>{modulo.upper()}</span>
    </div>
    <div style='background:#FFF;border:1px solid #D3E2D9;border-left:5px solid #F27D16;border-radius:6px;padding:6px 14px;margin-bottom:12px;font-size:0.9rem;'>
        <strong>Estado:</strong> {st.session_state.mensaje_sap}
    </div>
    """,
    unsafe_allow_html=True,
)


# ==========================================
# MÓDULO 1: ORDEN DE PEDIDO
# ==========================================
if modulo == "Orden de pedido":
    proveedores_hist = _lista_proveedores_actualizada(get_proveedores_cached())
    proveedores_verduras = obtener_proveedores_verduras()
    catalogo = get_catalogo_cached()
    mapa_catalogo = {c["insumo"]: c for c in catalogo}
    nombres_catalogo = list(mapa_catalogo.keys())

    c1, c2, c3, c4 = st.columns([1.8, 1.3, 1.1, 1.1])
    with c1:
        proveedor_general = st.selectbox("Proveedor general (opcional)", [""] + proveedores_hist + proveedores_verduras, key="sel_prov_ord_gral")
    with c2:
        centro_costo = st.selectbox("OP / Centro de costo", CENTROS_COSTO, key="cc_ord")
    with c3:
        fecha_pedido = st.date_input("Fecha pedido", value=date.today(), key="fp_ord")
    with c4:
        semana_raw = st.text_input("SEM (solo N°)", key="sem_ord_input", on_change=_sanitizar_semana_key, args=("sem_ord_input",))
        semana_abastece = normalizar_semana(semana_raw)

    observaciones = st.text_input("Observaciones generales", key="obs_ord_gral")

    with st.expander("Proveedores de verduras", expanded=False):
        v1, v2 = st.columns([2, 1])
        with v1:
            st.selectbox("Proveedor de verduras", [""] + proveedores_verduras, key="sel_prov_verdura")
        with v2:
            st.text_input("Nuevo proveedor de verduras", placeholder="Ej. CARLOS", key="txt_nuevo_verdura")
            st.button("Agregar verdura", on_click=_crear_proveedor_y_limpiar, args=("txt_nuevo_verdura", "aviso_verdura", True))
        if st.session_state.get("aviso_verdura"):
            st.caption(st.session_state["aviso_verdura"])

    def _on_cambiar_insumo_ord():
        sel = st.session_state.get("sel_ins_ord_v3", "")
        mem = memoria_pred.get(sel) or mapa_catalogo.get(sel) or {}
        if sel:
            st.session_state["txt_und_ord_v3"] = mem.get("unidad") or "und"
            prec_mem = float(mem.get("ultimo_precio") or 0.0)
            st.session_state["txt_prec_ord_v3"] = _fmt_numero_excel(prec_mem, 2) if prec_mem > 0 else "0,00"
            prov_mem = _normalizar_nombre_proveedor(mem.get("ultimo_proveedor") or "")
            if prov_mem:
                st.session_state["sel_prov_fila_v3"] = prov_mem

    f_pr, f_ins, f_und, f_cnt, f_pr_u, f_btn = st.columns([1.5, 2.2, 0.8, 0.8, 0.9, 1.0])
    opciones_prov_ord = [""] + list(dict.fromkeys(proveedores_hist + proveedores_verduras))
    with f_pr:
        sel_prov_fila = st.selectbox("Proveedor", opciones_prov_ord, key="sel_prov_fila_v3")
    with f_ins:
        sugerencia_sel = st.selectbox("Insumo", [""] + nombres_catalogo, key="sel_ins_ord_v3", on_change=_on_cambiar_insumo_ord)
    with f_und:
        st.text_input("Unidad", value="und", key="txt_und_ord_v3")
    with f_cnt:
        st.text_input("Cantidad", value="1", key="txt_cnt_ord_v3")
    with f_pr_u:
        st.text_input("Precio pred.", value="0,00", key="txt_prec_ord_v3")
    with f_btn:
        st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
        if st.button("Añadir", type="primary", use_container_width=True):
            nom = (sugerencia_sel or "").strip()
            if nom:
                prov_f = _normalizar_nombre_proveedor(sel_prov_fila) or proveedor_general
                und_f = st.session_state.get("txt_und_ord_v3", "und").strip() or "und"
                cnt_f = _parsear_cantidad_coma_excel(st.session_state.get("txt_cnt_ord_v3", "1"), decimales=2)
                prec_f = _parsear_cantidad_coma_excel(st.session_state.get("txt_prec_ord_v3", "0"), decimales=2)
                mem_prev = memoria_pred.get(nom) or {}
                prec_ant = float(mem_prev.get("ultimo_precio") or 0.0)
                var_txt = _formato_variacion_precio(prec_f, prec_ant) if prec_f > 0 else "—"
                st.session_state.cola_nuevos_pedido.append({
                    "PROVEEDOR": prov_f, "INSUMO": nom, "UNIDAD": und_f,
                    "CANTIDAD": cnt_f if cnt_f > 0 else 1.0, "PRECIO_REF": prec_f,
                    "VARIACION": var_txt, "OBSERVACIONES": "",
                })
                st.rerun()

    if st.session_state.cola_nuevos_pedido or st.session_state.items_pedido:
        ref_lista = st.session_state.cola_nuevos_pedido or st.session_state.items_pedido
        ultimo_it = ref_lista[-1]
        k1, k2 = st.columns([2, 2])
        k1.metric("Último insumo", ultimo_it.get("INSUMO", "—"))
        k2.metric("Variación de precio vs última vez", ultimo_it.get("VARIACION", "Sin base"))

    with st.expander("Importar desde CSV", expanded=False):
        txt_csv = st.text_area("Pega filas (PROVEEDOR | INSUMO | UNIDAD | CANTIDAD | OBS)", height=90, key="txt_csv_ord")
        if st.button("Cargar CSV a vista previa", key="btn_csv_ord"):
            filas_pg = _parsear_filas_pegadas(txt_csv, proveedor_general)
            for fp in filas_pg:
                fp["PRECIO_REF"] = round(float((memoria_pred.get(fp["INSUMO"]) or {}).get("ultimo_precio") or 0.0), 2)
                fp["VARIACION"] = "—"
            st.session_state.cola_nuevos_pedido.extend(filas_pg)
            st.rerun()

    with st.expander("Importar varios insumos", expanded=False):
        blo_sel = st.multiselect("Selecciona insumos", nombres_catalogo, key="ms_blo_ord")
        if st.button("Agregar seleccionados", key="btn_blo_ord"):
            for nom_b in blo_sel:
                mem_b = memoria_pred.get(nom_b) or {}
                st.session_state.cola_nuevos_pedido.append({
                    "PROVEEDOR": _normalizar_nombre_proveedor(mem_b.get("ultimo_proveedor") or proveedor_general),
                    "INSUMO": nom_b, "UNIDAD": mem_b.get("unidad") or "und", "CANTIDAD": 1.0,
                    "PRECIO_REF": round(float(mem_b.get("ultimo_precio") or 0.0), 2), "VARIACION": "—", "OBSERVACIONES": "",
                })
            st.rerun()

    if st.session_state.cola_nuevos_pedido:
        st.session_state.items_pedido.extend(st.session_state.cola_nuevos_pedido)
        st.session_state.cola_nuevos_pedido = []
        if EDITOR_PEDIDO_KEY in st.session_state:
            del st.session_state[EDITOR_PEDIDO_KEY]

    st.subheader("Panel de Vista previa")
    st.caption(f" | OP: {centro_costo} | SEM: {semana_abastece or '—'} |")

    df_ped_base = pd.DataFrame(
        st.session_state.items_pedido,
        columns=["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "PRECIO_REF", "VARIACION", "OBSERVACIONES"],
    )
    df_ped_edit = st.data_editor(
        df_ped_base,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", format="%.2f"),
            "PRECIO_REF": st.column_config.NumberColumn("PRECIO_REF", format="%.2f"),
        },
        key=EDITOR_PEDIDO_KEY,
    )

    if st.button("Guardar orden de pedido (y enlazar a Presupuesto)", type="primary"):
        items_save = []
        for _, r in df_ped_edit.iterrows():
            nom = str(r.get("INSUMO") or "").strip()
            if not nom:
                continue
            prov = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or proveedor_general)
            items_save.append({
                "proveedor": prov, "insumo": nom,
                "unidad": str(r.get("UNIDAD") or "und").strip() or "und",
                "cantidad": _parsear_cantidad_coma_excel(r.get("CANTIDAD"), decimales=2),
                "observaciones": str(r.get("OBSERVACIONES") or "").strip(),
            })
        if not semana_abastece or not items_save:
            st.error("Ingresa SEM y al menos un insumo.")
        else:
            cod = guardar_orden_pedido(
                proveedor=items_save[0]["proveedor"] or "GENERAL", tipo_pedido="Insumos menores",
                centro_costo=centro_costo, fecha_pedido=fecha_pedido, semana_abastece=semana_abastece,
                observaciones=observaciones, items=items_save, enlazar_presupuesto=True,
            )
            limpiar_caches_bd()
            st.session_state.mensaje_sap = f"Orden {cod} guardada y enviada a Presupuestos como pendiente"
            st.success(f"Orden **{cod}** guardada.")


# ==========================================
# MÓDULO 2: PRESUPUESTOS
# ==========================================
elif modulo == "Presupuestos":
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached()) + obtener_proveedores_verduras()
    catalogo = get_catalogo_cached()
    nombres_cat_pres = [c["insumo"] for c in catalogo]

    st.subheader("1. Datos generales")
    p1, p2, p3, p4 = st.columns(4)
    with p1:
        semana_pres = normalizar_semana(st.text_input("SEM (solo N°)", value=normalizar_semana(st.session_state.ia_semana), key="sem_pres_input", on_change=_sanitizar_semana_key, args=("sem_pres_input",)))
        fecha_pedido_p = st.date_input("Fecha de pedido", value=date.today(), key="fp_pres")
    with p2:
        estado_pago = st.selectbox("Estado de pago", ESTADOS_PAGO, key="est_pres")
        fecha_pago_p = st.date_input("Fecha de pago", value=date.today(), key="fpag_pres")
    with p3:
        metodo_pago = "" if estado_pago == "Pendiente" else st.selectbox("Método de pago", METODOS_PAGO, key="met_pres")
        numero_factura = st.text_input("FACTURA", value=st.session_state.ia_factura_num, key="fac_pres")
    with p4:
        centro_costo_p = st.selectbox("OP / Centro de costo", CENTROS_COSTO, key="cc_pres")
        prov_ia = _normalizar_nombre_proveedor(st.session_state.ia_proveedor)
        idx_prov = (([""] + todos_proveedores).index(prov_ia)) if prov_ia in todos_proveedores else 0
        proveedor_p = st.selectbox("Proveedor", [""] + todos_proveedores, index=idx_prov, key="prov_pres")

    pendientes_ord = obtener_pendientes_orden_para_presupuesto(semana_pres or "Todas", centro_costo_p)
    if pendientes_ord:
        with st.expander(f"Órdenes de pedido pendientes de completar ({len(pendientes_ord)} fila(s))", expanded=True):
            df_pend = pd.DataFrame(pendientes_ord)
            st.dataframe(df_pend[["id", "codigo_orden", "semana_abastece", "centro_costo", "proveedor", "insumo", "unidad", "cantidad", "precio_sugerido"]], use_container_width=True, hide_index=True)
            if st.button("Cargar pendientes a vista previa de presupuesto", type="primary"):
                for r in pendientes_ord:
                    st.session_state.cola_nuevos_presupuesto.append(_normalizar_fila_presupuesto({
                        "SEM": r["semana_abastece"], "OP": r["centro_costo"], "PROVEEDOR": r["proveedor"],
                        "FACTURA": numero_factura, "INSUMO": r["insumo"], "UNIDAD": r["unidad"],
                        "CANTIDAD": r["cantidad"], "PRECIO": r["precio_sugerido"] or 0.0, "ESTADO PAGO": "Pendiente",
                    }, rubros_act=rubros_actuales))
                marcar_pendientes_presupuesto_completados([int(r["id"]) for r in pendientes_ord])
                st.rerun()

    st.divider()
    st.subheader("2. Subir Archivo .xlsx")
    tab_xlsx_p, tab_ia_p = st.tabs(["Archivo .xlsx / .csv", "Analisis con IA"])
    archivo_subido = None

    with tab_xlsx_p:
        arch_pres_up = st.file_uploader("Selecciona archivo (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_pres_excel")
        if arch_pres_up is not None:
            if st.button("Importar Excel a vista previa", type="primary", key="btn_imp_excel_pres"):
                try:
                    with st.spinner("Leyendo y limpiando Excel..."):
                        df_raw = _leer_excel_rapido(arch_pres_up)
                        filas_imp, provs_nuevos = _parsear_excel_migracion_fosso(
                            df_raw,
                            rubros_act=rubros_actuales,
                            def_sem=semana_pres or "0",
                            def_op=centro_costo_p,
                            def_estado=estado_pago,
                            def_metodo=metodo_pago,
                        )
                    for pn in provs_nuevos:
                        registrar_proveedor_en_sesion(pn)
                    st.session_state.items_presupuesto = filas_imp
                    st.session_state.cola_nuevos_presupuesto = []
                    if EDITOR_PRES_KEY in st.session_state:
                        del st.session_state[EDITOR_PRES_KEY]
                    st.session_state.aviso_importacion_pres = f"Se cargaron {len(filas_imp)} filas desde '{arch_pres_up.name}' en la Vista previa de Presupuesto."
                    st.session_state.mensaje_sap = f"Migrados {len(filas_imp)} ítems desde {arch_pres_up.name}"
                    st.rerun()
                except Exception as exc:
                    st.error(f"Error al leer el Excel: {exc}")

    with tab_ia_p:
        st.caption("Sube una **foto** o un **PDF** de factura/boleta electrónica para transcribir insumos, cantidades y precios.")
        archivo_subido = st.file_uploader("Subir foto o PDF de factura / boleta", type=["png", "jpg", "jpeg", "pdf"], key="up_ia_factura_pres")
        if archivo_subido and st.button("Analizar con IA", type="primary"):
            mime = archivo_subido.type or ("application/pdf" if archivo_subido.name.lower().endswith(".pdf") else "image/jpeg")
            try:
                with st.spinner("Analizando factura/boleta con IA..."):
                    resultado = analizar_factura_con_ia(archivo_subido.getvalue(), mime, catalogo)
                if resultado.get("numero_factura"):
                    st.session_state.ia_factura_num = str(resultado["numero_factura"]).strip()
                if resultado.get("proveedor_detectado"):
                    st.session_state.ia_proveedor = registrar_proveedor_en_sesion(resultado["proveedor_detectado"])
                nuevos = []
                for it in resultado.get("items", []):
                    rub_det = _mapear_rubro_migracion(it.get("rubro_sugerido", ""), rubros_actuales)
                    nuevos.append(_normalizar_fila_presupuesto({
                        "SEM": semana_pres or "0", "OP": centro_costo_p,
                        "PROVEEDOR": proveedor_p or st.session_state.ia_proveedor or "",
                        "FACTURA": numero_factura.strip() or st.session_state.ia_factura_num or "",
                        "INSUMO": it.get("insumo", ""), "UNIDAD": it.get("unidad", "und"),
                        "CANTIDAD": _parsear_cantidad_coma_excel(it.get("cantidad") or 1, decimales=2),
                        "PRECIO": _parsear_cantidad_coma_excel(it.get("precio") or 0, decimales=2),
                        "DESCUENTO": _parsear_cantidad_coma_excel(it.get("descuento") or 0, decimales=2),
                        "RUBRO": rub_det, "ESTADO PAGO": estado_pago, "MÉTODO PAGO": metodo_pago,
                    }, rubros_act=rubros_actuales))
                st.session_state.cola_nuevos_presupuesto.extend(nuevos)
                st.rerun()
            except Exception as e:
                st.error(str(e))

    if st.session_state.aviso_importacion_pres:
        st.success(st.session_state.aviso_importacion_pres)

    st.divider()
    st.subheader("3. Agregar ítems")
    r1, r2, r3, r4, r5 = st.columns([2.4, 0.9, 1.0, 1.0, 1.6])
    with r1:
        ins_p = st.selectbox("Insumo", [""] + nombres_cat_pres, key="sel_ins_pres")
    with r2:
        und_p = st.text_input("Unidad", value="und", key="und_pres")
    with r3:
        cant_p = st.number_input("Cantidad", min_value=0.0, value=1.0, step=0.5, format="%.2f", key="cant_pres")
    with r4:
        prec_def = round(float((memoria_pred.get(ins_p) or {}).get("ultimo_precio") or 0.0), 2)
        prec_p = st.number_input("Precio", min_value=0.0, value=prec_def, step=0.1, format="%.2f", key="prec_pres")
    with r5:
        rub_p = st.selectbox("Rubro", rubros_actuales, key="rub_pres")

    if st.button("Añadir ítem al presupuesto", type="primary"):
        if ins_p:
            prov_pred = proveedor_p or (memoria_pred.get(ins_p) or {}).get("ultimo_proveedor") or ""
            st.session_state.cola_nuevos_presupuesto.append(_normalizar_fila_presupuesto({
                "SEM": semana_pres or "0", "OP": centro_costo_p, "PROVEEDOR": prov_pred,
                "FACTURA": numero_factura, "INSUMO": ins_p, "UNIDAD": und_p,
                "CANTIDAD": cant_p, "PRECIO": prec_p, "RUBRO": rub_p,
                "ESTADO PAGO": estado_pago, "MÉTODO PAGO": metodo_pago,
            }, rubros_act=rubros_actuales))
            st.rerun()

    with st.expander("Pegar columna de precios desde Excel (Ctrl+C / Ctrl+V)"):
        txt_precios = st.text_area("Pega una columna de precios (uno por fila)", height=90, key="txt_pegar_precios")
        if st.button("Aplicar columna de precios"):
            precios_list = [_parsear_cantidad_coma_excel(x, decimales=2) for x in txt_precios.splitlines() if x.strip()]
            actuales = st.session_state.items_presupuesto
            for idx_p, val_p in enumerate(precios_list):
                if idx_p < len(actuales):
                    actuales[idx_p]["PRECIO"] = val_p
                    actuales[idx_p] = _normalizar_fila_presupuesto(actuales[idx_p], rubros_act=rubros_actuales)
            st.session_state.items_presupuesto = actuales
            if EDITOR_PRES_KEY in st.session_state:
                del st.session_state[EDITOR_PRES_KEY]
            st.rerun()

    if st.session_state.cola_nuevos_presupuesto:
        st.session_state.items_presupuesto.extend(st.session_state.cola_nuevos_presupuesto)
        st.session_state.cola_nuevos_presupuesto = []
        if EDITOR_PRES_KEY in st.session_state:
            del st.session_state[EDITOR_PRES_KEY]

    st.subheader("Vista previa de Presupuesto (verifica antes de enviar al Panel)")
    col_vp_titulo, col_vp_btn = st.columns([4, 1.4])
    with col_vp_btn:
        if st.button("Limpiar vista previa", use_container_width=True, key="btn_limpiar_vp_pres"):
            st.session_state.items_presupuesto = []
            st.session_state.cola_nuevos_presupuesto = []
            st.session_state.aviso_importacion_pres = ""
            if EDITOR_PRES_KEY in st.session_state:
                del st.session_state[EDITOR_PRES_KEY]
            st.session_state.mensaje_sap = "Vista previa de Presupuesto limpiada"
            st.rerun()

    filas_calc = []
    if st.session_state.items_presupuesto:
        df_pres_base = pd.DataFrame(st.session_state.items_presupuesto)
        df_pres_edit = st.data_editor(
            df_pres_base,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", format="%.2f"),
                "PRECIO": st.column_config.NumberColumn("PRECIO", format="%.2f"),
                "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", format="%.2f"),
                "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f", disabled=True),
                "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                "EERR": st.column_config.TextColumn("EERR", disabled=True),
            },
            key=EDITOR_PRES_KEY,
        )
        filas_calc = [
            _normalizar_fila_presupuesto(r.to_dict(), rubros_act=rubros_actuales, registrar_prov=False)
            for _, r in df_pres_edit.iterrows()
            if str(r.get("INSUMO") or "").strip()
        ]
        st.session_state.items_presupuesto = filas_calc

        total_con_igv = round(sum(x["TOTAL"] for x in filas_calc), 2)
        total_sin_igv = round(total_con_igv / 1.18, 2) if total_con_igv > 0 else 0.0
        igv_calc = round(total_con_igv - total_sin_igv, 2)
        res_igv_df = pd.DataFrame([
            {"CONCEPTO": "Costo sin IGV", "MONTO": _fmt_soles(total_sin_igv)},
            {"CONCEPTO": "IGV (18%)", "MONTO": _fmt_soles(igv_calc)},
            {"CONCEPTO": "Costo con IGV", "MONTO": _fmt_soles(total_con_igv)},
        ])
        st.dataframe(res_igv_df, use_container_width=True, hide_index=True)
    else:
        st.info("Aún no hay filas en la vista previa. Sube un Excel en el punto 2 o agrega ítems en el punto 3.")

    st.divider()
    st.subheader("4. Adjuntar evidencias de orden")
    e1, e2, e3 = st.columns(3)
    tipos_up = ["pdf", "png", "jpg", "jpeg", "xlsx", "xls"]
    with e1:
        ev_fac = st.file_uploader("Factura", type=tipos_up, accept_multiple_files=True, key="ev_factura")
        ev_guia = st.file_uploader("Guía", type=tipos_up, accept_multiple_files=True, key="ev_guia")
    with e2:
        ev_bol = st.file_uploader("Boleta", type=tipos_up, accept_multiple_files=True, key="ev_boleta")
        ev_cot = st.file_uploader("Cotización", type=tipos_up, accept_multiple_files=True, key="ev_cotizacion")
    with e3:
        ev_det = st.file_uploader("Detracción", type=tipos_up, accept_multiple_files=True, key="ev_detraccion")
        ev_vouch = st.file_uploader("Voucher", type=tipos_up, accept_multiple_files=True, key="ev_voucher")

    mapa_ev = {
        "factura": ev_fac, "boleta": ev_bol, "detraccion": ev_det,
        "guia": ev_guia, "cotizacion": ev_cot, "voucher": ev_vouch,
    }
    evidencias_dict = {
        k: [{"nombre": u.name, "sha256": _hash_bytes(u.getvalue()), "bytes": u.getvalue()} for u in (v or [])]
        for k, v in mapa_ev.items()
    }
    resumen_ev = _construir_resumen_evidencias(evidencias_dict)
    obs_pres = st.text_area("Observaciones de evidencia / orden", value=st.session_state.observaciones_presupuesto, key="txt_obs_pres")
    st.session_state.observaciones_presupuesto = obs_pres

    excel_pres_bytes = None
    if filas_calc:
        df_exp_fosso = pd.DataFrame([{
            "SEM": x["SEM"], "OP": x["OP"], "PROVEEDOR": x["PROVEEDOR"], "RUBRO": x["RUBRO"],
            "Insumo": x["INSUMO"], "UM": x["UNIDAD"], "CANT": x["CANTIDAD"], "PRECIO": x["PRECIO"],
            "DESCUENTO": x["DESCUENTO"], "TOTAL": x["TOTAL"], "NÚMERO DE FACTURA": x["FACTURA"],
            "OBSERVACIONES": x["OBSERVACIONES"], "ESTADO PAGO": x["ESTADO PAGO"],
            "MÉTODO PAGO": x["MÉTODO PAGO"], "EERR": x["EERR"],
        } for x in filas_calc])
        excel_pres_bytes = presupuesto_a_excel_formato_fosso(df_exp_fosso, LOGO_PATH)

    zip_descarga_bytes = _comprimir_evidencias_zip(
        evidencias_dict,
        excel_bytes=excel_pres_bytes,
        nombre_excel=f"Presupuesto_{centro_costo_p}_Sem{semana_pres or '0'}.xlsx",
    )

    b1, b2, b3 = st.columns(3)
    with b1:
        if st.button("Guardar en la nube", type="primary", use_container_width=True):
            if filas_calc:
                filas_bd = [{
                    "semana_abastece": x["SEM"], "fecha_pedido": fecha_pedido_p,
                    "fecha_pago": fecha_pago_p if x["ESTADO PAGO"] == "Cancelado" else None,
                    "estado_pago": x["ESTADO PAGO"], "metodo_pago": x["MÉTODO PAGO"],
                    "numero_factura": x["FACTURA"], "centro_costo": x["OP"], "rubro": x["RUBRO"],
                    "proveedor": x["PROVEEDOR"], "insumo": x["INSUMO"], "unidad": x["UNIDAD"],
                    "cantidad": x["CANTIDAD"], "precio": x["PRECIO"], "descuento": x["DESCUENTO"],
                    "archivo_factura_url": archivo_subido.name if archivo_subido else None,
                    "documentos_respaldo": x["OBSERVACIONES"] or resumen_ev,
                } for x in filas_calc]
                guardar_presupuesto_filas(filas_bd)
                limpiar_caches_bd()
            paquete = _archivar_evidencias_en_memoria_erp(
                semana_pres or "0", centro_costo_p, proveedor_p, numero_factura, evidencias_dict, obs_pres.strip(),
            )
            st.session_state.mensaje_sap = f"Guardado en la nube ZIP {paquete['id_paquete']} ({_fmt_numero_excel(paquete['kb_comprimidos'], 1)} KB)"
            st.success(f"Guardado y comprimido en memoria del ERP ({_fmt_numero_excel(paquete['kb_originales'], 1)} KB → {_fmt_numero_excel(paquete['kb_comprimidos'], 1)} KB).")
    with b2:
        st.download_button(
            "Descargar Excel + Evidencias (.zip)",
            data=zip_descarga_bytes,
            file_name=f"Presupuesto_Evidencias_{centro_costo_p}_Sem{semana_pres or '0'}.zip",
            mime="application/zip",
            use_container_width=True,
        )
    with b3:
        if filas_calc and st.button("Enviar a Panel de Vista previa", use_container_width=True):
            st.session_state.panel_importado_df = pd.DataFrame(filas_calc)
            _ir_a_modulo("Panel de Vista previa")
            st.rerun()


# ==========================================
# MÓDULO 3: PANEL DE VISTA PREVIA
# ==========================================
elif modulo == "Panel de Vista previa":
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached()) + obtener_proveedores_verduras()
    semanas_bd = get_semanas_cached()

    st.subheader("Panel de Vista previa (editable, filtrable y con exportación)")

    if st.session_state.panel_importado_df is not None and not st.session_state.panel_importado_df.empty:
        st.info("Mostrando datos verificados desde **Presupuestos**.")
        if st.button("Volver a filtro de Base de Datos"):
            st.session_state.panel_importado_df = None
            st.rerun()
        df_panel_edit = st.data_editor(
            st.session_state.panel_importado_df,
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", format="%.2f"),
                "PRECIO": st.column_config.NumberColumn("PRECIO", format="%.2f"),
                "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", format="%.2f"),
                "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f", disabled=True),
                "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
            },
            key="editor_panel_importado",
        )
        st.session_state.panel_importado_df = df_panel_edit
    else:
        f1, f2, f3, f4, f5 = st.columns(5)
        f_sem = f1.selectbox("SEM", ["Todas"] + semanas_bd)
        f_cc = f2.selectbox("OP / Centro de costo", ["Todos"] + CENTROS_COSTO)
        f_prov = f3.selectbox("Proveedor", ["Todos"] + todos_proveedores)
        f_mp = f4.selectbox("Método de pago", ["Todos", ""] + METODOS_PAGO)
        f_ep = f5.selectbox("Estado de pago", ["Todos"] + ESTADOS_PAGO)

        registros = get_presupuestos_cached(f_sem, f_prov, f_cc, f_mp, f_ep)
        if registros:
            df_reg = pd.DataFrame(registros)
            df_reg["SEM"] = df_reg["semana_abastece"].apply(normalizar_semana)
            df_reg["OP"] = df_reg["centro_costo"].apply(lambda x: _normalizar_op_valor(x, ""))
            df_reg["PROVEEDOR"] = df_reg["proveedor"].apply(_normalizar_nombre_proveedor)
            df_reg["FACTURA"] = df_reg["numero_factura"].fillna("")
            df_fusionado = _construir_df_fusionado(df_reg)
            df_editable = df_fusionado.drop(columns=["ID"], errors="ignore")

            df_panel_edit = st.data_editor(
                df_editable, num_rows="fixed", use_container_width=True, hide_index=True,
                column_config={
                    "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_actuales, required=True),
                    "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                    "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
                    "CANT": st.column_config.NumberColumn("CANT", format="%.2f"),
                    "PRECIO": st.column_config.NumberColumn("PRECIO", format="%.2f"),
                    "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", format="%.2f"),
                    "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f", disabled=True),
                    "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                    "EERR": st.column_config.TextColumn("EERR", disabled=True),
                },
                key=EDITOR_PANEL_KEY,
            )

            df_panel_edit["TOTAL"] = ((pd.to_numeric(df_panel_edit["CANT"], errors="coerce").fillna(0) * pd.to_numeric(df_panel_edit["PRECIO"], errors="coerce").fillna(0)) - pd.to_numeric(df_panel_edit["DESCUENTO"], errors="coerce").fillna(0)).round(2)
            df_panel_edit["COSTO SIN IGV"] = (df_panel_edit["TOTAL"] / 1.18).round(2)
            df_panel_edit["EERR"] = df_panel_edit["RUBRO"].apply(obtener_eerr)

            m1, m2, m3 = st.columns(3)
            m1.metric("Costo sin IGV", _fmt_soles(df_panel_edit["COSTO SIN IGV"].sum()))
            m2.metric("IGV (18%)", _fmt_soles(df_panel_edit["TOTAL"].sum() - df_panel_edit["COSTO SIN IGV"].sum()))
            m3.metric("Costo con IGV", _fmt_soles(df_panel_edit["TOTAL"].sum()))

            if st.button("Guardar cambios de la vista previa en BD", type="primary"):
                ids_orig = df_fusionado["ID"].tolist()
                filas_rep = [{
                    "semana_abastece": normalizar_semana(r.get("SEM")) or "0", "fecha_pedido": date.today(),
                    "estado_pago": r.get("ESTADO PAGO") or "Pendiente",
                    "metodo_pago": "" if (r.get("ESTADO PAGO") == "Pendiente") else (r.get("MÉTODO PAGO") or ""),
                    "numero_factura": str(r.get("NÚMERO DE FACTURA") or "").strip(),
                    "centro_costo": _normalizar_op_valor(r.get("OP"), "ACP"),
                    "rubro": r.get("RUBRO") or "Insumos menores",
                    "proveedor": _normalizar_nombre_proveedor(r.get("PROVEEDOR")),
                    "insumo": str(r.get("Insumo") or "").strip(),
                    "unidad": str(r.get("UM") or "und").strip() or "und",
                    "cantidad": _parsear_cantidad_coma_excel(r.get("CANT"), decimales=2),
                    "precio": _parsear_cantidad_coma_excel(r.get("PRECIO"), decimales=2),
                    "descuento": _parsear_cantidad_coma_excel(r.get("DESCUENTO"), decimales=2),
                    "documentos_respaldo": str(r.get("OBSERVACIONES") or "").strip(),
                } for _, r in df_panel_edit.iterrows()]
                for i_ant in ids_orig:
                    if int(i_ant) > 0:
                        eliminar_presupuesto_por_id(int(i_ant))
                guardar_presupuesto_filas(filas_rep)
                limpiar_caches_bd()
                st.success("Cambios guardados en base de datos.")
                st.rerun()
        else:
            st.info("No hay registros con ese filtro.")

    with st.expander("Archivo comprimido de evidencias en el ERP (descarga diferida)"):
        paquetes = st.session_state.get("archivo_evidencias_erp") or []
        if not paquetes:
            st.info("Aún no hay paquetes de evidencias archivados en esta sesión.")
        else:
            for p in reversed(paquetes):
                c_txt, c_dl = st.columns([4, 1.5])
                c_txt.markdown(
                    f"**SEM {p['semana']} | {p['centro_costo']} | {p['proveedor']}** — {p['resumen']} "
                    f"(`{p['cantidad_archivos']} archivo(s)`, `{_fmt_numero_excel(p['kb_originales'], 1)} KB → {_fmt_numero_excel(p['kb_comprimidos'], 1)} KB`)"
                )
                c_dl.download_button(
                    "Descargar .zip",
                    data=p["zip_bytes"],
                    file_name=f"Evidencias_SEM{p['semana']}_{p['centro_costo']}_{p['id_paquete']}.zip",
                    mime="application/zip",
                    key=f"dl_zip_{p['id_paquete']}",
                    use_container_width=True,
                )
