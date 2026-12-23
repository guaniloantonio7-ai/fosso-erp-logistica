import hashlib
import io
import json
import os
import re
import zipfile
from datetime import date
import pandas as pd
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import streamlit as st

import db as _db_mod
from db import (
    RUBROS_OFICIALES,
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
    guardar_presupuesto_filas,
    consultar_presupuestos as _consultar_presupuestos_bd,
    obtener_semanas_presupuestos as _obtener_semanas_bd,
    predecir_rubro_insumo,
)
from ia_factura import analizar_factura_con_ia
from exportadores import EXCEL_MIME


def obtener_operaciones_actuales() -> list[str]:
    fn = getattr(_db_mod, "obtener_operaciones_actuales", None)
    if callable(fn):
        return fn()
    return list(CENTROS_COSTO)


def registrar_nueva_operacion(nombre: str) -> str:
    fn = getattr(_db_mod, "registrar_nueva_operacion", None)
    return fn(nombre) if callable(fn) else str(nombre or "").strip().upper()


def eliminar_operacion(nombre: str) -> bool:
    fn = getattr(_db_mod, "eliminar_operacion", None)
    return fn(nombre) if callable(fn) else False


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
EDITOR_CERRADO_KEY = "editor_presupuesto_cerrado"
CARPETA_EVIDENCIAS_LOCAL = "evidencias_erp"
CARPETA_BORRADORES_LOCAL = "borradores_erp"
RUTA_BORRADOR_PRES = os.path.join(CARPETA_BORRADORES_LOCAL, "borrador_presupuesto.json")
CARPETA_CERRADOS_LOCAL = "cerrados_erp"
RUTA_CERRADOS_PRES = os.path.join(CARPETA_CERRADOS_LOCAL, "presupuestos_cerrados.json")
COLS_ORDEN_DESDE_PRES = ["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]
RUBROS_EXONERADOS_IGV = {"verduras", "frutas"}
ANIOS_BASE = ["2025", "2026", "2027", "2028"]


def _rubros_oficiales_lista() -> list[str]:
    return list(RUBROS_OFICIALES)


def _mapear_rubro_oficial(rubro_raw: str, insumo: str = "", proveedor: str = "") -> tuple[str, str]:
    oficiales = _rubros_oficiales_lista()
    limpio = str(rubro_raw or "").strip()
    if limpio in oficiales:
        return limpio, ""
    for op in oficiales:
        if op.lower() == limpio.lower():
            return op, ""
    rub_pred, motivo, conf = predecir_rubro_insumo(insumo, proveedor)
    rub_final = rub_pred if rub_pred in oficiales else "Insumos menores"
    return rub_final, f"Sugerido ({int(conf * 100)}%): {motivo}"


def _normalizar_op_valor(op_val: str, defecto: str = "") -> str:
    txt = str(op_val or "").strip().upper()
    if not txt or txt in {"NAN", "NONE"}:
        return defecto
    if txt in {"UNIF", "UNIFRUTTI"}:
        return "UNIFRUTTI"
    if txt in {"AGROOLMOS", "AGROLMOS"}:
        return "FOODBANK"
    return txt


def _normalizar_nombre_proveedor(nombre: str) -> str:
    txt = str(nombre or "").strip()
    if not txt or txt.lower() in {"nan", "none"}:
        return ""
    upper = txt.upper()
    if upper == "MAKRO":
        return "MAKRO TRUX"
    if upper == "MAKRI CIX":
        return "MAKRO CIX"
    return txt


def _parsear_cantidad_coma_excel(valor, decimales: int = 2) -> float:
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        return 0.0 if pd.isna(valor) else round(float(valor), decimales)
    txt = str(valor).replace("\xa0", " ").strip()
    if not txt or txt.lower() in {"nan", "none", "-"}:
        return 0.0
    txt = re.sub(r"S/\s*", "", txt, flags=re.IGNORECASE).replace(" ", "")
    if "," in txt and "." in txt:
        txt = txt.replace(".", "").replace(",", ".") if txt.rfind(",") > txt.rfind(".") else txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")
    try:
        return round(float(txt), decimales)
    except ValueError:
        return 0.0


def _fmt_numero_excel(val, decimales: int = 2) -> str:
    n = round(float(val or 0.0), decimales)
    signo = "-" if n < 0 else ""
    base = f"{abs(n):,.{decimales}f}"
    return signo + base.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_soles(val) -> str:
    return f"S/ {_fmt_numero_excel(val, 2)}"


def _calcular_sin_igv(total: float, rubro: str) -> float:
    tot = round(float(total or 0.0), 2)
    if tot <= 0:
        return 0.0
    if str(rubro or "").strip().lower() in RUBROS_EXONERADOS_IGV:
        return tot
    return round(tot / 1.18, 2)


def _separar_factura_y_observacion(valor_fac: str) -> tuple[str, str]:
    txt = str(valor_fac or "").strip()
    if not txt or txt.lower() == "nan":
        return "", ""
    if re.fullmatch(r"[FEBTfe0-9]{1,4}\s*-\s*\d{1,10}", txt):
        return re.sub(r"\s+", "", txt.upper()), ""
    m = re.search(r"\b([FEBTfe0-9]{1,4}-\d{1,10})\b", txt)
    if m and len(txt) > len(m.group(1)) + 2:
        fac = m.group(1).upper()
        obs = (txt[:m.start()] + txt[m.end():]).strip(" -|/;,")
        return fac, obs
    return "", txt


def _hash_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:16]


def _construir_resumen_evidencias(evidencias_dict: dict) -> str:
    partes = []
    for clave, etiqueta in TIPOS_EVIDENCIA:
        archivos = evidencias_dict.get(clave) or []
        if archivos:
            partes.append(f"{etiqueta}: {', '.join(a['nombre'] for a in archivos)}")
    return " | ".join(partes) if partes else "Sin evidencias adjuntas"


def _comprimir_evidencias_zip(evidencias_dict: dict, excel_bytes: bytes | None = None, nombre_excel: str = "Presupuesto.xlsx") -> bytes:
    buf = io.BytesIO()
    vistos = set()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        if excel_bytes:
            zf.writestr(nombre_excel, excel_bytes)
        for clave, etiqueta in TIPOS_EVIDENCIA:
            carpeta = etiqueta.replace("/", "_").replace(" ", "_")
            for arch in evidencias_dict.get(clave) or []:
                raw = arch.get("bytes")
                if not raw:
                    continue
                h = arch.get("sha256") or _hash_bytes(raw)
                if h in vistos:
                    continue
                vistos.add(h)
                zf.writestr(f"evidencias/{carpeta}/{os.path.basename(arch.get('nombre') or 'evidencia')}", raw)
    return buf.getvalue()


def _asegurar_columnas_fila_presupuesto(fila: dict) -> dict:
    out = dict(fila or {})
    ins = str(out.get("INSUMO") or "").strip()
    prov = _normalizar_nombre_proveedor(out.get("PROVEEDOR") or "") or "SIN PROVEEDOR"
    rub_ok, pred_txt = _mapear_rubro_oficial(out.get("RUBRO", ""), insumo=ins, proveedor=prov)
    out["PROVEEDOR"] = prov
    out["RUBRO"] = rub_ok
    out["EERR"] = obtener_eerr(rub_ok)
    if "PREDICCION_RUBRO" not in out or out["PREDICCION_RUBRO"] is None:
        out["PREDICCION_RUBRO"] = pred_txt
    return out


def _guardar_borrador_presupuesto_disco(filas: list[dict], meta: dict | None = None) -> None:
    try:
        os.makedirs(CARPETA_BORRADORES_LOCAL, exist_ok=True)
        limpias = [{k: v for k, v in (f or {}).items() if k != "PREDICCION_RUBRO"} for f in (filas or [])]
        payload = {"actualizado": str(date.today()), "meta": meta or {}, "filas": limpias}
        tmp = f"{RUTA_BORRADOR_PRES}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, default=str)
        os.replace(tmp, RUTA_BORRADOR_PRES)
    except Exception:
        pass


def _cargar_borrador_presupuesto_disco() -> dict | None:
    if not os.path.exists(RUTA_BORRADOR_PRES):
        return None
    try:
        with open(RUTA_BORRADOR_PRES, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("filas"), list):
            data["filas"] = [_asegurar_columnas_fila_presupuesto(fila) for fila in data["filas"] if isinstance(fila, dict)]
            return data
    except Exception:
        return None
    return None


def _borrar_borrador_presupuesto_disco() -> None:
    try:
        if os.path.exists(RUTA_BORRADOR_PRES):
            os.remove(RUTA_BORRADOR_PRES)
    except Exception:
        pass


def _cargar_cerrados_disco() -> dict[str, dict]:
    if not os.path.exists(RUTA_CERRADOS_PRES):
        return {}
    try:
        with open(RUTA_CERRADOS_PRES, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _guardar_cerrados_disco(cerrados: dict[str, dict]) -> None:
    try:
        os.makedirs(CARPETA_CERRADOS_LOCAL, exist_ok=True)
        tmp = f"{RUTA_CERRADOS_PRES}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cerrados or {}, f, ensure_ascii=False, default=str)
        os.replace(tmp, RUTA_CERRADOS_PRES)
    except Exception:
        pass


def _leer_excel_rapido(uploaded_file) -> pd.DataFrame:
    nombre = (uploaded_file.name or "").lower()
    bio = io.BytesIO(uploaded_file.getvalue())
    if nombre.endswith(".csv"):
        return pd.read_csv(bio, header=None, dtype=object, sep=None, engine="python")
    return pd.read_excel(bio, header=None, engine="openpyxl")


def _parsear_excel_migracion_fosso(
    df_raw: pd.DataFrame,
    def_sem="0",
    def_op="ACP",
    def_anio="2026",
) -> tuple[list[dict], list[str]]:
    if df_raw is None or df_raw.empty:
        return [], []
    filas = []
    proveedores_nuevos = []
    oficiales = set(_rubros_oficiales_lista())

    for _, row in df_raw.iterrows():
        raw_vals = row.tolist()
        vals_str = [str(x).strip() if pd.notna(x) else "" for x in raw_vals]
        if not any(vals_str):
            continue
        c0 = vals_str[0] if len(vals_str) > 0 else ""
        c1 = vals_str[1] if len(vals_str) > 1 else ""
        c2 = vals_str[2] if len(vals_str) > 2 else ""
        if c0.upper() == "PROVEEDOR" and c2.lower() in {"insumo", "insumos"}:
            continue
        if not c2 or c2.lower() == "nan":
            continue

        prov = _normalizar_nombre_proveedor(c0) or "SIN PROVEEDOR"
        if prov != "SIN PROVEEDOR" and prov not in proveedores_nuevos:
            proveedores_nuevos.append(prov)

        rub_raw = "" if c1.lower() in {"", "nan", "none", "sin rubro", "por definir"} else c1
        rub, pred_txt = _mapear_rubro_oficial(rub_raw, insumo=c2, proveedor=prov)
        if rub not in oficiales:
            rub = "Insumos menores"

        um = (vals_str[3] if len(vals_str) > 3 and vals_str[3].lower() != "nan" else "") or "und"
        cant = _parsear_cantidad_coma_excel(raw_vals[4] if len(raw_vals) > 4 else 0, 2)
        prec = _parsear_cantidad_coma_excel(raw_vals[5] if len(raw_vals) > 5 else 0, 2)
        total_raw = raw_vals[6] if len(raw_vals) > 6 else None
        fac, obs = _separar_factura_y_observacion(vals_str[7] if len(vals_str) > 7 else "")
        total_con_igv = (
            _parsear_cantidad_coma_excel(total_raw, 2)
            if (total_raw is not None and pd.notna(total_raw) and str(total_raw).strip() != "")
            else round(cant * prec, 2)
        )
        if prec <= 0 and cant > 0 and total_con_igv > 0:
            prec = round(total_con_igv / cant, 2)

        filas.append({
            "Eliminar": False,
            "AÑO": str(def_anio or "2026"),
            "SEM": normalizar_semana(def_sem) or "0",
            "OP": _normalizar_op_valor(def_op, "ACP"),
            "PROVEEDOR": prov,
            "FACTURA": fac,
            "INSUMO": c2,
            "UNIDAD": um,
            "CANTIDAD": cant,
            "PRECIO": prec,
            "DESCUENTO": 0.0,
            "COSTO SIN IGV": _calcular_sin_igv(total_con_igv, rub),
            "TOTAL": total_con_igv,
            "RUBRO": rub,
            "PREDICCION_RUBRO": pred_txt,
            "EERR": obtener_eerr(rub),
            "ESTADO PAGO": "Pendiente",
            "MÉTODO PAGO": "",
            "OBSERVACIONES": obs,
        })
    return filas, proveedores_nuevos


def _df_a_filas_bd(df_src: pd.DataFrame, op_def: str = "ACP", sem_def: str = "0", anio_def: str = "2026") -> list[dict]:
    filas_bd = []
    if df_src is None or df_src.empty:
        return filas_bd
    for _, r in df_src.iterrows():
        ins = str(r.get("Insumo") if "Insumo" in r else r.get("INSUMO", "") or "").strip()
        if not ins:
            continue
        prov = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or "") or "SIN PROVEEDOR"
        rub, _ = _mapear_rubro_oficial(r.get("RUBRO", ""), insumo=ins, proveedor=prov)
        met = str(r.get("MÉTODO PAGO") or "").strip()
        est = "Pendiente" if not met else str(r.get("ESTADO PAGO") or "Cancelado")
        cant = _parsear_cantidad_coma_excel(r.get("CANT") if "CANT" in r else r.get("CANTIDAD", 0.0), 2)
        prec = _parsear_cantidad_coma_excel(r.get("PRECIO", 0.0), 2)
        desc = _parsear_cantidad_coma_excel(r.get("DESCUENTO", 0.0), 2)
        filas_bd.append({
            "anio": str(r.get("AÑO") or r.get("anio") or anio_def or "2026"),
            "semana_abastece": normalizar_semana(r.get("SEM")) or sem_def or "0",
            "fecha_pedido": date.today(),
            "fecha_pago": date.today() if est == "Cancelado" else None,
            "estado_pago": est,
            "metodo_pago": met,
            "numero_factura": str(r.get("NÚMERO DE FACTURA") if "NÚMERO DE FACTURA" in r else r.get("FACTURA", "") or "").strip(),
            "centro_costo": _normalizar_op_valor(r.get("OP"), op_def),
            "rubro": rub,
            "proveedor": prov,
            "insumo": ins,
            "unidad": str(r.get("UM") if "UM" in r else r.get("UNIDAD", "und") or "und").strip() or "und",
            "cantidad": cant,
            "precio": prec,
            "descuento": desc,
            "total": round((cant * prec) - desc, 2),
            "documentos_respaldo": str(r.get("OBSERVACIONES") or "").strip(),
        })
    return filas_bd


def _exportar_presupuesto_excel(df_exp: pd.DataFrame, logo_path: str | None, anio: str = "2026", op: str = "ACP", sem: str = "0") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ReportePresupuestos"
    verde_osc = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    coral_cab = PatternFill(start_color="F07167", end_color="F07167", fill_type="solid")
    azul_tot = PatternFill(start_color="00A8FF", end_color="00A8FF", fill_type="solid")
    borde = Border(left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"), top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1"))
    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width, img.height = 130, 46
            ws.add_image(img, "A1")
        except Exception:
            pass
    headers = ["AÑO", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM", "CANT", "PRECIO SIN IGV", "PRECIO", "DESCUENTO", "TOTAL", "FACTURA", "ESTADO PAGO", "MÉTODO PAGO", "EERR"]
    fila_cab = 7
    for idx_c, h in enumerate(headers, start=1):
        c = ws.cell(row=fila_cab, column=idx_c, value=h)
        c.fill = verde_osc if idx_c in (1, 2, 3, 14, 15, 16) else coral_cab
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde
    fila_act = 8
    for _, r in (df_exp if df_exp is not None else pd.DataFrame()).iterrows():
        ins = str(r.get("Insumo") if "Insumo" in r else r.get("INSUMO", "") or "").strip()
        if not ins:
            continue
        prov = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or "")
        rub, _ = _mapear_rubro_oficial(r.get("RUBRO", ""), insumo=ins, proveedor=prov)
        cant = _parsear_cantidad_coma_excel(r.get("CANT") if "CANT" in r else r.get("CANTIDAD", 0.0), 2)
        prec = _parsear_cantidad_coma_excel(r.get("PRECIO", 0.0), 2)
        desc = _parsear_cantidad_coma_excel(r.get("DESCUENTO", 0.0), 2)
        tot = round((cant * prec) - desc, 2)
        vals = [anio, sem, op, prov, rub, ins, r.get("UM") or r.get("UNIDAD") or "und", cant, _calcular_sin_igv(tot, rub), prec, desc, tot, r.get("NÚMERO DE FACTURA") or r.get("FACTURA") or "", r.get("ESTADO PAGO") or "Pendiente", r.get("MÉTODO PAGO") or "", obtener_eerr(rub)]
        for idx_c, v in enumerate(vals, start=1):
            c = ws.cell(row=fila_act, column=idx_c, value=v)
            c.border = borde
            if idx_c == 12:
                c.fill = azul_tot
        fila_act += 1
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def localizar_logo() -> str | None:
    for cand in ["logo_fosso.png", "Logotipo FGSSG con emblema verde y naranja.png"]:
        if os.path.exists(cand):
            return cand
    return None


LOGO_PATH = localizar_logo()
st.set_page_config(page_title="FOSSO - ERP (Logística)", page_icon=LOGO_PATH or "🟢", layout="wide")


@st.cache_data(ttl=600, show_spinner=False)
def get_operaciones_cached():
    return obtener_operaciones_actuales()


@st.cache_data(ttl=600, show_spinner=False)
def get_catalogo_cached():
    return _obtener_catalogo_bd()


@st.cache_data(ttl=600, show_spinner=False)
def get_proveedores_cached():
    return list(dict.fromkeys(["MAKRO TRUX", "MAKRO CIX", "SHUGUR", "YUGOCORP", "SANTA ISABEL"] + list(PROVEEDORES_MAESTROS) + _obtener_proveedores_bd() + list(st.session_state.get("proveedores_creados_sesion") or [])))


@st.cache_data(ttl=600, show_spinner=False)
def get_semanas_cached():
    return _obtener_semanas_bd()


@st.cache_data(ttl=600, show_spinner=False)
def get_memoria_cached():
    return obtener_memoria_predictiva()


def limpiar_caches_bd():
    get_operaciones_cached.clear()
    get_catalogo_cached.clear()
    get_proveedores_cached.clear()
    get_semanas_cached.clear()
    get_memoria_cached.clear()


st.session_state.setdefault("modulo_activo", "Orden de pedido")
st.session_state.setdefault("nav_modulo_radio", "Orden de pedido")
st.session_state.setdefault("proveedores_creados_sesion", [])
st.session_state.setdefault("items_pedido", [])
st.session_state.setdefault("items_presupuesto", [])
st.session_state.setdefault("filas_calc_pres_actual", [])
st.session_state.setdefault("panel_importado_df", None)
st.session_state.setdefault("presupuestos_cerrados", _cargar_cerrados_disco())
st.session_state.setdefault("observaciones_presupuesto", "")
st.session_state.setdefault("aviso_importacion_pres", "")
st.session_state.setdefault("mensaje_sap", "Listo | 23 rubros oficiales activos")

if not st.session_state.items_presupuesto:
    borrador = _cargar_borrador_presupuesto_disco()
    if borrador and borrador.get("filas"):
        st.session_state.items_presupuesto = borrador["filas"]

MODULOS = ["Orden de pedido", "Presupuestos", "Panel de Vista previa"]

with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.radio("Módulos", MODULOS, key="nav_modulo_radio", on_change=lambda: setattr(st.session_state, "modulo_activo", st.session_state.nav_modulo_radio))
    st.divider()
    with st.expander("Gestionar operaciones (OP)", expanded=False):
        nueva_op = st.text_input("Nueva OP", key="txt_op_sb")
        if st.button("Guardar OP", use_container_width=True) and nueva_op.strip():
            registrar_nueva_operacion(nueva_op)
            limpiar_caches_bd()
            st.rerun()
    with st.expander("Crear nuevo proveedor", expanded=False):
        nuevo_prov = st.text_input("Proveedor", key="txt_prov_sb")
        if st.button("Guardar proveedor", use_container_width=True) and nuevo_prov.strip():
            registrar_proveedor_en_sesion(nuevo_prov)
            limpiar_caches_bd()
            st.rerun()
    if st.button("Refrescar datos", use_container_width=True):
        limpiar_caches_bd()
        st.rerun()

modulo = st.session_state.modulo_activo
operaciones_actuales = get_operaciones_cached()
rubros_actuales = obtener_rubros_actuales()
memoria_pred = get_memoria_cached()

st.markdown(
    f"<div style='background:#1B6B3A;color:#FFF;padding:10px 16px;border-radius:6px;margin-bottom:10px;'>"
    f"<strong>FOSSO - ERP (LOGÍSTICA)</strong> | <span style='color:#FFD1A3;'>{modulo.upper()}</span></div>",
    unsafe_allow_html=True,
)
st.caption(f"Estado: {st.session_state.mensaje_sap}")

if modulo == "Orden de pedido":
    catalogo = get_catalogo_cached()
    nombres_cat = [c["insumo"] for c in catalogo]
    c1, c2, c3, c4 = st.columns([1.8, 1.3, 1.1, 1.1])
    prov_gral = c1.selectbox("Proveedor general", [""] + get_proveedores_cached(), key="prov_ord_gral")
    op_ord = c2.selectbox("OP", operaciones_actuales, key="cc_ord")
    fecha_ord = c3.date_input("Fecha pedido", value=date.today(), key="fp_ord")
    sem_ord = normalizar_semana(c4.text_input("SEM", key="sem_ord"))
    obs_ord = st.text_input("Observaciones", key="obs_ord")

    f1, f2, f3, f4, f5 = st.columns([1.5, 2.2, 0.8, 0.8, 1.0])
    prov_f = f1.selectbox("Proveedor fila", [""] + get_proveedores_cached(), key="prov_ord_f")
    ins_f = f2.selectbox("Insumo", [""] + nombres_cat, key="ins_ord_f")
    und_f = f3.text_input("UM", value="und", key="und_ord_f")
    cnt_f = f4.number_input("CANT", min_value=0.0, value=1.0, key="cnt_ord_f")
    with f5:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("Añadir", type="primary", use_container_width=True) and ins_f:
            st.session_state.items_pedido.append({"PROVEEDOR": prov_f or prov_gral, "INSUMO": ins_f, "UNIDAD": und_f, "CANTIDAD": cnt_f, "OBSERVACIONES": ""})
            st.rerun()

    df_ped = st.data_editor(pd.DataFrame(st.session_state.items_pedido, columns=COLS_ORDEN_DESDE_PRES), num_rows="dynamic", use_container_width=True, key=EDITOR_PEDIDO_KEY)
    if st.button("Guardar orden de pedido", type="primary"):
        items_save = [{"proveedor": r.get("PROVEEDOR") or prov_gral or "SIN PROVEEDOR", "insumo": str(r.get("INSUMO") or "").strip(), "unidad": r.get("UNIDAD") or "und", "cantidad": _parsear_cantidad_coma_excel(r.get("CANTIDAD"), 2), "observaciones": r.get("OBSERVACIONES") or ""} for _, r in df_ped.iterrows() if str(r.get("INSUMO") or "").strip()]
        if sem_ord and items_save:
            cod = guardar_orden_pedido(items_save[0]["proveedor"], "Insumos menores", op_ord, fecha_ord, sem_ord, obs_ord, items_save, True, str(fecha_ord.year))
            limpiar_caches_bd()
            st.success(f"Orden **{cod}** guardada.")
        else:
            st.error("Ingresa SEM y al menos un insumo.")

elif modulo == "Presupuestos":
    catalogo = get_catalogo_cached()
    nombres_cat = [c["insumo"] for c in catalogo]
    tab_carga, tab_guardados = st.tabs(["Cargar y editar", "Presupuestos guardados"])

    with tab_carga:
        if st.session_state.items_presupuesto and st.button("Descartar borrador", key="btn_desc_borr"):
            _borrar_borrador_presupuesto_disco()
            st.session_state.items_presupuesto = []
            st.session_state.filas_calc_pres_actual = []
            st.rerun()

        p1, p2, p3, p4 = st.columns(4)
        sem_p = normalizar_semana(p1.text_input("SEM", key="sem_p"))
        fecha_p = p2.date_input("Fecha", value=date.today(), key="fp_p")
        op_p = p3.selectbox("OP", operaciones_actuales, key="cc_p")
        prov_p = p4.selectbox("Proveedor", [""] + get_proveedores_cached(), key="prov_p")
        anio_p = str(fecha_p.year)

        st.subheader("2. Importar Excel sin rubro (predicción automática)")
        imp1, imp2, imp3 = st.columns([1.3, 1.0, 2.7])
        op_imp = imp1.selectbox("OP Excel", operaciones_actuales, key="op_imp")
        sem_imp = normalizar_semana(imp2.text_input("SEM Excel", value=sem_p, key="sem_imp")) or sem_p or "0"
        arch_up = imp3.file_uploader("Archivo (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_xlsx_p")

        if arch_up is not None and st.button("Importar Excel a vista previa", type="primary"):
            with st.spinner("Leyendo Excel y prediciendo rubros..."):
                df_raw = _leer_excel_rapido(arch_up)
                filas_imp, provs_nuevos = _parsear_excel_migracion_fosso(df_raw, def_sem=sem_imp, def_op=op_imp, def_anio=anio_p)
                for pn in provs_nuevos:
                    if pn not in st.session_state.proveedores_creados_sesion:
                        st.session_state.proveedores_creados_sesion.append(pn)
                st.session_state.items_presupuesto = filas_imp
                if len(filas_imp) <= 500:
                    _guardar_borrador_presupuesto_disco(filas_imp, {"anio": anio_p, "sem": sem_imp, "op": op_imp})
                n_pred = sum(1 for f in filas_imp if str(f.get("PREDICCION_RUBRO") or "").strip())
                st.session_state.aviso_importacion_pres = f"Cargadas {len(filas_imp)} filas ({n_pred} con predicción de rubro)."
            st.rerun()

        if st.session_state.aviso_importacion_pres:
            st.success(st.session_state.aviso_importacion_pres)

        st.subheader("3. Agregar ítem manual")
        r1, r2, r3, r4, r5 = st.columns([2.4, 0.9, 1.0, 1.0, 1.6])
        ins_m = r1.selectbox("Insumo", [""] + nombres_cat, key="ins_m")
        und_m = r2.text_input("UM", value="und", key="und_m")
        cnt_m = r3.number_input("CANT", min_value=0.0, value=1.0, key="cnt_m")
        prec_m = r4.number_input("PRECIO", min_value=0.0, value=float((memoria_pred.get(ins_m) or {}).get("ultimo_precio") or 0.0), key="prec_m")
        rub_m = r5.selectbox("Rubro (23 oficiales)", rubros_actuales, key="rub_m")
        if st.button("Añadir ítem", type="primary") and ins_m:
            tot_m = round(cnt_m * prec_m, 2)
            st.session_state.items_presupuesto.append({
                "Eliminar": False, "AÑO": anio_p, "SEM": sem_p or "0", "OP": op_p,
                "PROVEEDOR": prov_p or "SIN PROVEEDOR", "FACTURA": "", "INSUMO": ins_m,
                "UNIDAD": und_m, "CANTIDAD": cnt_m, "PRECIO": prec_m, "DESCUENTO": 0.0,
                "COSTO SIN IGV": _calcular_sin_igv(tot_m, rub_m), "TOTAL": tot_m,
                "RUBRO": rub_m, "PREDICCION_RUBRO": "", "EERR": obtener_eerr(rub_m),
                "ESTADO PAGO": "Pendiente", "MÉTODO PAGO": "", "OBSERVACIONES": "",
            })
            st.rerun()

        st.subheader("4. Vista previa editable")
        if st.session_state.items_presupuesto:
            filas_norm = [_asegurar_columnas_fila_presupuesto(f) for f in st.session_state.items_presupuesto if isinstance(f, dict)]
            df_base = pd.DataFrame(filas_norm)
            df_edit = st.data_editor(
                df_base,
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                column_config={
                    "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_actuales, required=True),
                    "PREDICCION_RUBRO": st.column_config.TextColumn("SUGERENCIA RUBRO", disabled=True),
                    "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                    "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
                },
                key=EDITOR_PRES_KEY,
            )
            df_work = df_edit.copy()
            if "Eliminar" in df_work.columns:
                df_work = df_work[~df_work["Eliminar"].fillna(False).astype(bool)]
            if "INSUMO" in df_work.columns:
                df_work = df_work[df_work["INSUMO"].fillna("").astype(str).str.strip() != ""].copy()

            if not df_work.empty:
                cant_s = pd.to_numeric(df_work.get("CANTIDAD", 0.0), errors="coerce").fillna(0.0).round(2)
                prec_s = pd.to_numeric(df_work.get("PRECIO", 0.0), errors="coerce").fillna(0.0).round(2)
                desc_s = pd.to_numeric(df_work.get("DESCUENTO", 0.0), errors="coerce").fillna(0.0).round(2)
                tot_s = ((cant_s * prec_s) - desc_s).round(2)
                rub_s = df_work.get("RUBRO", pd.Series(["Insumos menores"] * len(df_work), index=df_work.index)).map(lambda x: _mapear_rubro_oficial(x)[0])
                df_work["RUBRO"] = rub_s
                df_work["TOTAL"] = tot_s
                df_work["COSTO SIN IGV"] = [_calcular_sin_igv(t, r) for t, r in zip(tot_s, rub_s)]
                df_work["EERR"] = rub_s.map(obtener_eerr)

                # Blindaje contra KeyError si la columna no existe en el editor o borrador
                if "PREDICCION_RUBRO" not in df_work.columns:
                    df_work["PREDICCION_RUBRO"] = [
                        _mapear_rubro_oficial(r, ins, p)[1]
                        for r, ins, p in zip(
                            df_work.get("RUBRO", [""] * len(df_work)),
                            df_work.get("INSUMO", [""] * len(df_work)),
                            df_work.get("PROVEEDOR", [""] * len(df_work)),
                        )
                    ]
                else:
                    df_work["PREDICCION_RUBRO"] = df_work["PREDICCION_RUBRO"].fillna("").astype(str)

                df_pred = df_work[df_work["PREDICCION_RUBRO"].str.strip() != ""]
                if not df_pred.empty:
                    cols_pred = [c for c in ["PROVEEDOR", "INSUMO", "RUBRO", "PREDICCION_RUBRO"] if c in df_pred.columns]
                    st.caption(f"Sugerencias de rubro en gris suave ({len(df_pred)} fila(s)):")
                    st.dataframe(
                        df_pred[cols_pred].style.apply(
                            lambda row: ["color: #6b7280; background-color: #f3f4f6; font-style: italic;" for _ in row.index],
                            axis=1,
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )

                st.session_state.filas_calc_pres_actual = [
                    {k: v for k, v in rec.items() if k != "PREDICCION_RUBRO"}
                    for rec in df_work.to_dict("records")
                ]

        filas_calc = st.session_state.filas_calc_pres_actual
        if filas_calc and st.button("Enviar a Panel de Vista previa", type="primary", use_container_width=True):
            df_env = pd.DataFrame(filas_calc).rename(columns={"INSUMO": "Insumo", "UNIDAD": "UM", "CANTIDAD": "CANT"})
            st.session_state.panel_importado_df = df_env
            st.session_state.modulo_activo = "Panel de Vista previa"
            st.session_state.nav_modulo_radio = "Panel de Vista previa"
            st.rerun()

    with tab_guardados:
        regs = _consultar_presupuestos_bd("Todas", "Todos", "Todos", "Todos", "Todos")
        st.dataframe(pd.DataFrame(regs), use_container_width=True, hide_index=True)

elif modulo == "Panel de Vista previa":
    df_panel = st.session_state.panel_importado_df
    if df_panel is None or df_panel.empty:
        st.info("No hay filas en el Panel de Vista previa.")
    else:
        df_panel = df_panel.drop(columns=["PREDICCION_RUBRO"], errors="ignore").copy()
        df_p_edit = st.data_editor(
            df_panel,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={"RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_actuales, required=True)},
            key=EDITOR_PANEL_KEY,
        )
        c1, c2 = st.columns(2)
        excel_bytes = _exportar_presupuesto_excel(df_p_edit, LOGO_PATH)
        c1.download_button("Exportar (.xlsx)", data=excel_bytes, file_name="Reporte_Presupuesto_FOSSO.xlsx", mime=EXCEL_MIME, use_container_width=True)
        if c2.button("Cerrar presupuesto y guardar en BD", type="primary", use_container_width=True):
            filas_bd = _df_a_filas_bd(df_p_edit)
            n_ok = guardar_presupuesto_filas(filas_bd)
            limpiar_caches_bd()
            st.session_state.panel_importado_df = None
            st.session_state.items_presupuesto = []
            st.session_state.filas_calc_pres_actual = []
            _borrar_borrador_presupuesto_disco()
            st.success(f"Cerrado y guardado en BD: {n_ok} fila(s).")
            st.rerun()
