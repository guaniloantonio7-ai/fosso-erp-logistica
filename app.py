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
from exportadores import EXCEL_MIME


def _predecir_rubro_seguro(insumo: str, proveedor: str = "") -> tuple[str, str, float]:
    fn = getattr(_db_mod, "predecir_rubro_insumo", None)
    if callable(fn):
        return fn(insumo, proveedor)
    prov_u = str(proveedor or "").upper()
    if "SANTA ISABEL" in prov_u:
        return ("Panaderia", "Proveedor SANTA ISABEL -> Panaderia", 0.96)
    txt = f"{insumo} {proveedor}".lower()
    reglas = [
        ("EPPS", ("guante", "toca", "cofia", "mascarilla", "epp")),
        ("Gastos logisticos", ("flete", "cochera", "transporte")),
        ("Gas", ("gas", "balon", "balón")),
        ("Limpieza", ("lejia", "lejía", "esponja", "carmelita", "detergente", "limpia todo", "limpia vidrios")),
        ("Descartables", ("botella", "taper", "bolsa", "ziploc")),
        ("Arroz", ("arroz",)),
        ("Azúcar", ("azucar", "azúcar")),
        ("Aceite", ("aceite",)),
        ("Fideos", ("fideo", "tallarin", "tallarín")),
        ("Menestras", ("lenteja", "frejol", "frijol", "trigo moron", "trigo morón")),
        ("Panaderia", ("pan", "harina", "levadura")),
        ("Embutidos", ("hot dog", "chorizo", "jamon", "jamón")),
        ("Cárnicos aves", ("pollo", "gallina", "pavo")),
        ("Cárnicos Res", ("res", "bisteck", "lomo")),
        ("Cárnicos Cerdo", ("cerdo", "chancho", "chuleta")),
        ("Pescado", ("pescado", "tilapia", "marisco")),
        ("Huevos", ("huevo",)),
        ("Lacteos", ("leche", "queso", "mantequilla")),
        ("Kiosco", ("helado", "galleta", "gaseosa")),
        ("Frutas", ("platano", "plátano", "manzana", "naranja", "uva", "fresa")),
        ("Verduras", ("cebolla", "tomate", "papa", "lechuga", "zanahoria")),
        ("Abarrotes", ("sal", "atun", "atún", "gelatina")),
    ]
    for rubro, kws in reglas:
        if any(k in txt for k in kws):
            return (rubro, f"Coincidencia -> {rubro}", 0.85)
    return ("Insumos menores", "Predicción por defecto -> Insumos menores", 0.45)


def obtener_operaciones_actuales() -> list[str]:
    fn = getattr(_db_mod, "obtener_operaciones_actuales", None)
    if callable(fn):
        return fn()
    eliminadas = set(st.session_state.get("operaciones_eliminadas_sesion") or [])
    ops = [str(x).strip().upper() for x in CENTROS_COSTO if str(x).strip().upper() not in eliminadas]
    for extra in st.session_state.get("operaciones_creadas_sesion") or []:
        limpio = str(extra).strip().upper()
        if limpio and limpio not in eliminadas and limpio not in ops:
            ops.append(limpio)
    return ops or ["ACP"]


def registrar_nueva_operacion(nombre: str) -> str:
    fn = getattr(_db_mod, "registrar_nueva_operacion", None)
    if callable(fn):
        return fn(nombre)
    limpio = re.sub(r"\s+", " ", str(nombre or "").strip().upper())
    if not limpio:
        return ""
    eliminadas = st.session_state.setdefault("operaciones_eliminadas_sesion", [])
    if limpio in eliminadas:
        eliminadas.remove(limpio)
    creadas = st.session_state.setdefault("operaciones_creadas_sesion", [])
    if limpio not in creadas:
        creadas.append(limpio)
    return limpio


def eliminar_operacion(nombre: str) -> bool:
    fn = getattr(_db_mod, "eliminar_operacion", None)
    if callable(fn):
        return fn(nombre)
    limpio = re.sub(r"\s+", " ", str(nombre or "").strip().upper())
    if not limpio:
        return False
    actuales = obtener_operaciones_actuales()
    if len(actuales) <= 1 and limpio in actuales:
        return False
    creadas = st.session_state.setdefault("operaciones_creadas_sesion", [])
    if limpio in creadas:
        creadas.remove(limpio)
    eliminadas = st.session_state.setdefault("operaciones_eliminadas_sesion", [])
    if limpio not in eliminadas:
        eliminadas.append(limpio)
    return True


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
RUBROS_EXONERADOS_IGV = {"verduras", "frutas", "tuberculos", "tubérculos"}
ANIOS_BASE = ["2025", "2026", "2027", "2028"]


def _slug_clave(clave: str) -> str:
    return re.sub(r"\W+", "_", str(clave or "").strip()).strip("_") or "cerrado"


def _clave_cerrado_anio(anio: str, op: str, sem: str) -> str:
    a = str(anio or "2026").strip()
    o = _normalizar_op_valor(op, "ACP")
    s = normalizar_semana(sem) or "0"
    return f"{a}|{o} {s}"


def _migrar_cerrados_con_anio(cerrados: dict[str, dict]) -> dict[str, dict]:
    if not isinstance(cerrados, dict):
        return {}
    out: dict[str, dict] = {}
    for _, v in cerrados.items():
        if not isinstance(v, dict):
            continue
        op = _normalizar_op_valor(v.get("op"), "ACP")
        sem = normalizar_semana(v.get("sem")) or "0"
        fecha_c = str(v.get("fecha_cierre") or "")
        anio_raw = str(v.get("anio") or "").strip()
        if not anio_raw:
            m = re.match(r"^(20\d{2})\b", fecha_c)
            anio_raw = m.group(1) if m else "2026"
        clave_nueva = _clave_cerrado_anio(anio_raw, op, sem)
        item = dict(v)
        item["anio"] = anio_raw
        item["op"] = op
        item["sem"] = sem
        item["clave"] = f"{op} {sem}"
        item.setdefault("evidencia_ids", [])
        item.setdefault("evidencias_resumen", "")
        out[clave_nueva] = item
    return out


def _guardar_borrador_presupuesto_disco(filas: list[dict], meta: dict | None = None) -> None:
    try:
        os.makedirs(CARPETA_BORRADORES_LOCAL, exist_ok=True)
        filas_limpias = [{k: v for k, v in (f or {}).items() if k != "PREDICCION_RUBRO"} for f in (filas or [])]
        payload = {"actualizado": str(date.today()), "meta": meta or {}, "filas": filas_limpias}
        tmp_path = f"{RUTA_BORRADOR_PRES}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, default=str)
        os.replace(tmp_path, RUTA_BORRADOR_PRES)
    except Exception:
        pass


def _cargar_borrador_presupuesto_disco() -> dict | None:
    if not os.path.exists(RUTA_BORRADOR_PRES):
        return None
    try:
        with open(RUTA_BORRADOR_PRES, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict) and isinstance(data.get("filas"), list):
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


def _guardar_cerrados_disco(cerrados: dict[str, dict]) -> None:
    try:
        os.makedirs(CARPETA_CERRADOS_LOCAL, exist_ok=True)
        tmp_path = f"{RUTA_CERRADOS_PRES}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(_migrar_cerrados_con_anio(cerrados), f, ensure_ascii=False, default=str)
        os.replace(tmp_path, RUTA_CERRADOS_PRES)
    except Exception:
        pass


def _cargar_cerrados_disco() -> dict[str, dict]:
    if not os.path.exists(RUTA_CERRADOS_PRES):
        return {}
    try:
        with open(RUTA_CERRADOS_PRES, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return _migrar_cerrados_con_anio(data)
    except Exception:
        return {}
    return {}


def _eliminar_cerrado_por_clave(clave: str) -> None:
    cerrados = st.session_state.setdefault("presupuestos_cerrados", {})
    if clave in cerrados:
        del cerrados[clave]
        _guardar_cerrados_disco(cerrados)


def _deduplicar_df_panel(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    work = df.copy()
    subset_cols = [
        c for c in [
            "AÑO", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM",
            "CANT", "PRECIO", "DESCUENTO", "NÚMERO DE FACTURA",
        ]
        if c in work.columns
    ]
    if subset_cols:
        work = work.drop_duplicates(subset=subset_cols, keep="last").reset_index(drop=True)
    return work


def _df_a_filas_bd(
    df_src: pd.DataFrame,
    rubros_act: list[str],
    op_def: str = "ACP",
    sem_def: str = "0",
    anio_def: str = "2026",
) -> list[dict]:
    filas_bd = []
    if df_src is None or df_src.empty:
        return filas_bd

    op_base = _normalizar_op_valor(op_def, "ACP") or "ACP"
    sem_base = normalizar_semana(sem_def) or "0"
    anio_base = str(anio_def or "2026").strip() or "2026"

    for _, r in df_src.iterrows():
        ins = str(r.get("Insumo") if "Insumo" in r else r.get("INSUMO", "") or "").strip()
        if not ins or ins.lower() in {"nan", "none"}:
            continue

        met_raw = str(r.get("MÉTODO PAGO") or "").strip()
        met = "" if met_raw.lower() in {"", "nan", "none"} else met_raw

        est_raw = str(r.get("ESTADO PAGO") or "").strip()
        est = "Pendiente" if not met else (est_raw if est_raw and est_raw.lower() not in {"nan", "none"} else "Cancelado")

        op_val = _normalizar_op_valor(r.get("OP"), op_base) or op_base
        sem_val = normalizar_semana(r.get("SEM")) or sem_base
        anio_raw = str(r.get("AÑO") or r.get("anio") or anio_base).strip()
        anio_val = anio_base if anio_raw.lower() in {"", "nan", "none"} else anio_raw

        obs_txt = str(r.get("OBSERVACIONES") or "").strip()
        if obs_txt.lower() in {"nan", "none"}:
            obs_txt = ""
        ev_txt = str(r.get("EVIDENCIAS") or "").strip()
        if ev_txt.lower() in {"nan", "none"}:
            ev_txt = ""
        doc_respaldo = " | ".join([p for p in [obs_txt, ev_txt] if p and p != "Sin evidencias adjuntas"])

        fac_txt = str(r.get("NÚMERO DE FACTURA") if "NÚMERO DE FACTURA" in r else r.get("FACTURA", "") or "").strip()
        if fac_txt.lower() in {"nan", "none"}:
            fac_txt = ""

        prov_txt = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or "") or "SIN PROVEEDOR"

        und_txt = str(r.get("UM") if "UM" in r else r.get("UNIDAD", "und") or "und").strip()
        if not und_txt or und_txt.lower() in {"nan", "none"}:
            und_txt = "und"

        cant_val = _parsear_cantidad_coma_excel(r.get("CANT") if "CANT" in r else r.get("CANTIDAD", 0.0), 2)
        prec_val = _parsear_cantidad_coma_excel(r.get("PRECIO", 0.0), 2)
        desc_val = _parsear_cantidad_coma_excel(r.get("DESCUENTO", 0.0), 2)
        tot_val = round((cant_val * prec_val) - desc_val, 2)
        rub_val = _mapear_rubro_migracion(r.get("RUBRO"), rubros_act, insumo=ins, proveedor=prov_txt)

        filas_bd.append({
            "anio": anio_val,
            "semana_abastece": sem_val,
            "fecha_pedido": date.today(),
            "fecha_pago": date.today() if est == "Cancelado" else None,
            "estado_pago": est,
            "metodo_pago": met,
            "numero_factura": fac_txt,
            "centro_costo": op_val,
            "rubro": rub_val,
            "proveedor": prov_txt,
            "insumo": ins,
            "unidad": und_txt,
            "cantidad": cant_val,
            "precio": prec_val,
            "descuento": desc_val,
            "total": tot_val,
            "documentos_respaldo": doc_respaldo,
        })
    return filas_bd


def _es_rubro_exonerado_igv(rubro: str) -> bool:
    return str(rubro or "").strip().lower() in RUBROS_EXONERADOS_IGV


def _calcular_sin_igv(total: float, rubro: str) -> float:
    tot = round(float(total or 0.0), 2)
    if tot <= 0:
        return 0.0
    if _es_rubro_exonerado_igv(rubro):
        return tot
    return round(tot / 1.18, 2)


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


def _lista_proveedores_actualizada(proveedores_bd: list[str]) -> list[str]:
    base = ["MAKRO TRUX", "MAKRO CIX", "SHUGUR", "YUGOCORP", "SANTA ISABEL"]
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
    limpiar_caches_bd()


def _sanitizar_semana_key(key_name: str):
    actual = st.session_state.get(key_name, "")
    limpio = normalizar_semana(actual)
    if limpio and actual != limpio:
        st.session_state[key_name] = limpio


def _parsear_cantidad_coma_excel(valor, decimales: int = 2) -> float:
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
    elif "." in txt and txt.count(".") > 1:
        txt = txt.replace(".", "")

    try:
        num = float(txt)
        num = -abs(num) if negativo else num
        return round(num, decimales)
    except ValueError:
        return 0.0


def _fmt_numero_excel(val, decimales: int = 2) -> str:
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
    if re.fullmatch(r"[FEBTfe0-9]{1,4}\s*-\s*\d{1,10}", txt):
        return re.sub(r"\s+", "", txt.upper()), ""
    m = re.search(r"\b([FEBTfe0-9]{1,4}-\d{1,10})\b", txt)
    if m and len(txt) > len(m.group(1)) + 2:
        fac = m.group(1).upper()
        obs = (txt[:m.start()] + txt[m.end():]).strip(" -|/;,")
        return fac, obs
    return "", txt


def _rubros_con_predictivos(rubros_act: list[str]) -> list[str]:
    base = list(rubros_act or [])
    return base if base else [
        "Abarrotes", "Arroz", "Azúcar", "Aceite", "Verduras", "Frutas",
        "Descartables", "Limpieza", "Insumos menores", "Fideos", "Gas",
        "EPPS", "Gastos logisticos", "Embutidos", "Panaderia", "Menestras",
        "Cárnicos aves", "Cárnicos Res", "Cárnicos Cerdo", "Pescado",
        "Huevos", "Kiosco", "Lacteos",
    ]


def _mapear_rubro_migracion(rubro_raw: str, rubros_act: list[str], insumo: str = "", proveedor: str = "") -> str:
    limpio = str(rubro_raw or "").strip()
    clave = limpio.lower()
    opciones = _rubros_con_predictivos(rubros_act)

    if not clave or clave in {"nan", "none", "sin rubro", "por definir"}:
        pred, _, _ = _predecir_rubro_seguro(insumo, proveedor)
        return pred if pred in opciones else "Insumos menores"

    for op in opciones:
        if op.lower() == clave:
            return op

    alias = {
        "carnicos aves": "Cárnicos aves",
        "carnes aves": "Cárnicos aves",
        "pollo": "Cárnicos aves",
        "carnicos res": "Cárnicos Res",
        "carnes res": "Cárnicos Res",
        "res": "Cárnicos Res",
        "carnicos cerdo": "Cárnicos Cerdo",
        "carnes cerdo": "Cárnicos Cerdo",
        "cerdo": "Cárnicos Cerdo",
        "gastos logísticos": "Gastos logisticos",
        "gastos logisticos": "Gastos logisticos",
        "flete": "Gastos logisticos",
        "panadería": "Panaderia",
        "panaderia": "Panaderia",
        "lácteos": "Lacteos",
        "lacteos": "Lacteos",
        "azucar": "Azúcar",
        "pescados": "Pescado",
        "huevo": "Huevos",
    }
    if clave in alias and alias[clave] in opciones:
        return alias[clave]

    pred, _, _ = _predecir_rubro_seguro(insumo, proveedor)
    return pred if pred in opciones else "Insumos menores"


def _normalizar_op_valor(op_val: str, defecto: str = "") -> str:
    txt = str(op_val or "").strip().upper()
    if not txt or txt in {"NAN", "NONE"}:
        return defecto
    if txt in {"UNIF", "UNIFRUTTI"}:
        return "UNIFRUTTI"
    if txt in {"AGROOLMOS", "AGROLMOS"}:
        return "FOODBANK"
    return txt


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


def _extraer_archivos_desde_zip(zip_bytes: bytes) -> dict[str, list[dict]]:
    resultado = {k: [] for k, _ in TIPOS_EVIDENCIA}
    if not zip_bytes:
        return resultado
    mapa_carpeta = {etiqueta.replace("/", "_").replace(" ", "_").lower(): clave for clave, etiqueta in TIPOS_EVIDENCIA}
    try:
        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                partes = info.filename.split("/")
                if len(partes) >= 3 and partes[0] == "evidencias":
                    carp = partes[1].lower()
                    clave = mapa_carpeta.get(carp, "factura")
                    raw = zf.read(info.filename)
                    nombre = os.path.basename(info.filename)
                    resultado[clave].append({"nombre": nombre, "sha256": _hash_bytes(raw), "bytes": raw})
    except Exception:
        pass
    return resultado


def _comprimir_evidencias_zip(evidencias_dict: dict, excel_bytes: bytes | None = None, nombre_excel: str = "Presupuesto.xlsx") -> bytes:
    buf = io.BytesIO()
    hashes_vistos = set()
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
    anio: str = "2026",
    evidencias_previas_zip: bytes | None = None,
) -> dict | None:
    ev_combinada = {k: [] for k, _ in TIPOS_EVIDENCIA}
    if evidencias_previas_zip:
        prev = _extraer_archivos_desde_zip(evidencias_previas_zip)
        for clave in ev_combinada:
            ev_combinada[clave].extend(prev.get(clave) or [])

    total_archivos = 0
    bytes_originales = 0
    for clave, _ in TIPOS_EVIDENCIA:
        ev_combinada[clave].extend(evidencias_dict.get(clave) or [])
        vistos = set()
        lista_limpia = []
        for a in ev_combinada[clave]:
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
        ev_combinada[clave] = lista_limpia

    if total_archivos == 0:
        return None

    zip_bytes = _comprimir_evidencias_zip(ev_combinada)
    zip_hash = _hash_bytes(zip_bytes)
    anio_limpio = str(anio or "2026").strip()
    sem_limpio = normalizar_semana(semana) or "0"
    op_limpio = _normalizar_op_valor(centro_costo, "ACP")

    ruta_local = None
    try:
        os.makedirs(CARPETA_EVIDENCIAS_LOCAL, exist_ok=True)
        nombre_archivo = f"{anio_limpio}_SEM{sem_limpio}_{op_limpio}_{zip_hash}.zip"
        ruta_cand = os.path.join(CARPETA_EVIDENCIAS_LOCAL, nombre_archivo)
        with open(ruta_cand, "wb") as f:
            f.write(zip_bytes)
        ruta_local = ruta_cand
    except Exception:
        ruta_local = None

    registro = {
        "id_paquete": zip_hash,
        "anio": anio_limpio,
        "semana": sem_limpio,
        "centro_costo": op_limpio,
        "proveedor": proveedor or "VARIOS",
        "numero_factura": numero_factura or "",
        "fecha_archivo": str(date.today()),
        "observaciones": observaciones or "",
        "resumen": _construir_resumen_evidencias(ev_combinada),
        "cantidad_archivos": total_archivos,
        "kb_originales": round(bytes_originales / 1024, 1),
        "kb_comprimidos": round(len(zip_bytes) / 1024, 1),
        "zip_bytes": zip_bytes,
        "ruta_local": ruta_local,
    }

    archivo_erp = st.session_state.setdefault("archivo_evidencias_erp", [])
    archivo_erp = [
        x for x in archivo_erp
        if not (
            str(x.get("anio") or "2026") == anio_limpio
            and str(x.get("centro_costo") or "") == op_limpio
            and str(x.get("semana") or "") == sem_limpio
        )
    ]
    archivo_erp.append(registro)
    st.session_state["archivo_evidencias_erp"] = archivo_erp
    return registro


def _obtener_zip_cierre(anio: str, op: str, sem: str) -> bytes | None:
    anio_l = str(anio or "2026").strip()
    op_l = _normalizar_op_valor(op, "ACP")
    sem_l = normalizar_semana(sem) or "0"
    for p in reversed(st.session_state.get("archivo_evidencias_erp") or []):
        if (
            str(p.get("anio") or "2026") == anio_l
            and _normalizar_op_valor(p.get("centro_costo"), "ACP") == op_l
            and (normalizar_semana(p.get("semana")) or "0") == sem_l
        ):
            return p.get("zip_bytes")
    return None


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
    def_anio: str = "2026",
) -> dict:
    if rubros_act is None:
        rubros_act = obtener_rubros_actuales()
    anio_val = str(raw.get("AÑO") or raw.get("anio") or def_anio or "2026").strip()
    sem = (
        normalizar_semana(raw.get("SEM") or raw.get("semana_abastece") or raw.get("semana"))
        or normalizar_semana(def_sem)
        or "0"
    )
    op = _normalizar_op_valor(raw.get("OP") or raw.get("centro_costo") or raw.get("fundo"), def_op) or "ACP"
    prov_raw = raw.get("PROVEEDOR") if "PROVEEDOR" in raw else raw.get("proveedor", def_prov)
    prov = _normalizar_nombre_proveedor(prov_raw) or "SIN PROVEEDOR"
    if prov and prov != "SIN PROVEEDOR" and registrar_prov:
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
    prec = max(0.0, _parsear_cantidad_coma_excel(raw.get("PRECIO") if "PRECIO" in raw else raw.get("precio", 0.0), decimales=2))
    desc = max(0.0, _parsear_cantidad_coma_excel(raw.get("DESCUENTO") if "DESCUENTO" in raw else raw.get("descuento", 0.0), decimales=2))

    rub_raw = str(raw.get("RUBRO") or raw.get("rubro") or "").strip()
    pred_txt = str(raw.get("PREDICCION_RUBRO") or "").strip()
    if not rub_raw or rub_raw.lower() in {"nan", "none", "sin rubro", "por definir"}:
        rub_pred, motivo_pred, conf_pred = _predecir_rubro_seguro(ins, prov)
        rub = _mapear_rubro_migracion(rub_pred, rubros_act, insumo=ins, proveedor=prov)
        pred_txt = f"Sugerido ({int(conf_pred * 100)}%): {motivo_pred}"
    else:
        rub = _mapear_rubro_migracion(rub_raw, rubros_act, insumo=ins, proveedor=prov)
        if rub.lower() != rub_raw.lower() and not pred_txt:
            _, motivo_pred, conf_pred = _predecir_rubro_seguro(ins, prov)
            pred_txt = f"Ajustado ({int(conf_pred * 100)}%): {motivo_pred}"

    eerr = obtener_eerr(rub)

    met_raw = str(raw.get("MÉTODO PAGO") or raw.get("metodo_pago") or def_metodo or "").strip()
    if met_raw.lower() in {"nan", "none", "-", "pendiente"}:
        met_raw = ""
    est_raw = str(raw.get("ESTADO PAGO") or raw.get("estado_pago") or "").strip()
    if not met_raw:
        est = "Pendiente"
        met = ""
    else:
        est = est_raw if est_raw in ESTADOS_PAGO else "Cancelado"
        met = met_raw if met_raw in METODOS_PAGO else METODOS_PAGO[0]

    total_con_igv = (
        _parsear_cantidad_coma_excel(raw.get("TOTAL"), decimales=2)
        if ("TOTAL" in raw and raw.get("TOTAL") not in (None, ""))
        else round((cant * prec) - desc, 2)
    )
    costo_sin_igv = _calcular_sin_igv(total_con_igv, rub)

    return {
        "Eliminar": False,
        "AÑO": anio_val,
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
        "PREDICCION_RUBRO": pred_txt,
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
    def_anio="2026",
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

        prov = _normalizar_nombre_proveedor(c0) or "SIN PROVEEDOR"
        if prov != "SIN PROVEEDOR" and prov not in proveedores_nuevos:
            proveedores_nuevos.append(prov)

        rub_vacio = (not c1) or c1.lower() in {"nan", "none", "sin rubro", "por definir"}
        rub = _mapear_rubro_migracion(c1, rubros_act, insumo=c2, proveedor=prov)
        pred_txt = ""
        if rub_vacio:
            rub_pred, motivo_pred, conf_pred = _predecir_rubro_seguro(c2, prov)
            rub = _mapear_rubro_migracion(rub_pred, rubros_act, insumo=c2, proveedor=prov)
            pred_txt = f"Sugerido ({int(conf_pred * 100)}%): {motivo_pred}"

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
            "AÑO": def_anio,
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
            "PREDICCION_RUBRO": pred_txt,
            "ESTADO PAGO": "Pendiente" if not def_metodo else def_estado,
            "MÉTODO PAGO": def_metodo or "",
            "OBSERVACIONES": obs,
        }, def_sem, def_op, prov, fac, "Pendiente", def_metodo or "", rubros_act=rubros_act, registrar_prov=False, def_anio=def_anio))

    return filas, proveedores_nuevos


def _mostrar_preview_predicciones_gris(df_work: pd.DataFrame) -> None:
    if df_work is None or df_work.empty or "PREDICCION_RUBRO" not in df_work.columns:
        return
    df_pred = df_work[df_work["PREDICCION_RUBRO"].fillna("").astype(str).str.strip() != ""].copy()
    if df_pred.empty:
        return
    cols_show = [c for c in ["PROVEEDOR", "INSUMO", "RUBRO", "PREDICCION_RUBRO"] if c in df_pred.columns]
    st.caption(f"Predicciones detectadas ({len(df_pred)} fila(s) en gris suave) — puedes ajustar el RUBRO en la tabla editable de arriba.")

    def _estilo_gris(row: pd.Series) -> list[str]:
        return ["color: #6b7280; background-color: #f3f4f6; font-style: italic;" for _ in row.index]

    st.dataframe(df_pred[cols_show].style.apply(_estilo_gris, axis=1), use_container_width=True, hide_index=True)


def _leer_excel_rapido(uploaded_file) -> pd.DataFrame:
    nombre = (uploaded_file.name or "").lower()
    bio = io.BytesIO(uploaded_file.getvalue())
    if nombre.endswith(".csv"):
        return pd.read_csv(bio, header=None, dtype=object, sep=None, engine="python")
    return pd.read_excel(bio, header=None, engine="openpyxl")


def _orden_desde_presupuesto_excel(
    filas_calc: list[dict],
    centro_costo: str,
    semana: str,
    fecha_ped: date | None = None,
    obs_gral: str = "",
    anio: str = "2026",
    logo_path: str | None = None,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OrdenPedido"
    ws.views.sheetView[0].showGridLines = True

    verde_fosso = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    fila_zebra = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    borde_gris = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8"),
    )

    ws.row_dimensions[1].height = 46
    ws.row_dimensions[2].height = 14
    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width = 135
            img.height = 52
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A3:E3")
    ws["A3"] = "ORDEN DE PEDIDO - FOSSO"
    ws["A3"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 28

    proveedores_unicos = []
    for x in filas_calc:
        p = _normalizar_nombre_proveedor(x.get("PROVEEDOR") or "")
        if p and p not in proveedores_unicos:
            proveedores_unicos.append(p)
    prov_resumen = ", ".join(proveedores_unicos) if proveedores_unicos else "VARIOS"
    fecha_str = str(fecha_ped or date.today())
    obs_txt = (obs_gral or "").strip() or "—"

    ficha = [
        ("PROVEEDOR(ES)", prov_resumen),
        ("OP", centro_costo or "ACP"),
        ("AÑO", str(anio or "2026")),
        ("FECHA PEDIDO", fecha_str),
        ("SEM", str(semana or "0")),
        ("OBSERVACIONES", obs_txt),
    ]
    for idx_f, (etiqueta, valor) in enumerate(ficha, start=5):
        ws.merge_cells(start_row=idx_f, start_column=2, end_row=idx_f, end_column=5)
        c_lbl = ws.cell(row=idx_f, column=1, value=etiqueta)
        c_lbl.font = Font(name="Calibri", size=10, bold=True, color="1B6B3A")
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")
        c_val = ws.cell(row=idx_f, column=2, value=valor)
        c_val.font = Font(name="Calibri", size=10, color="0F172A")
        c_val.alignment = Alignment(horizontal="left", vertical="center")
        for col_i in range(1, 6):
            ws.cell(row=idx_f, column=col_i).border = borde_gris
        ws.row_dimensions[idx_f].height = 22

    fila_cab = 12
    ws.row_dimensions[fila_cab].height = 28
    for idx_c, col_name in enumerate(COLS_ORDEN_DESDE_PRES, start=1):
        cell = ws.cell(row=fila_cab, column=idx_c, value=col_name)
        cell.fill = verde_fosso
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borde_gris

    fila_actual = fila_cab + 1
    for i_row, x in enumerate(filas_calc):
        cant_num = round(float(x.get("CANTIDAD", 0.0) or 0.0), 2)
        if cant_num.is_integer():
            cant_val = int(cant_num)
            num_fmt = "#,##0"
        else:
            cant_val = cant_num
            num_fmt = "#,##0.00"
        prov_fila = _normalizar_nombre_proveedor(x.get("PROVEEDOR") or "")
        vals = [
            prov_fila,
            str(x.get("INSUMO") or "").strip(),
            str(x.get("UNIDAD") or "und").strip() or "und",
            cant_val,
            str(x.get("OBSERVACIONES") or "").strip(),
        ]
        fill_row = fila_zebra if i_row % 2 == 1 else None
        for idx_c, v in enumerate(vals, start=1):
            cell = ws.cell(row=fila_actual, column=idx_c, value=v)
            cell.font = Font(name="Calibri", size=10, color="0F172A")
            cell.border = borde_gris
            if fill_row:
                cell.fill = fill_row
            if idx_c == 4:
                cell.number_format = num_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif idx_c == 3:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[fila_actual].height = 21
        fila_actual += 1

    anchos = {"A": 24, "B": 44, "C": 14, "D": 14, "E": 32}
    for col_l, w in anchos.items():
        ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _exportar_presupuesto_excel_formato_imagen2(
    df_exp: pd.DataFrame,
    logo_path: str | None,
    filtro_sem: str = "Todas",
    filtro_op: str = "Todos",
    filtro_prov: str = "Todos",
    filtro_rubro: str = "Todos",
    filtro_anio: str = "2026",
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ReportePresupuestos"
    ws.views.sheetView[0].showGridLines = True

    verde_osc = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    coral_cab = PatternFill(start_color="F07167", end_color="F07167", fill_type="solid")
    azul_tot = PatternFill(start_color="00A8FF", end_color="00A8FF", fill_type="solid")
    verde_tot = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    borde = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 24
    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width = 130
            img.height = 46
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A4:P4")
    ws["A4"] = "Reporte de presupuestos - FOSSO"
    ws["A4"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 26

    ws.merge_cells("A5:P5")
    ws["A5"] = f"AÑO: {filtro_anio} | SEM: {filtro_sem} | OP: {filtro_op} | PROVEEDOR: {filtro_prov} | RUBRO: {filtro_rubro}"
    ws["A5"].font = Font(name="Calibri", size=10, color="1E293B")
    ws["A5"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[5].height = 20

    headers = [
        "AÑO", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM", "CANT",
        "PRECIO SIN IGV", "PRECIO", "DESCUENTO", "TOTAL",
        "NÚMERO DE FACTURA", "ESTADO PAGO", "MÉTODO PAGO", "EERR",
    ]
    fila_cab = 7
    ws.row_dimensions[fila_cab].height = 26
    for idx_c, h in enumerate(headers, start=1):
        cell = ws.cell(row=fila_cab, column=idx_c, value=h)
        cell.fill = verde_osc if idx_c in (1, 2, 3, 14, 15, 16) else coral_cab
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = borde

    filas_df = []
    if df_exp is not None and not df_exp.empty:
        for _, r in df_exp.iterrows():
            ins = str(r.get("Insumo") if "Insumo" in r else r.get("INSUMO", "") or "").strip()
            if not ins:
                continue
            rub = str(r.get("RUBRO") or "Insumos menores").strip()
            cant = _parsear_cantidad_coma_excel(r.get("CANT") if "CANT" in r else r.get("CANTIDAD", 0.0), 2)
            prec = _parsear_cantidad_coma_excel(r.get("PRECIO", 0.0), 2)
            desc = _parsear_cantidad_coma_excel(r.get("DESCUENTO", 0.0), 2)
            tot_raw = r.get("TOTAL")
            total = _parsear_cantidad_coma_excel(tot_raw, 2) if (tot_raw is not None and pd.notna(tot_raw) and str(tot_raw).strip() != "") else round((cant * prec) - desc, 2)
            sin_igv = _calcular_sin_igv(total, rub)
            eerr = str(r.get("EERR") or obtener_eerr(rub)).strip()
            filas_df.append({
                "AÑO": str(r.get("AÑO") or r.get("anio") or filtro_anio or "2026"),
                "SEM": str(r.get("SEM") or "0"),
                "OP": str(r.get("OP") or "ACP"),
                "PROVEEDOR": _normalizar_nombre_proveedor(r.get("PROVEEDOR") or ""),
                "RUBRO": rub,
                "Insumo": ins,
                "UM": str(r.get("UM") if "UM" in r else r.get("UNIDAD", "und") or "und"),
                "CANT": cant,
                "PRECIO SIN IGV": sin_igv,
                "PRECIO": prec,
                "DESCUENTO": desc,
                "TOTAL": total,
                "FACTURA": str(r.get("NÚMERO DE FACTURA") if "NÚMERO DE FACTURA" in r else r.get("FACTURA", "") or ""),
                "ESTADO PAGO": str(r.get("ESTADO PAGO") or "Pendiente"),
                "MÉTODO PAGO": str(r.get("MÉTODO PAGO") or ""),
                "EERR": eerr,
            })

    fila_ini = 8
    fila_act = fila_ini
    totales_rubro = {}
    for x in filas_df:
        vals = [
            x["AÑO"], x["SEM"], x["OP"], x["PROVEEDOR"], x["RUBRO"], x["Insumo"], x["UM"],
            x["CANT"], x["PRECIO SIN IGV"], x["PRECIO"], x["DESCUENTO"], x["TOTAL"],
            x["FACTURA"], x["ESTADO PAGO"], x["MÉTODO PAGO"], x["EERR"],
        ]
        for idx_c, v in enumerate(vals, start=1):
            c = ws.cell(row=fila_act, column=idx_c, value=v)
            c.border = borde
            c.font = Font(name="Calibri", size=10, bold=(idx_c == 12), color="0F172A")
            if idx_c == 8:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif idx_c in (9, 10, 11, 12):
                c.number_format = '"S/ "#,##0.00'
                c.alignment = Alignment(horizontal="right", vertical="center")
                if idx_c == 12:
                    c.fill = azul_tot
            elif idx_c in (1, 2, 3, 7, 14):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        totales_rubro[x["RUBRO"]] = round(totales_rubro.get(x["RUBRO"], 0.0) + x["TOTAL"], 2)
        ws.row_dimensions[fila_act].height = 20
        fila_act += 1

    fila_fin = max(fila_ini, fila_act - 1)
    fila_tot = fila_act
    ws.row_dimensions[fila_tot].height = 23
    ws.cell(row=fila_tot, column=1, value="TOTAL FILTRADO").font = Font(name="Calibri", size=10, bold=True)
    for col_i in range(1, 17):
        cell = ws.cell(row=fila_tot, column=col_i)
        cell.fill = azul_tot if col_i == 12 else verde_tot
        cell.border = borde
        if col_i == 8:
            cell.value = f"=SUM(H{fila_ini}:H{fila_fin})"
            cell.number_format = "#,##0.00"
            cell.font = Font(name="Calibri", size=10, bold=True)
        elif col_i in (9, 10, 11, 12):
            col_l = openpyxl.utils.get_column_letter(col_i)
            cell.value = f"=SUM({col_l}{fila_ini}:{col_l}{fila_fin})"
            cell.number_format = '"S/ "#,##0.00'
            cell.font = Font(name="Calibri", size=10, bold=True)

    fila_rub_cab = fila_tot + 2
    ws.cell(row=fila_rub_cab, column=1, value="RUBRO").fill = coral_cab
    ws.cell(row=fila_rub_cab, column=1).font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    ws.cell(row=fila_rub_cab, column=1).border = borde
    ws.cell(row=fila_rub_cab, column=2, value="TOTAL POR RUBRO").fill = verde_osc
    ws.cell(row=fila_rub_cab, column=2).font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    ws.cell(row=fila_rub_cab, column=2).border = borde

    r_idx = fila_rub_cab + 1
    for rub_k, monto_k in totales_rubro.items():
        c1 = ws.cell(row=r_idx, column=1, value=rub_k)
        c2 = ws.cell(row=r_idx, column=2, value=monto_k)
        c1.border = borde
        c2.border = borde
        c2.fill = azul_tot
        c2.number_format = '"S/ "#,##0.00'
        c2.font = Font(name="Calibri", size=10, bold=True)
        r_idx += 1

    ws.auto_filter.ref = f"A{fila_cab}:P{fila_fin}"
    anchos = {
        "A": 10, "B": 12, "C": 13, "D": 22, "E": 22, "F": 34, "G": 11, "H": 12,
        "I": 16, "J": 14, "K": 14, "L": 16, "M": 20, "N": 15, "O": 16, "P": 28,
    }
    for col_l, w in anchos.items():
        ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _firma_df_export(df: pd.DataFrame, extra: str = "") -> str:
    if df is None or df.empty:
        return f"empty|{extra}"
    df_clean = df.drop(columns=["PREDICCION_RUBRO"], errors="ignore")
    payload = df_clean.to_csv(index=False).encode("utf-8", errors="ignore")
    return f"{hashlib.sha256(payload).hexdigest()}|{extra}"


@st.cache_data(show_spinner=False, max_entries=32)
def _excel_cerrado_cached(
    firma_df: str,
    records_json: str,
    logo_path: str | None,
    sem: str,
    op: str,
    prov: str,
    rubro: str,
    anio: str,
) -> bytes:
    df_tmp = pd.DataFrame(json.loads(records_json)) if records_json else pd.DataFrame()
    return _exportar_presupuesto_excel_formato_imagen2(
        df_tmp,
        logo_path,
        filtro_sem=sem,
        filtro_op=op,
        filtro_prov=prov,
        filtro_rubro=rubro,
        filtro_anio=anio,
    )


def _construir_df_fusionado(df_reg: pd.DataFrame) -> pd.DataFrame:
    cols_orden = [
        "ID", "AÑO", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM",
        "CANT", "PRECIO", "DESCUENTO", "COSTO SIN IGV", "TOTAL",
        "NÚMERO DE FACTURA", "OBSERVACIONES", "ESTADO PAGO", "MÉTODO PAGO", "EERR",
    ]
    if df_reg is None or df_reg.empty:
        return pd.DataFrame(columns=cols_orden)
    out = pd.DataFrame()
    out["ID"] = pd.to_numeric(df_reg["id"], errors="coerce").fillna(0).astype(int) if "id" in df_reg else range(1, len(df_reg) + 1)
    out["AÑO"] = df_reg["anio"].fillna("2026").astype(str) if "anio" in df_reg else pd.Series(["2026"] * len(df_reg))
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
    out["COSTO SIN IGV"] = [_calcular_sin_igv(t, r) for t, r in zip(out["TOTAL"], out["RUBRO"])]
    out["NÚMERO DE FACTURA"] = df_reg["FACTURA"].fillna("").astype(str)
    out["OBSERVACIONES"] = df_reg.get("documentos_respaldo", pd.Series([""] * len(df_reg))).fillna("").astype(str)
    out["ESTADO PAGO"] = df_reg.get("estado_pago", pd.Series(["Pendiente"] * len(df_reg))).fillna("Pendiente").astype(str)
    out["MÉTODO PAGO"] = df_reg.get("metodo_pago", pd.Series([""] * len(df_reg))).fillna("").astype(str)
    out["EERR"] = out["RUBRO"].apply(obtener_eerr).astype(str)
    return out[cols_orden]


def _filas_presupuesto_a_df_panel(filas: list[dict], lote_id: str = "", anio_def: str = "2026", evidencias_resumen: str = "") -> pd.DataFrame:
    rows = []
    for x in filas or []:
        ins = str(x.get("INSUMO") or x.get("Insumo") or "").strip()
        if not ins:
            continue
        anio_v = str(x.get("AÑO") or x.get("anio") or anio_def or "2026").strip()
        cant = _parsear_cantidad_coma_excel(x.get("CANTIDAD") if "CANTIDAD" in x else x.get("CANT", 0.0), 2)
        prec = _parsear_cantidad_coma_excel(x.get("PRECIO", 0.0), 2)
        desc = _parsear_cantidad_coma_excel(x.get("DESCUENTO", 0.0), 2)
        tot = round((cant * prec) - desc, 2)
        rub = str(x.get("RUBRO") or "Insumos menores").strip()
        sin_igv = _calcular_sin_igv(tot, rub)
        met = str(x.get("MÉTODO PAGO") or "").strip()
        est = "Pendiente" if not met else str(x.get("ESTADO PAGO") or "Cancelado")
        ev_fila = str(x.get("EVIDENCIAS") or evidencias_resumen or "Sin evidencias adjuntas").strip()
        rows.append({
            "LOTE": lote_id or f"{anio_v} {_normalizar_op_valor(x.get('OP'), 'ACP')} {normalizar_semana(x.get('SEM')) or '0'}",
            "AÑO": anio_v,
            "SEM": normalizar_semana(x.get("SEM")) or "0",
            "OP": _normalizar_op_valor(x.get("OP"), "ACP"),
            "PROVEEDOR": _normalizar_nombre_proveedor(x.get("PROVEEDOR") or "") or "SIN PROVEEDOR",
            "RUBRO": rub,
            "Insumo": ins,
            "UM": str(x.get("UNIDAD") if "UNIDAD" in x else x.get("UM", "und") or "und"),
            "CANT": cant,
            "COSTO SIN IGV": sin_igv,
            "PRECIO": prec,
            "DESCUENTO": desc,
            "TOTAL": tot,
            "NÚMERO DE FACTURA": str(x.get("FACTURA") if "FACTURA" in x else x.get("NÚMERO DE FACTURA", "") or ""),
            "ESTADO PAGO": est,
            "MÉTODO PAGO": met,
            "EERR": str(x.get("EERR") or obtener_eerr(rub)),
            "OBSERVACIONES": str(x.get("OBSERVACIONES") or ""),
            "EVIDENCIAS": ev_fila,
        })
    return pd.DataFrame(rows)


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

st.markdown(
    """
    <style>
    [data-testid="stAppViewContainer"] .main { transition: none !important; }
    .stApp [data-testid="stStatusWidget"] { opacity: 0.45; }
    div[data-testid="stDecoration"] { display: none; }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(ttl=300, show_spinner=False)
def get_operaciones_cached():
    return obtener_operaciones_actuales()


@st.cache_data(ttl=300, show_spinner=False)
def get_catalogo_cached():
    return _obtener_catalogo_bd()


@st.cache_data(ttl=300, show_spinner=False)
def get_proveedores_cached():
    return _obtener_proveedores_bd()


@st.cache_data(ttl=300, show_spinner=False)
def get_semanas_cached():
    semanas_raw = _obtener_semanas_bd()
    limpias = []
    for s in semanas_raw:
        n = normalizar_semana(s)
        if n and n not in limpias:
            limpias.append(n)
    return limpias


@st.cache_data(ttl=300, show_spinner=False)
def get_rubros_cached():
    return _rubros_con_predictivos(obtener_rubros_actuales())


@st.cache_data(ttl=300, show_spinner=False)
def get_memoria_cached():
    return obtener_memoria_predictiva()


@st.cache_data(ttl=300, show_spinner=False)
def get_prov_verduras_cached():
    return obtener_proveedores_verduras()


@st.cache_data(ttl=120, show_spinner=False)
def get_presupuestos_cached(semana, proveedor, centro_costo, metodo_pago, estado_pago):
    sem_filtro = normalizar_semana(semana) if semana and semana != "Todas" else semana
    return _consultar_presupuestos_bd(sem_filtro, proveedor, centro_costo, metodo_pago, estado_pago)


def limpiar_caches_bd():
    get_operaciones_cached.clear()
    get_catalogo_cached.clear()
    get_proveedores_cached.clear()
    get_semanas_cached.clear()
    get_rubros_cached.clear()
    get_memoria_cached.clear()
    get_prov_verduras_cached.clear()
    get_presupuestos_cached.clear()


st.session_state.setdefault("entro_erp", False)
st.session_state.setdefault("modulo_activo", "Orden de pedido")
st.session_state.setdefault("nav_modulo_radio", "Orden de pedido")
st.session_state.setdefault("_ir_modulo_pendiente", None)
st.session_state.setdefault("proveedores_creados_sesion", [])
st.session_state.setdefault("proveedores_verduras_sesion", [])
st.session_state.setdefault("rubros_creados_sesion", [])
st.session_state.setdefault("operaciones_creadas_sesion", [])
st.session_state.setdefault("operaciones_eliminadas_sesion", [])
st.session_state.setdefault("items_pedido", [])
st.session_state.setdefault("cola_nuevos_pedido", [])
st.session_state.setdefault("items_presupuesto", [])
st.session_state.setdefault("cola_nuevos_presupuesto", [])
st.session_state.setdefault("filas_calc_pres_actual", [])
st.session_state.setdefault("historial_panel_vista_previa", [])
st.session_state.setdefault("presupuestos_cerrados", _cargar_cerrados_disco())
st.session_state.setdefault("archivo_evidencias_erp", [])
st.session_state.setdefault("observaciones_presupuesto", "")
st.session_state.setdefault("panel_importado_df", None)
st.session_state.setdefault("ia_semana", "")
st.session_state.setdefault("ia_proveedor", "")
st.session_state.setdefault("ia_factura_num", "")
st.session_state.setdefault("aviso_importacion_pres", "")
st.session_state.setdefault("mensaje_sap", "Listo | Conexión activa con base central")

if not st.session_state.items_presupuesto:
    borrador_prev = _cargar_borrador_presupuesto_disco()
    if borrador_prev and borrador_prev.get("filas"):
        st.session_state.items_presupuesto = borrador_prev["filas"]
        meta_b = borrador_prev.get("meta") or {}
        if meta_b.get("observaciones") and not st.session_state.observaciones_presupuesto:
            st.session_state.observaciones_presupuesto = str(meta_b["observaciones"])
        st.session_state.mensaje_sap = f"Borrador restaurado ({len(borrador_prev['filas'])} ítems · {borrador_prev.get('actualizado', '')})"

MODULOS = ["Orden de pedido", "Presupuestos", "Panel de Vista previa"]

if st.session_state.get("_ir_modulo_pendiente") in MODULOS:
    destino = st.session_state["_ir_modulo_pendiente"]
    st.session_state["modulo_activo"] = destino
    st.session_state["nav_modulo_radio"] = destino
    st.session_state["_ir_modulo_pendiente"] = None


def _sincronizar_modulo_radio():
    st.session_state.modulo_activo = st.session_state.nav_modulo_radio


def _ir_a_modulo(nombre_modulo: str):
    if nombre_modulo in MODULOS:
        st.session_state["_ir_modulo_pendiente"] = nombre_modulo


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


with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.markdown("<h3 style='color:#1B6B3A; margin-bottom:2px;'>FOSSO ERP</h3>", unsafe_allow_html=True)
    st.radio("Módulos", MODULOS, key="nav_modulo_radio", on_change=_sincronizar_modulo_radio)
    st.divider()

    with st.expander("Gestionar operaciones (OP)", expanded=False):
        ops_sidebar = get_operaciones_cached()
        tab_op_crear, tab_op_elim = st.tabs(["Crear", "Eliminar"])
        with tab_op_crear:
            nueva_op_txt = st.text_input("Nombre de la operación", placeholder="Ej. CHAVIMOCHIC", key="txt_crear_op_sidebar")
            if st.button("Guardar operación", type="primary", use_container_width=True, key="btn_crear_op_sidebar"):
                op_ok = registrar_nueva_operacion(nueva_op_txt)
                if op_ok:
                    limpiar_caches_bd()
                    st.session_state.mensaje_sap = f"Operación creada: {op_ok}"
                    st.success(f"Operación '{op_ok}' añadida.")
                    st.rerun()
                else:
                    st.warning("Ingresa un nombre válido.")
        with tab_op_elim:
            if len(ops_sidebar) <= 1:
                st.caption("Debe existir al menos una operación activa.")
            else:
                op_a_borrar = st.selectbox("Operación a eliminar", ops_sidebar, key="sel_del_op_sidebar")
                conf_del_op = st.checkbox(f"Confirmar quitar {op_a_borrar}", key="chk_del_op_sidebar")
                if st.button("Eliminar operación", use_container_width=True, disabled=not conf_del_op, key="btn_del_op_sidebar"):
                    if eliminar_operacion(op_a_borrar):
                        limpiar_caches_bd()
                        st.session_state.mensaje_sap = f"Operación eliminada: {op_a_borrar}"
                        st.success(f"Operación '{op_a_borrar}' quitada de las listas.")
                        st.rerun()

    with st.expander("Crear nuevo proveedor", expanded=False):
        st.text_input("Nombre del proveedor", key="txt_crear_prov_sidebar")
        st.button(
            "Guardar proveedor", type="primary", use_container_width=True,
            on_click=_crear_proveedor_y_limpiar, args=("txt_crear_prov_sidebar", "aviso_crear_prov_sidebar", False),
        )
        if st.session_state.get("aviso_crear_prov_sidebar"):
            st.caption(st.session_state["aviso_crear_prov_sidebar"])
    with st.expander("Crear nuevo rubro", expanded=False):
        nuevo_rub_txt = st.text_input("Nombre del rubro", placeholder="Ej. Lacteos", key="txt_crear_rubro_sidebar")
        if st.button("Guardar rubro", use_container_width=True, key="btn_crear_rubro_sidebar"):
            r_ok = registrar_nuevo_rubro(nuevo_rub_txt)
            if r_ok:
                limpiar_caches_bd()
                st.success(f"Rubro '{r_ok}' agregado.")
                st.rerun()
    st.divider()
    if st.button("Refrescar datos", use_container_width=True):
        limpiar_caches_bd()
        st.rerun()

modulo = st.session_state.modulo_activo
operaciones_actuales = get_operaciones_cached()
rubros_actuales = get_rubros_cached()
memoria_pred = get_memoria_cached()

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


if modulo == "Orden de pedido":
    proveedores_hist = _lista_proveedores_actualizada(get_proveedores_cached())
    proveedores_verduras = get_prov_verduras_cached()
    catalogo = get_catalogo_cached()
    mapa_catalogo = {c["insumo"]: c for c in catalogo}
    nombres_catalogo = list(mapa_catalogo.keys())

    c1, c2, c3, c4 = st.columns([1.8, 1.3, 1.1, 1.1])
    with c1:
        proveedor_general = st.selectbox("Proveedor general (opcional)", [""] + proveedores_hist + proveedores_verduras, key="sel_prov_ord_gral")
    with c2:
        centro_costo = st.selectbox("OP / Centro de costo", operaciones_actuales, key="cc_ord")
    with c3:
        fecha_pedido = st.date_input("Fecha pedido", value=date.today(), key="fp_ord")
    with c4:
        semana_raw = st.text_input("SEM (solo N°)", key="sem_ord_input", on_change=_sanitizar_semana_key, args=("sem_ord_input",))
        semana_abastece = normalizar_semana(semana_raw)

    observaciones = st.text_input("Observaciones generales", key="obs_ord_gral")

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

    if st.session_state.cola_nuevos_pedido:
        st.session_state.items_pedido.extend(st.session_state.cola_nuevos_pedido)
        st.session_state.cola_nuevos_pedido = []
        if EDITOR_PEDIDO_KEY in st.session_state:
            del st.session_state[EDITOR_PEDIDO_KEY]

    st.subheader("Panel de Vista previa")
    df_ped_base = pd.DataFrame(
        st.session_state.items_pedido,
        columns=["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "PRECIO_REF", "VARIACION", "OBSERVACIONES"],
    )
    df_ped_edit = st.data_editor(
        df_ped_base, num_rows="dynamic", use_container_width=True,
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
            prov = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or proveedor_general) or "SIN PROVEEDOR"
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
                anio=str(fecha_pedido.year if fecha_pedido else 2026),
            )
            limpiar_caches_bd()
            st.session_state.mensaje_sap = f"Orden {cod} guardada y enviada a Presupuestos como pendiente"
            st.success(f"Orden **{cod}** guardada.")


elif modulo == "Presupuestos":
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached()) + get_prov_verduras_cached()
    catalogo = get_catalogo_cached()
    nombres_cat_pres = [c["insumo"] for c in catalogo]

    tab_pres_carga, tab_pres_guardados = st.tabs(["Cargar y editar", "Presupuestos guardados (OP y SEM)"])

    with tab_pres_carga:
        borrador_info = _cargar_borrador_presupuesto_disco()
        if borrador_info and borrador_info.get("filas"):
            b_col1, b_col2 = st.columns([4.2, 1.2])
            b_col1.caption(f"Autoguardado activo en disco: {len(borrador_info['filas'])} fila(s) · último respaldo {borrador_info.get('actualizado', '')}.")
            if b_col2.button("Descartar borrador", use_container_width=True, key="btn_descartar_borrador_pres"):
                _borrar_borrador_presupuesto_disco()
                st.session_state.items_presupuesto = []
                st.session_state["filas_calc_pres_actual"] = []
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                st.rerun()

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
            centro_costo_p = st.selectbox("OP / Centro de costo", operaciones_actuales, key="cc_pres")
            prov_ia = _normalizar_nombre_proveedor(st.session_state.ia_proveedor)
            idx_prov = (([""] + todos_proveedores).index(prov_ia)) if prov_ia in todos_proveedores else 0
            proveedor_p = st.selectbox("Proveedor", [""] + todos_proveedores, index=idx_prov, key="prov_pres")

        anio_pres_def = str(fecha_pedido_p.year if fecha_pedido_p else 2026)

        st.divider()
        st.subheader("2. Subir Archivo .xlsx")
        tab_xlsx_p, tab_ia_p = st.tabs(["Archivo .xlsx / .csv", "Analisis con IA"])
        archivo_subido = None

        with tab_xlsx_p:
            imp1, imp2, imp3 = st.columns([1.4, 1.1, 2.5])
            with imp1:
                idx_op_imp = operaciones_actuales.index(centro_costo_p) if centro_costo_p in operaciones_actuales else 0
                op_import_sel = st.selectbox("Fundo / OP del Excel", operaciones_actuales, index=idx_op_imp, key="sel_op_imp_pres")
            with imp2:
                sem_import_raw = st.text_input("SEM del Excel", value=semana_pres or "", placeholder="Ej. 51", key="txt_sem_imp_pres", on_change=_sanitizar_semana_key, args=("txt_sem_imp_pres",))
                sem_import_sel = normalizar_semana(sem_import_raw) or semana_pres or "0"
            with imp3:
                arch_pres_up = st.file_uploader("Selecciona archivo (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_pres_excel")

            if arch_pres_up is not None and st.button("Importar Excel a vista previa", type="primary", key="btn_imp_excel_pres"):
                try:
                    df_raw = _leer_excel_rapido(arch_pres_up)
                    filas_imp, provs_nuevos = _parsear_excel_migracion_fosso(
                        df_raw, rubros_act=rubros_actuales, def_sem=sem_import_sel,
                        def_op=op_import_sel, def_estado="Pendiente", def_metodo="", def_anio=anio_pres_def,
                    )
                    for pn in provs_nuevos:
                        registrar_proveedor_en_sesion(pn)
                    st.session_state.items_presupuesto = filas_imp
                    st.session_state.cola_nuevos_presupuesto = []
                    st.session_state.pop("paquete_descargas_pres", None)
                    if EDITOR_PRES_KEY in st.session_state:
                        del st.session_state[EDITOR_PRES_KEY]
                    _guardar_borrador_presupuesto_disco(
                        filas_imp,
                        meta={"anio": anio_pres_def, "sem": sem_import_sel, "op": op_import_sel, "observaciones": st.session_state.observaciones_presupuesto},
                    )
                    n_pred = sum(1 for f in filas_imp if str(f.get("PREDICCION_RUBRO") or "").strip())
                    st.session_state.aviso_importacion_pres = (
                        f"Se cargaron {len(filas_imp)} filas para **{op_import_sel}** | **{anio_pres_def} · SEM {sem_import_sel}** "
                        f"desde '{arch_pres_up.name}' ({n_pred} rubro(s) sugeridos por predicción)."
                    )
                    st.session_state.mensaje_sap = f"Migrados {len(filas_imp)} ítems ({op_import_sel} · {anio_pres_def} SEM {sem_import_sel})"
                    st.rerun()
                except Exception as exc:
                    st.error(f"Error al leer el Excel: {exc}")

        with tab_ia_p:
            archivo_subido = st.file_uploader("Subir foto o PDF de factura / boleta", type=["png", "jpg", "jpeg", "pdf"], key="up_ia_factura_pres")
            if archivo_subido and st.button("Analizar con IA", type="primary"):
                mime = archivo_subido.type or ("application/pdf" if archivo_subido.name.lower().endswith(".pdf") else "image/jpeg")
                try:
                    resultado = analizar_factura_con_ia(archivo_subido.getvalue(), mime, catalogo)
                    if resultado.get("numero_factura"):
                        st.session_state.ia_factura_num = str(resultado["numero_factura"]).strip()
                    if resultado.get("proveedor_detectado"):
                        st.session_state.ia_proveedor = registrar_proveedor_en_sesion(resultado["proveedor_detectado"])
                    nuevos = []
                    for it in resultado.get("items", []):
                        ins_ia = str(it.get("insumo", "") or "").strip()
                        prov_ia_fila = proveedor_p or st.session_state.ia_proveedor or ""
                        rub_det = _mapear_rubro_migracion(it.get("rubro_sugerido", ""), rubros_actuales, insumo=ins_ia, proveedor=prov_ia_fila)
                        nuevos.append(_normalizar_fila_presupuesto({
                            "AÑO": anio_pres_def, "SEM": semana_pres or "0", "OP": centro_costo_p,
                            "PROVEEDOR": prov_ia_fila,
                            "FACTURA": numero_factura.strip() or st.session_state.ia_factura_num or "",
                            "INSUMO": ins_ia, "UNIDAD": it.get("unidad", "und"),
                            "CANTIDAD": _parsear_cantidad_coma_excel(it.get("cantidad") or 1, decimales=2),
                            "PRECIO": _parsear_cantidad_coma_excel(it.get("precio") or 0, decimales=2),
                            "DESCUENTO": _parsear_cantidad_coma_excel(it.get("descuento") or 0, decimales=2),
                            "RUBRO": rub_det, "ESTADO PAGO": "Pendiente", "MÉTODO PAGO": "",
                        }, rubros_act=rubros_actuales, def_anio=anio_pres_def))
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

        if st.button("Añadir ítem al presupuesto", type="primary") and ins_p:
            prov_pred = proveedor_p or (memoria_pred.get(ins_p) or {}).get("ultimo_proveedor") or ""
            st.session_state.cola_nuevos_presupuesto.append(_normalizar_fila_presupuesto({
                "AÑO": anio_pres_def, "SEM": semana_pres or "0", "OP": centro_costo_p, "PROVEEDOR": prov_pred,
                "FACTURA": numero_factura, "INSUMO": ins_p, "UNIDAD": und_p,
                "CANTIDAD": cant_p, "PRECIO": prec_p, "RUBRO": rub_p,
                "ESTADO PAGO": estado_pago, "MÉTODO PAGO": metodo_pago,
            }, rubros_act=rubros_actuales, def_anio=anio_pres_def))
            _guardar_borrador_presupuesto_disco(
                st.session_state.items_presupuesto + st.session_state.cola_nuevos_presupuesto,
                meta={"anio": anio_pres_def, "sem": semana_pres or "0", "op": centro_costo_p, "observaciones": st.session_state.observaciones_presupuesto},
            )
            st.rerun()

        if st.session_state.cola_nuevos_presupuesto:
            st.session_state.items_presupuesto.extend(st.session_state.cola_nuevos_presupuesto)
            st.session_state.cola_nuevos_presupuesto = []
            if EDITOR_PRES_KEY in st.session_state:
                del st.session_state[EDITOR_PRES_KEY]

        st.subheader("4. Presupuesto")
        _, col_vp_btn = st.columns([4, 1.4])
        with col_vp_btn:
            if st.button("Limpiar vista previa", use_container_width=True, key="btn_limpiar_vp_pres"):
                st.session_state.items_presupuesto = []
                st.session_state.cola_nuevos_presupuesto = []
                st.session_state.aviso_importacion_pres = ""
                st.session_state["filas_calc_pres_actual"] = []
                st.session_state.pop("paquete_descargas_pres", None)
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                _borrar_borrador_presupuesto_disco()
                st.session_state.mensaje_sap = "Vista previa de Presupuesto limpiada"
                st.rerun()

        @st.fragment
        def _render_vista_previa_presupuesto():
            if not st.session_state.items_presupuesto:
                st.info("Aún no hay filas en la vista previa. Sube un Excel en el punto 2 o agrega ítems en el punto 3.")
                st.session_state["filas_calc_pres_actual"] = []
                return

            df_pres_base = pd.DataFrame(st.session_state.items_presupuesto)
            if "PREDICCION_RUBRO" not in df_pres_base.columns:
                df_pres_base["PREDICCION_RUBRO"] = ""

            ops_editor = sorted(set(operaciones_actuales + [str(x) for x in df_pres_base.get("OP", pd.Series()).dropna().tolist() if str(x).strip()]))
            df_pres_edit = st.data_editor(
                df_pres_base, num_rows="dynamic", use_container_width=True, hide_index=True,
                column_config={
                    "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False),
                    "AÑO": st.column_config.TextColumn("AÑO"),
                    "SEM": st.column_config.TextColumn("SEM"),
                    "OP": st.column_config.SelectboxColumn("OP", options=ops_editor, required=True),
                    "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_actuales, required=True),
                    "PREDICCION_RUBRO": st.column_config.TextColumn("SUGERENCIA RUBRO", disabled=True),
                    "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                    "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
                    "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", format="%.2f"),
                    "PRECIO": st.column_config.NumberColumn("PRECIO", format="%.2f"),
                    "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", format="%.2f"),
                    "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f", disabled=True),
                    "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                    "EERR": st.column_config.TextColumn("EERR", disabled=True),
                },
                key=EDITOR_PRES_KEY,
            )

            df_work = df_pres_edit.copy()
            if "Eliminar" in df_work.columns:
                df_work = df_work[~df_work["Eliminar"].fillna(False).astype(bool)]
            df_work = df_work[df_work["INSUMO"].fillna("").astype(str).str.strip() != ""].copy()
            if df_work.empty:
                st.session_state["filas_calc_pres_actual"] = []
                return

            cant_s = pd.to_numeric(df_work["CANTIDAD"], errors="coerce").fillna(0.0).round(2)
            prec_s = pd.to_numeric(df_work["PRECIO"], errors="coerce").fillna(0.0).round(2)
            desc_s = pd.to_numeric(df_work["DESCUENTO"], errors="coerce").fillna(0.0).round(2)
            total_s = ((cant_s * prec_s) - desc_s).round(2)
            rub_s = df_work["RUBRO"].fillna("Insumos menores").astype(str)
            sin_igv_s = pd.Series([_calcular_sin_igv(t, r) for t, r in zip(total_s, rub_s)], index=df_work.index)

            df_work["CANTIDAD"] = cant_s
            df_work["PRECIO"] = prec_s
            df_work["DESCUENTO"] = desc_s
            df_work["TOTAL"] = total_s
            df_work["COSTO SIN IGV"] = sin_igv_s
            df_work["EERR"] = rub_s.map(lambda x: obtener_eerr(x))

            _mostrar_preview_predicciones_gris(df_work)

            total_con_igv = float(total_s.sum())
            total_sin_igv = float(sin_igv_s.sum())
            st.dataframe(pd.DataFrame([
                {"CONCEPTO": "Costo sin IGV", "MONTO": _fmt_soles(total_sin_igv)},
                {"CONCEPTO": "IGV (18% gravado)", "MONTO": _fmt_soles(round(total_con_igv - total_sin_igv, 2))},
                {"CONCEPTO": "Costo con IGV", "MONTO": _fmt_soles(total_con_igv)},
            ]), use_container_width=True, hide_index=True)

            filas_sin_pred = [{k: v for k, v in rec.items() if k != "PREDICCION_RUBRO"} for rec in df_work.to_dict("records")]
            st.session_state["filas_calc_pres_actual"] = filas_sin_pred

        _render_vista_previa_presupuesto()
        filas_calc = st.session_state.get("filas_calc_pres_actual") or st.session_state.get("items_presupuesto") or []

        st.divider()
        st.subheader("5. Documentación de pedido")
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

        mapa_ev = {"factura": ev_fac, "boleta": ev_bol, "detraccion": ev_det, "guia": ev_guia, "cotizacion": ev_cot, "voucher": ev_vouch}
        evidencias_dict = {
            k: [{"nombre": u.name, "sha256": _hash_bytes(u.getvalue()), "bytes": u.getvalue()} for u in (v or [])]
            for k, v in mapa_ev.items()
        }
        resumen_ev_actual = _construir_resumen_evidencias(evidencias_dict)
        obs_pres = st.text_area("Observaciones de evidencia / orden", value=st.session_state.observaciones_presupuesto, key="txt_obs_pres")
        st.session_state.observaciones_presupuesto = obs_pres

        if filas_calc:
            anio_ord_dl = str(filas_calc[0].get("AÑO") or filas_calc[0].get("anio") or anio_pres_def or "2026").strip()
            sem_ord_dl = normalizar_semana(filas_calc[0].get("SEM")) or (semana_pres or "0")
            op_ord_dl = _normalizar_op_valor(filas_calc[0].get("OP"), centro_costo_p)

            if st.button("Generar archivos para descargar (Orden / Excel / ZIP)", use_container_width=True):
                df_exp_fosso = _filas_presupuesto_a_df_panel(filas_calc, lote_id=f"{anio_ord_dl} {op_ord_dl} {sem_ord_dl}", anio_def=anio_ord_dl, evidencias_resumen=resumen_ev_actual)
                excel_pres_bytes = _exportar_presupuesto_excel_formato_imagen2(
                    df_exp_fosso, LOGO_PATH, filtro_sem=sem_ord_dl, filtro_op=op_ord_dl,
                    filtro_prov=proveedor_p or "Todos", filtro_rubro="Todos", filtro_anio=anio_ord_dl,
                )
                orden_xlsx_bytes = _orden_desde_presupuesto_excel(filas_calc, op_ord_dl, sem_ord_dl, fecha_ped=fecha_pedido_p, obs_gral=obs_pres.strip(), anio=anio_ord_dl, logo_path=LOGO_PATH)
                zip_bytes = _comprimir_evidencias_zip(evidencias_dict, excel_bytes=excel_pres_bytes, nombre_excel=f"Reporte_Presupuesto_{anio_ord_dl}_{op_ord_dl}_Sem{sem_ord_dl}.xlsx")
                st.session_state["paquete_descargas_pres"] = {
                    "anio": anio_ord_dl, "op": op_ord_dl, "sem": sem_ord_dl,
                    "orden_xlsx": orden_xlsx_bytes, "excel_pres": excel_pres_bytes, "zip": zip_bytes,
                }

            paq_dl = st.session_state.get("paquete_descargas_pres")
            if paq_dl:
                d1, d2, d3 = st.columns(3)
                d1.download_button("Descargar Orden (.xlsx)", data=paq_dl["orden_xlsx"], file_name=f"OrdenPedido_{paq_dl['anio']}_{paq_dl['op']}_Sem{paq_dl['sem']}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                d2.download_button("Descargar Presupuesto (.xlsx)", data=paq_dl["excel_pres"], file_name=f"Reporte_Presupuesto_{paq_dl['anio']}_{paq_dl['op']}_Sem{paq_dl['sem']}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                d3.download_button("Descargar Excel + Evidencias (.zip)", data=paq_dl["zip"], file_name=f"Presupuesto_Evidencias_{paq_dl['anio']}_{paq_dl['op']}_Sem{paq_dl['sem']}.zip", mime="application/zip", use_container_width=True)

        if filas_calc and st.button("Enviar a Panel de Vista previa", type="primary", use_container_width=True):
            anio_lote = str(filas_calc[0].get("AÑO") or filas_calc[0].get("anio") or anio_pres_def or "2026").strip()
            sem_lote = normalizar_semana(filas_calc[0].get("SEM")) or (semana_pres or "0")
            op_lote = _normalizar_op_valor(filas_calc[0].get("OP"), centro_costo_p)
            lote_nombre = f"{anio_lote} · {op_lote} {sem_lote}"

            zip_prev = _obtener_zip_cierre(anio_lote, op_lote, sem_lote)
            paquete_ev = _archivar_evidencias_en_memoria_erp(
                sem_lote, op_lote, proveedor_p, numero_factura, evidencias_dict,
                obs_pres.strip(), anio=anio_lote, evidencias_previas_zip=zip_prev,
            )
            resumen_ev_panel = paquete_ev["resumen"] if paquete_ev else "Sin evidencias adjuntas"

            df_envio = _deduplicar_df_panel(
                _filas_presupuesto_a_df_panel(filas_calc, lote_id=lote_nombre, anio_def=anio_lote, evidencias_resumen=resumen_ev_panel)
            )
            st.session_state.panel_importado_df = df_envio
            st.session_state["historial_panel_vista_previa"] = [{
                "lote": lote_nombre, "anio": anio_lote, "fecha": str(date.today()),
                "sem": sem_lote, "op": op_lote, "filas": df_envio.to_dict("records"),
            }]
            st.session_state.mensaje_sap = f"Enviado a Panel de Vista previa: {lote_nombre}"
            _ir_a_modulo("Panel de Vista previa")
            st.rerun()

    with tab_pres_guardados:
        st.subheader("Presupuestos guardados (solo consulta por OP y SEM)")
        semanas_bd_p = get_semanas_cached()
        fg1, fg2, fg3 = st.columns([1.5, 1.5, 2.0])
        gf_op = fg1.selectbox("Operación / Fundo (OP)", ["Todos"] + operaciones_actuales, key="gf_op_pres")
        gf_sem = fg2.selectbox("Semana (SEM)", ["Todas"] + semanas_bd_p, key="gf_sem_pres")
        gf_prov = fg3.selectbox("Proveedor", ["Todos"] + todos_proveedores, key="gf_prov_pres")

        regs_guardados = get_presupuestos_cached(gf_sem, gf_prov, gf_op, "Todos", "Todos")
        if regs_guardados:
            df_g = pd.DataFrame(regs_guardados)
            df_g["SEM"] = df_g["semana_abastece"].apply(normalizar_semana)
            df_g["OP"] = df_g["centro_costo"].apply(lambda x: _normalizar_op_valor(x, ""))
            df_g["PROVEEDOR"] = df_g["proveedor"].apply(_normalizar_nombre_proveedor)
            df_g["FACTURA"] = df_g["numero_factura"].fillna("")
            df_g_view = _construir_df_fusionado(df_g).drop(columns=["ID"], errors="ignore")
            tot_g = float(df_g_view["TOTAL"].sum())
            sin_igv_g = float(df_g_view["COSTO SIN IGV"].sum())
            gm1, gm2, gm3 = st.columns(3)
            gm1.metric("Costo sin IGV", _fmt_soles(sin_igv_g))
            gm2.metric("IGV (18% gravado)", _fmt_soles(tot_g - sin_igv_g))
            gm3.metric("Costo con IGV", _fmt_soles(tot_g))
            st.dataframe(df_g_view, use_container_width=True, hide_index=True)
        else:
            st.info("No hay presupuestos guardados para el filtro seleccionado.")


elif modulo == "Panel de Vista previa":
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached()) + get_prov_verduras_cached()
    semanas_bd = get_semanas_cached()
    historial_lotes = st.session_state.get("historial_panel_vista_previa") or []
    cerrados_dict: dict[str, dict] = _migrar_cerrados_con_anio(st.session_state.setdefault("presupuestos_cerrados", {}))
    st.session_state["presupuestos_cerrados"] = cerrados_dict

    st.subheader("Panel de Vista previa — Monitoreo y cierres")

    anios_en_cerrados = sorted({str(v.get("anio") or "2026") for v in cerrados_dict.values()})
    anios_opts = sorted(set(ANIOS_BASE + anios_en_cerrados))
    idx_anio_def = anios_opts.index("2026") if "2026" in anios_opts else 0

    col_anio_lbl, col_anio_sel, col_anio_info = st.columns([0.9, 1.3, 3.8])
    col_anio_lbl.markdown("<div style='padding-top:8px;'><strong>Año cierre:</strong></div>", unsafe_allow_html=True)
    anio_sel = col_anio_sel.selectbox("Año cierre", anios_opts, index=idx_anio_def, key="vp_anio_sel", label_visibility="collapsed")
    cerrados_anio = {k: v for k, v in cerrados_dict.items() if str(v.get("anio") or "2026") == str(anio_sel)}
    col_anio_info.caption(f"Cierres detectados en {anio_sel}: {len(cerrados_anio)}")

    tabs_vp = st.tabs(["Panel activo", "Cierres archivados"])

    with tabs_vp[0]:
        _, top_limpiar = st.columns([4.5, 1.3])
        with top_limpiar:
            if st.button("Limpiar tabla de vista previa", use_container_width=True, key="btn_limpiar_panel_vp"):
                st.session_state.panel_importado_df = None
                st.session_state["historial_panel_vista_previa"] = []
                st.session_state.items_presupuesto = []
                st.session_state.cola_nuevos_presupuesto = []
                st.session_state["filas_calc_pres_actual"] = []
                if EDITOR_PANEL_KEY in st.session_state:
                    del st.session_state[EDITOR_PANEL_KEY]
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                _borrar_borrador_presupuesto_disco()
                st.session_state.mensaje_sap = "Tabla de vista previa limpiada"
                st.rerun()

        df_base_panel = pd.DataFrame()
        partes_df = []
        if st.session_state.panel_importado_df is not None and not st.session_state.panel_importado_df.empty:
            partes_df.append(st.session_state.panel_importado_df.copy())
        elif historial_lotes:
            for lote in historial_lotes:
                if lote.get("filas"):
                    partes_df.append(pd.DataFrame(lote["filas"]))
        if partes_df:
            df_base_panel = _deduplicar_df_panel(pd.concat(partes_df, ignore_index=True))

        if df_base_panel.empty:
            st.info(f"El panel está limpio. Envía un presupuesto desde **Presupuestos** o revisa **Cierres archivados** ({anio_sel}).")
        else:
            for col_def, val_def in [
                ("AÑO", str(anio_sel)), ("SEM", "0"), ("OP", "ACP"), ("PROVEEDOR", ""), ("RUBRO", "Insumos menores"),
                ("Insumo", ""), ("UM", "und"), ("CANT", 0.0), ("COSTO SIN IGV", 0.0),
                ("PRECIO", 0.0), ("DESCUENTO", 0.0), ("TOTAL", 0.0),
                ("NÚMERO DE FACTURA", ""), ("ESTADO PAGO", "Pendiente"),
                ("MÉTODO PAGO", ""), ("EERR", ""), ("OBSERVACIONES", ""), ("EVIDENCIAS", "Sin evidencias adjuntas"),
            ]:
                if col_def not in df_base_panel.columns:
                    df_base_panel[col_def] = val_def

            df_base_panel = df_base_panel.drop(columns=["PREDICCION_RUBRO"], errors="ignore")
            df_base_panel["AÑO"] = df_base_panel["AÑO"].fillna(str(anio_sel)).astype(str)
            df_base_panel["SEM"] = df_base_panel["SEM"].apply(normalizar_semana)
            df_base_panel["OP"] = df_base_panel["OP"].apply(lambda x: _normalizar_op_valor(x, "ACP"))
            df_base_panel["PROVEEDOR"] = df_base_panel["PROVEEDOR"].apply(lambda x: _normalizar_nombre_proveedor(x) or "SIN PROVEEDOR")
            df_base_panel["ESTADO PAGO"] = df_base_panel["ESTADO PAGO"].fillna("Pendiente").astype(str)
            df_base_panel["MÉTODO PAGO"] = df_base_panel["MÉTODO PAGO"].fillna("").astype(str)
            df_base_panel["EVIDENCIAS"] = df_base_panel["EVIDENCIAS"].fillna("Sin evidencias adjuntas").astype(str)

            sem_opts = ["Todas"] + sorted([s for s in set(semanas_bd + df_base_panel["SEM"].dropna().tolist()) if s])
            op_opts = ["Todos"] + sorted([o for o in set(operaciones_actuales + df_base_panel["OP"].dropna().tolist()) if o])
            prov_opts = ["Todos"] + sorted([p for p in set(todos_proveedores + df_base_panel["PROVEEDOR"].dropna().tolist()) if p])
            rub_opts = ["Todos"] + sorted([r for r in set(rubros_actuales + df_base_panel["RUBRO"].dropna().tolist()) if r])

            f1, f2, f3, f4, f5, f6 = st.columns(6)
            f_sem = f1.selectbox("SEM", sem_opts, key="vp_f_sem")
            f_cc = f2.selectbox("OP / Centro de costo", op_opts, key="vp_f_cc")
            f_prov = f3.selectbox("Proveedor", prov_opts, key="vp_f_prov")
            f_rub = f4.selectbox("Rubro", rub_opts, key="vp_f_rub")
            f_mp = f5.selectbox("Método de pago", ["Todos", ""] + METODOS_PAGO, key="vp_f_mp")
            f_ep = f6.selectbox("Estado de pago", ["Todos"] + ESTADOS_PAGO, key="vp_f_ep")

            df_filt = df_base_panel.copy()
            if f_sem != "Todas":
                df_filt = df_filt[df_filt["SEM"] == f_sem]
            if f_cc != "Todos":
                df_filt = df_filt[df_filt["OP"] == f_cc]
            if f_prov != "Todos":
                df_filt = df_filt[df_filt["PROVEEDOR"] == f_prov]
            if f_rub != "Todos":
                df_filt = df_filt[df_filt["RUBRO"] == f_rub]
            if f_mp != "Todos":
                df_filt = df_filt[df_filt["MÉTODO PAGO"] == f_mp]
            if f_ep != "Todos":
                df_filt = df_filt[df_filt["ESTADO PAGO"] == f_ep]

            if df_filt.empty:
                st.warning("No hay registros con esa combinación de filtros.")
            else:
                ops_editor_panel = sorted(set(operaciones_actuales + [str(x) for x in df_filt["OP"].dropna().tolist() if str(x).strip()]))
                df_panel_edit = st.data_editor(
                    df_filt, num_rows="dynamic", use_container_width=True, hide_index=True,
                    column_config={
                        "AÑO": st.column_config.TextColumn("AÑO"),
                        "OP": st.column_config.SelectboxColumn("OP", options=ops_editor_panel, required=True),
                        "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_actuales, required=True),
                        "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                        "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
                        "CANT": st.column_config.NumberColumn("CANT", format="%.2f"),
                        "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f", disabled=True),
                        "PRECIO": st.column_config.NumberColumn("PRECIO", format="%.2f"),
                        "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", format="%.2f"),
                        "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                    },
                    key=EDITOR_PANEL_KEY,
                )

                cant_e = pd.to_numeric(df_panel_edit["CANT"], errors="coerce").fillna(0.0).round(2)
                prec_e = pd.to_numeric(df_panel_edit["PRECIO"], errors="coerce").fillna(0.0).round(2)
                desc_e = pd.to_numeric(df_panel_edit["DESCUENTO"], errors="coerce").fillna(0.0).round(2)
                tot_e = ((cant_e * prec_e) - desc_e).round(2)
                rub_e = df_panel_edit["RUBRO"].fillna("Insumos menores").astype(str)
                sin_igv_e = pd.Series([_calcular_sin_igv(t, r) for t, r in zip(tot_e, rub_e)], index=df_panel_edit.index)

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Ítems", len(df_panel_edit))
                m2.metric("Costo sin IGV", _fmt_soles(sin_igv_e.sum()))
                m3.metric("IGV (18% gravado)", _fmt_soles(tot_e.sum() - sin_igv_e.sum()))
                m4.metric("Costo con IGV", _fmt_soles(tot_e.sum()))

                firma_m = _firma_df_export(df_panel_edit, f"{anio_sel}|{f_sem}|{f_cc}|{f_prov}|{f_rub}")
                excel_monitoreo = _excel_cerrado_cached(
                    firma_m,
                    df_panel_edit.to_json(orient="records", force_ascii=False),
                    LOGO_PATH, f_sem, f_cc, f_prov, f_rub, str(anio_sel),
                )
                c_exp, c_save, c_cerrar = st.columns(3)
                with c_exp:
                    st.download_button("Exportar presupuesto filtrado (.xlsx)", data=excel_monitoreo, file_name=f"Reporte_Presupuestos_{anio_sel}_{f_cc}_Sem{f_sem}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                with c_save:
                    if st.button("Guardar cambios filtrados en BD", use_container_width=True):
                        filas_rep = _df_a_filas_bd(df_panel_edit, rubros_actuales, anio_def=str(anio_sel))
                        if filas_rep:
                            guardar_presupuesto_filas(filas_rep, anio_def=str(anio_sel))
                            limpiar_caches_bd()
                            st.success(f"Se guardaron {len(filas_rep)} filas en la base de datos ({anio_sel}).")
                            st.rerun()
                with c_cerrar:
                    if st.button("Cerrar presupuesto", type="primary", use_container_width=True):
                        df_cierre = df_panel_edit.copy()
                        df_cierre["OP"] = df_cierre["OP"].apply(lambda x: _normalizar_op_valor(x, "ACP"))
                        df_cierre["SEM"] = df_cierre["SEM"].apply(lambda x: normalizar_semana(x) or "0")
                        df_cierre = df_cierre[df_cierre["Insumo"].fillna("").astype(str).str.strip() != ""]

                        claves_cerradas = []
                        for (op_g, sem_g), grp in df_cierre.groupby(["OP", "SEM"]):
                            clave_c = _clave_cerrado_anio(anio_sel, op_g, sem_g)
                            ev_ids = [
                                p["id_paquete"] for p in (st.session_state.get("archivo_evidencias_erp") or [])
                                if str(p.get("anio") or "2026") == str(anio_sel)
                                and _normalizar_op_valor(p.get("centro_costo"), "ACP") == op_g
                                and (normalizar_semana(p.get("semana")) or "0") == sem_g
                            ]
                            ev_res = " | ".join(sorted(set(grp.get("EVIDENCIAS", pd.Series([""])).fillna("").astype(str).tolist()))) if "EVIDENCIAS" in grp.columns else ""
                            grp_limpio = grp.drop(columns=["PREDICCION_RUBRO"], errors="ignore")
                            cerrados_dict[clave_c] = {
                                "clave": f"{op_g} {sem_g}", "anio": str(anio_sel), "op": op_g,
                                "sem": sem_g, "fecha_cierre": str(date.today()),
                                "filas": grp_limpio.to_dict("records"),
                                "evidencia_ids": ev_ids,
                                "evidencias_resumen": ev_res,
                            }
                            filas_bd_grp = _df_a_filas_bd(grp_limpio, rubros_actuales, op_def=op_g, sem_def=sem_g, anio_def=str(anio_sel))
                            if filas_bd_grp:
                                guardar_presupuesto_filas(filas_bd_grp, anio_def=str(anio_sel))
                            claves_cerradas.append(f"{anio_sel} · {op_g} {sem_g}")

                        st.session_state["presupuestos_cerrados"] = cerrados_dict
                        limpiar_caches_bd()
                        _guardar_cerrados_disco(cerrados_dict)

                        st.session_state.panel_importado_df = None
                        st.session_state["historial_panel_vista_previa"] = []
                        st.session_state.items_presupuesto = []
                        st.session_state.cola_nuevos_presupuesto = []
                        st.session_state["filas_calc_pres_actual"] = []
                        if EDITOR_PANEL_KEY in st.session_state:
                            del st.session_state[EDITOR_PANEL_KEY]
                        if EDITOR_PRES_KEY in st.session_state:
                            del st.session_state[EDITOR_PRES_KEY]
                        _borrar_borrador_presupuesto_disco()

                        st.session_state.mensaje_sap = f"Cerrado y guardado en BD: {', '.join(claves_cerradas)}"
                        st.rerun()

    with tabs_vp[1]:
        if not cerrados_anio:
            st.info(f"No hay semanas cerradas registradas para el año **{anio_sel}**.")
        else:
            ops_anio = sorted({str(v.get("op") or "ACP") for v in cerrados_anio.values()})
            s_col1, s_col2, s_col3 = st.columns([1.4, 1.4, 3.2])
            sel_op_arch = s_col1.selectbox("OP / Centro de costo", ["Todas"] + ops_anio, key=f"arch_op_{anio_sel}")
            candidatos_arch = [(k, v) for k, v in cerrados_anio.items() if sel_op_arch == "Todas" or str(v.get("op") or "") == sel_op_arch]
            candidatos_arch.sort(key=lambda kv: (str(kv[1].get("op") or ""), int(kv[1].get("sem") or 0) if str(kv[1].get("sem") or "").isdigit() else 0))
            etiquetas_arch = {k: f"{v.get('op')} · SEM {v.get('sem')} ({len(v.get('filas') or [])} ítems)" for k, v in candidatos_arch}
            claves_arch = [k for k, _ in candidatos_arch]
            clave_cerrada = s_col2.selectbox("Semana cerrada", claves_arch, format_func=lambda k: etiquetas_arch.get(k, k), key=f"arch_sem_{anio_sel}")
            s_col3.caption("Tip: selector por OP/SEM evita saturar la pantalla cuando haya decenas de semanas.")

            paquete_c = cerrados_anio.get(clave_cerrada) or {}
            etiqueta_c = f"{paquete_c.get('op', 'ACP')} {paquete_c.get('sem', '0')}"
            slug_c = _slug_clave(clave_cerrada)

            st.caption(f"Presupuesto cerrado **{anio_sel} · {etiqueta_c}** · Fecha cierre: {paquete_c.get('fecha_cierre', '')}")
            col_del_chk, col_del_btn = st.columns([4.2, 1.4])
            with col_del_chk:
                conf_del = st.checkbox(f"Confirmar eliminar {anio_sel} · {etiqueta_c}", key=f"chk_del_{slug_c}")
            with col_del_btn:
                if st.button("Eliminar semana cerrada", use_container_width=True, disabled=not conf_del, key=f"btn_del_{slug_c}"):
                    _eliminar_cerrado_por_clave(clave_cerrada)
                    st.session_state.mensaje_sap = f"Semana cerrada eliminada: {anio_sel} · {etiqueta_c}"
                    st.rerun()

            df_c_base = pd.DataFrame(list(paquete_c.get("filas") or []))
            if df_c_base.empty:
                st.info("Esta semana cerrada no tiene filas registradas.")
            else:
                for col_def, val_def in [
                    ("AÑO", str(paquete_c.get("anio") or anio_sel)), ("SEM", str(paquete_c.get("sem") or "0")),
                    ("OP", str(paquete_c.get("op") or "ACP")), ("PROVEEDOR", ""), ("RUBRO", "Insumos menores"),
                    ("Insumo", ""), ("UM", "und"), ("CANT", 0.0), ("COSTO SIN IGV", 0.0),
                    ("PRECIO", 0.0), ("DESCUENTO", 0.0), ("TOTAL", 0.0),
                    ("NÚMERO DE FACTURA", ""), ("ESTADO PAGO", "Pendiente"),
                    ("MÉTODO PAGO", ""), ("EERR", ""), ("OBSERVACIONES", ""), ("EVIDENCIAS", "Sin evidencias adjuntas"),
                ]:
                    if col_def not in df_c_base.columns:
                        df_c_base[col_def] = val_def

                df_c_base = df_c_base.drop(columns=["PREDICCION_RUBRO"], errors="ignore").reset_index(drop=True)
                df_c_base["AÑO"] = df_c_base["AÑO"].fillna(str(anio_sel)).astype(str)
                df_c_base["PROVEEDOR"] = df_c_base["PROVEEDOR"].apply(lambda x: _normalizar_nombre_proveedor(x) or "SIN PROVEEDOR")
                df_c_base["RUBRO"] = df_c_base["RUBRO"].fillna("Insumos menores").astype(str)
                df_c_base["ESTADO PAGO"] = df_c_base["ESTADO PAGO"].fillna("Pendiente").astype(str)
                df_c_base["MÉTODO PAGO"] = df_c_base["MÉTODO PAGO"].fillna("").astype(str)
                df_c_base["EVIDENCIAS"] = df_c_base["EVIDENCIAS"].fillna("Sin evidencias adjuntas").astype(str)

                prov_c_opts = ["Todos"] + sorted({p for p in df_c_base["PROVEEDOR"].tolist() if p})
                rub_c_opts = ["Todos"] + sorted({r for r in df_c_base["RUBRO"].tolist() if r})
                met_c_opts = ["Todos"] + sorted({m for m in df_c_base["MÉTODO PAGO"].tolist() if m}) + ([""] if "" in df_c_base["MÉTODO PAGO"].tolist() else [])
                est_c_opts = ["Todos"] + sorted({e for e in df_c_base["ESTADO PAGO"].tolist() if e})

                fc1, fc2, fc3, fc4, fc5 = st.columns([1.3, 1.2, 1.2, 1.1, 1.5])
                sel_prov_c = fc1.selectbox("Proveedor", prov_c_opts, key=f"flt_c_prov_{slug_c}")
                sel_rub_c = fc2.selectbox("Rubro", rub_c_opts, key=f"flt_c_rub_{slug_c}")
                sel_met_c = fc3.selectbox("Método de pago", met_c_opts, key=f"flt_c_met_{slug_c}")
                sel_est_c = fc4.selectbox("Estado de pago", est_c_opts, key=f"flt_c_est_{slug_c}")
                txt_bus_c = fc5.text_input("Buscar insumo / factura", key=f"flt_c_txt_{slug_c}").strip().lower()

                mask_c = pd.Series(True, index=df_c_base.index)
                if sel_prov_c != "Todos":
                    mask_c &= df_c_base["PROVEEDOR"].eq(sel_prov_c)
                if sel_rub_c != "Todos":
                    mask_c &= df_c_base["RUBRO"].eq(sel_rub_c)
                if sel_met_c != "Todos":
                    mask_c &= df_c_base["MÉTODO PAGO"].eq(sel_met_c)
                if sel_est_c != "Todos":
                    mask_c &= df_c_base["ESTADO PAGO"].eq(sel_est_c)
                if txt_bus_c:
                    mask_c &= (
                        df_c_base["Insumo"].astype(str).str.lower().str.contains(txt_bus_c, na=False)
                        | df_c_base["NÚMERO DE FACTURA"].astype(str).str.lower().str.contains(txt_bus_c, na=False)
                    )

                df_c_filt = df_c_base[mask_c].copy()
                indices_visibles = list(df_c_filt.index)

                if df_c_filt.empty:
                    st.warning("No hay registros en este cierre que coincidan con los filtros.")
                else:
                    ops_editor_c = sorted(set(operaciones_actuales + [str(x) for x in df_c_filt["OP"].dropna().tolist() if str(x).strip()]))
                    df_c_edit = st.data_editor(
                        df_c_filt, num_rows="dynamic", use_container_width=True, hide_index=True,
                        column_config={
                            "AÑO": st.column_config.TextColumn("AÑO"),
                            "OP": st.column_config.SelectboxColumn("OP", options=ops_editor_c, required=True),
                            "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_actuales, required=True),
                            "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                            "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO),
                            "CANT": st.column_config.NumberColumn("CANT", format="%.2f"),
                            "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f", disabled=True),
                            "PRECIO": st.column_config.NumberColumn("PRECIO", format="%.2f"),
                            "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", format="%.2f"),
                            "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f", disabled=True),
                        },
                        key=f"{EDITOR_CERRADO_KEY}_{slug_c}",
                    )

                    cant_c = pd.to_numeric(df_c_edit.get("CANT", 0.0), errors="coerce").fillna(0.0).round(2)
                    prec_c = pd.to_numeric(df_c_edit.get("PRECIO", 0.0), errors="coerce").fillna(0.0).round(2)
                    desc_c = pd.to_numeric(df_c_edit.get("DESCUENTO", 0.0), errors="coerce").fillna(0.0).round(2)
                    tot_c = ((cant_c * prec_c) - desc_c).round(2)
                    rub_c = df_c_edit.get("RUBRO", pd.Series(["Insumos menores"] * len(df_c_edit))).fillna("Insumos menores").astype(str)
                    sin_igv_c = pd.Series([_calcular_sin_igv(t, r) for t, r in zip(tot_c, rub_c)], index=df_c_edit.index)

                    cm1, cm2, cm3, cm4 = st.columns(4)
                    cm1.metric("Ítems", len(df_c_edit))
                    cm2.metric("Costo sin IGV", _fmt_soles(sin_igv_c.sum()))
                    cm3.metric("IGV (18% gravado)", _fmt_soles(tot_c.sum() - sin_igv_c.sum()))
                    cm4.metric("Costo con IGV", _fmt_soles(tot_c.sum()))

                    ca1, ca2, ca3 = st.columns(3)
                    with ca1:
                        if st.button("Guardar cambios en cerrado", type="primary", use_container_width=True, key=f"btn_save_c_{slug_c}"):
                            df_merged = df_c_base.copy()
                            edit_records = df_c_edit.to_dict("records")
                            df_merged = df_merged.drop(index=[i for i in indices_visibles if i in df_merged.index])
                            if edit_records:
                                df_merged = pd.concat([df_merged, pd.DataFrame(edit_records)], ignore_index=True)
                            cerrados_dict[clave_cerrada]["filas"] = df_merged.to_dict("records")
                            st.session_state["presupuestos_cerrados"] = cerrados_dict
                            _guardar_cerrados_disco(cerrados_dict)
                            filas_bd_c = _df_a_filas_bd(df_merged, rubros_actuales, op_def=str(paquete_c.get("op") or "ACP"), sem_def=str(paquete_c.get("sem") or "0"), anio_def=str(paquete_c.get("anio") or anio_sel))
                            if filas_bd_c:
                                guardar_presupuesto_filas(filas_bd_c, anio_def=str(paquete_c.get("anio") or anio_sel))
                                limpiar_caches_bd()
                            st.session_state.mensaje_sap = f"Cambios guardados en {anio_sel} · {etiqueta_c} y BD"
                            st.success(f"Cambios guardados en **{anio_sel} · {etiqueta_c}**.")
                            st.rerun()
                    with ca2:
                        op_c_val = str(paquete_c.get("op") or "ACP")
                        sem_c_val = str(paquete_c.get("sem") or "0")
                        anio_c_val = str(paquete_c.get("anio") or anio_sel)
                        firma_c = _firma_df_export(df_c_edit, f"{anio_c_val}|{op_c_val}|{sem_c_val}|{sel_prov_c}|{sel_rub_c}")
                        excel_cerrado = _excel_cerrado_cached(
                            firma_c,
                            df_c_edit.to_json(orient="records", force_ascii=False),
                            LOGO_PATH, sem_c_val, op_c_val, sel_prov_c, sel_rub_c, anio_c_val,
                        )
                        st.download_button("Exportar cerrado (.xlsx)", data=excel_cerrado, file_name=f"Cerrado_{anio_sel}_{etiqueta_c.replace(' ', '_')}.xlsx", mime=EXCEL_MIME, use_container_width=True, key=f"dl_c_{slug_c}")
                    with ca3:
                        if st.button("Reabrir a panel activo", use_container_width=True, key=f"btn_reabrir_c_{slug_c}"):
                            st.session_state.panel_importado_df = _deduplicar_df_panel(df_c_edit.copy())
                            st.session_state.mensaje_sap = f"Reabierto en Panel activo: {anio_sel} · {etiqueta_c}"
                            st.rerun()

                st.divider()
                st.markdown(f"**Adjuntar / actualizar documentación posterior al cierre — {anio_sel} · {etiqueta_c}**")
                op_c_val = str(paquete_c.get("op") or "ACP")
                sem_c_val = str(paquete_c.get("sem") or "0")
                anio_c_val = str(paquete_c.get("anio") or anio_sel)
                zip_actual_c = _obtener_zip_cierre(anio_c_val, op_c_val, sem_c_val)
                if paquete_c.get("evidencias_resumen"):
                    st.caption(f"Evidencias actuales: {paquete_c['evidencias_resumen']}")

                tipos_up_c = ["pdf", "png", "jpg", "jpeg", "xlsx", "xls"]
                ec1, ec2, ec3 = st.columns(3)
                with ec1:
                    ev_c_fac = st.file_uploader("Factura", type=tipos_up_c, accept_multiple_files=True, key=f"ev_c_fac_{slug_c}")
                    ev_c_guia = st.file_uploader("Guía", type=tipos_up_c, accept_multiple_files=True, key=f"ev_c_guia_{slug_c}")
                with ec2:
                    ev_c_bol = st.file_uploader("Boleta", type=tipos_up_c, accept_multiple_files=True, key=f"ev_c_bol_{slug_c}")
                    ev_c_cot = st.file_uploader("Cotización", type=tipos_up_c, accept_multiple_files=True, key=f"ev_c_cot_{slug_c}")
                with ec3:
                    ev_c_det = st.file_uploader("Detracción", type=tipos_up_c, accept_multiple_files=True, key=f"ev_c_det_{slug_c}")
                    ev_c_vouch = st.file_uploader("Voucher", type=tipos_up_c, accept_multiple_files=True, key=f"ev_c_vouch_{slug_c}")

                ev_c_dict = {
                    k: [{"nombre": u.name, "sha256": _hash_bytes(u.getvalue()), "bytes": u.getvalue()} for u in (v or [])]
                    for k, v in {
                        "factura": ev_c_fac, "boleta": ev_c_bol, "detraccion": ev_c_det,
                        "guia": ev_c_guia, "cotizacion": ev_c_cot, "voucher": ev_c_vouch,
                    }.items()
                }
                col_ev_btn, col_ev_dl, col_ev_zip_xlsx = st.columns([1.8, 1.5, 1.9])
                with col_ev_btn:
                    if st.button("Guardar evidencias y actualizar ZIP", type="primary", use_container_width=True, key=f"btn_ev_c_{slug_c}"):
                        paq_upd = _archivar_evidencias_en_memoria_erp(
                            semana=sem_c_val,
                            centro_costo=op_c_val,
                            proveedor=sel_prov_c if sel_prov_c != "Todos" else "VARIOS",
                            numero_factura=txt_bus_c.upper(),
                            evidencias_dict=ev_c_dict,
                            observaciones=f"Actualización post-cierre {anio_c_val} · {etiqueta_c}",
                            anio=anio_c_val,
                            evidencias_previas_zip=zip_actual_c,
                        )
                        if paq_upd:
                            cerrados_dict[clave_cerrada]["evidencias_resumen"] = paq_upd["resumen"]
                            ids_prev = list(cerrados_dict[clave_cerrada].get("evidencia_ids") or [])
                            if paq_upd["id_paquete"] not in ids_prev:
                                ids_prev.append(paq_upd["id_paquete"])
                            cerrados_dict[clave_cerrada]["evidencia_ids"] = ids_prev

                            filas_act = cerrados_dict[clave_cerrada].get("filas") or []
                            for f_row in filas_act:
                                f_row["EVIDENCIAS"] = paq_upd["resumen"]
                                f_row["AÑO"] = anio_c_val
                                f_row["OP"] = op_c_val
                                f_row["SEM"] = sem_c_val
                            cerrados_dict[clave_cerrada]["filas"] = filas_act

                            st.session_state["presupuestos_cerrados"] = cerrados_dict
                            _guardar_cerrados_disco(cerrados_dict)
                            filas_bd_ev = _df_a_filas_bd(
                                pd.DataFrame(filas_act), rubros_actuales,
                                op_def=op_c_val, sem_def=sem_c_val, anio_def=anio_c_val,
                            )
                            if filas_bd_ev:
                                guardar_presupuesto_filas(filas_bd_ev, anio_def=anio_c_val)
                                limpiar_caches_bd()
                            st.session_state.mensaje_sap = f"Evidencias actualizadas en {anio_c_val} · {etiqueta_c}"
                            st.success("Evidencias guardadas en el ZIP y sincronizadas en el cierre.")
                            st.rerun()
                        else:
                            st.warning("Selecciona al menos un archivo para adjuntar.")
                with col_ev_dl:
                    zip_desc_c = _obtener_zip_cierre(anio_c_val, op_c_val, sem_c_val)
                    if zip_desc_c:
                        st.download_button(
                            "Descargar ZIP evidencias",
                            data=zip_desc_c,
                            file_name=f"Evidencias_{anio_c_val}_{etiqueta_c.replace(' ', '_')}.zip",
                            mime="application/zip",
                            use_container_width=True,
                            key=f"dl_zip_c_{slug_c}",
                        )
                with col_ev_zip_xlsx:
                    firma_ev_adj = "|".join(
                        f"{k}:{','.join(a['sha256'] for a in lst)}"
                        for k, lst in ev_c_dict.items() if lst
                    )
                    firma_zip_actual = f"{firma_c}|{firma_ev_adj}|{_hash_bytes(zip_actual_c or b'')}"
                    zip_state_key = f"zip_listo_{slug_c}"
                    zip_cache_obj = st.session_state.get(zip_state_key)
                    if not zip_cache_obj or zip_cache_obj.get("firma") != firma_zip_actual:
                        if st.button("Preparar ZIP (Excel + Adjuntos)", use_container_width=True, key=f"prep_zip_c_{slug_c}"):
                            ev_combinadas_export = _extraer_archivos_desde_zip(zip_actual_c or b"")
                            for clave_e, lista_e in ev_c_dict.items():
                                ev_combinadas_export.setdefault(clave_e, []).extend(lista_e)
                            zip_excel_ev_bytes = _comprimir_evidencias_zip(
                                ev_combinadas_export,
                                excel_bytes=excel_cerrado,
                                nombre_excel=f"Reporte_Presupuesto_{anio_c_val}_{op_c_val}_Sem{sem_c_val}.xlsx",
                            )
                            st.session_state[zip_state_key] = {"firma": firma_zip_actual, "bytes": zip_excel_ev_bytes}
                            st.rerun()
                    else:
                        st.download_button(
                            "Exportar ZIP (Excel + Adjuntos)",
                            data=zip_cache_obj["bytes"],
                            file_name=f"Presupuesto_Evidencias_{anio_c_val}_{op_c_val}_Sem{sem_c_val}.zip",
                            mime="application/zip",
                            use_container_width=True,
                            key=f"dl_zip_xlsx_c_{slug_c}",
                        )

    with st.expander("Archivo comprimido de evidencias en el ERP (descarga diferida)"):
        paquetes = st.session_state.get("archivo_evidencias_erp") or []
        if not paquetes:
            st.info("Aún no hay paquetes de evidencias archivados en esta sesión.")
        else:
            ef1, ef2, ef3 = st.columns([1.2, 1.4, 1.4])
            ef_anio = ef1.selectbox("Año", ["Todos"] + sorted({str(p.get("anio") or "2026") for p in paquetes}), key="ev_flt_anio")
            ef_op = ef2.selectbox("OP", ["Todos"] + sorted({str(p.get("centro_costo") or "") for p in paquetes if p.get("centro_costo")}), key="ev_flt_op")
            ef_sem = ef3.selectbox("SEM", ["Todas"] + sorted({str(p.get("semana") or "") for p in paquetes if p.get("semana")}), key="ev_flt_sem")

            paquetes_filt = [
                p for p in reversed(paquetes)
                if (ef_anio == "Todos" or str(p.get("anio") or "2026") == ef_anio)
                and (ef_op == "Todos" or str(p.get("centro_costo") or "") == ef_op)
                and (ef_sem == "Todas" or str(p.get("semana") or "") == ef_sem)
            ]
            for p in paquetes_filt:
                c_txt, c_dl = st.columns([4, 1.5])
                c_txt.markdown(f"**{p.get('anio', '2026')} · SEM {p['semana']} | {p['centro_costo']} | {p['proveedor']}** — {p['resumen']} (`{p['cantidad_archivos']} archivo(s)`, `{_fmt_numero_excel(p['kb_originales'], 1)} KB → {_fmt_numero_excel(p['kb_comprimidos'], 1)} KB`)")
                c_dl.download_button("Descargar .zip", data=p["zip_bytes"], file_name=f"Evidencias_{p.get('anio', '2026')}_SEM{p['semana']}_{p['centro_costo']}_{p['id_paquete']}.zip", mime="application/zip", key=f"dl_zip_{p['id_paquete']}", use_container_width=True)
