import base64
import hashlib
import inspect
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
from openpyxl.utils import get_column_letter
import streamlit as st
import streamlit.components.v1 as components

import db as _db_mod
from ia_factura import analizar_factura_con_ia
from exportadores import EXCEL_MIME


def _db_get(name: str, default=None):
    return getattr(_db_mod, name, default)


def _fallback_normalizar_semana(val) -> str:
    txt = "".join(ch for ch in str(val or "") if ch.isdigit())
    return txt.lstrip("0") or ("0" if txt else "")


def _fallback_obtener_eerr(rubro: str) -> str:
    return ""


def _fallback_lista_vacia() -> list:
    return []


def _fallback_dict_vacio(*args, **kwargs) -> dict:
    return {}


def _fallback_bool_false(*args, **kwargs) -> bool:
    return False


def _fallback_predecir_rubro(insumo: str = "", proveedor: str = ""):
    return ("Insumos menores", "Sin regla previa", 0.0)


RUBROS_OFICIALES = _db_get("RUBROS_OFICIALES", [
    "Abarrotes", "Carnes", "Verduras", "Frutas", "Lácteos",
    "Bebidas", "Limpieza", "Insumos menores",
])
PROVEEDORES_MAESTROS = _db_get("PROVEEDORES_MAESTROS", [])
CENTROS_COSTO = _db_get("CENTROS_COSTO", ["ACP"])
ESTADOS_PAGO = _db_get("ESTADOS_PAGO", ["Pendiente", "Cancelado"])

normalizar_semana = _db_get("normalizar_semana", _fallback_normalizar_semana)
obtener_eerr = _db_get("obtener_eerr", _fallback_obtener_eerr)
obtener_rubros_actuales = _db_get("obtener_rubros_actuales", lambda: list(RUBROS_OFICIALES))
registrar_nuevo_rubro = _db_get("registrar_nuevo_rubro", lambda *a, **kw: None)
obtener_proveedores_verduras = _db_get("obtener_proveedores_verduras", _fallback_lista_vacia)
obtener_memoria_predictiva = _db_get("obtener_memoria_predictiva", _fallback_dict_vacio)
_obtener_catalogo_bd = _db_get("obtener_catalogo", _fallback_lista_vacia)
_obtener_proveedores_bd = _db_get("obtener_proveedores_pedidos", _fallback_lista_vacia)
registrar_proveedor_en_sesion = _db_get("registrar_proveedor_en_sesion", lambda nombre, *a, **kw: str(nombre or "").strip())
guardar_orden_pedido = _db_get("guardar_orden_pedido", lambda *a, **kw: "ORD-LOCAL")
guardar_presupuesto_filas = _db_get("guardar_presupuesto_filas", lambda *a, **kw: False)
_consultar_presupuestos_bd = _db_get("consultar_presupuestos", _fallback_lista_vacia)
_obtener_semanas_bd = _db_get("obtener_semanas_presupuestos", _fallback_lista_vacia)
predecir_rubro_insumo = _db_get("predecir_rubro_insumo", _fallback_predecir_rubro)


def _fallback_cargar_cierres_desde_presupuestos_bd(anio_def: str = "2026") -> dict:
    regs = _consultar_presupuestos_bd("Todas", "Todos", "Todos", "Todos", "Todos") or []
    paquetes = {}
    for r in regs:
        if not isinstance(r, dict):
            continue
        ins = str(r.get("insumo") or r.get("Insumo") or r.get("INSUMO") or "").strip()
        if not ins:
            continue
        op = str(r.get("centro_costo") or r.get("OP") or "ACP").strip().upper() or "ACP"
        sem = normalizar_semana(str(r.get("semana_abastece") or r.get("SEM") or "0").strip()) or "0"
        anio = str(r.get("anio") or r.get("AÑO") or anio_def or "2026").strip() or "2026"
        clave = f"{anio}|{op} {sem}"
        cant = float(r.get("cantidad") or r.get("CANT") or 0.0)
        prec = float(r.get("precio") or r.get("PRECIO") or 0.0)
        desc = float(r.get("descuento") or r.get("DESCUENTO") or 0.0)
        tot_raw = r.get("total") if r.get("total") is not None else r.get("TOTAL")
        tot = float(tot_raw) if tot_raw is not None and str(tot_raw).strip() != "" else round((cant * prec) - desc, 2)
        rub = str(r.get("rubro") or r.get("RUBRO") or "Insumos menores").strip() or "Insumos menores"
        fila = {
            "AÑO": anio,
            "SEM": sem,
            "OP": op,
            "PROVEEDOR": str(r.get("proveedor") or r.get("PROVEEDOR") or "").strip(),
            "RUBRO": rub,
            "Insumo": ins,
            "UM": str(r.get("unidad") or r.get("UM") or "und").strip() or "und",
            "CANT": cant,
            "PRECIO": prec,
            "DESCUENTO": desc,
            "TOTAL": tot,
            "NÚMERO DE FACTURA": str(r.get("numero_factura") or r.get("NÚMERO DE FACTURA") or "").strip(),
            "ESTADO PAGO": str(r.get("estado_pago") or r.get("ESTADO PAGO") or "Pendiente").strip(),
            "MÉTODO PAGO": str(r.get("metodo_pago") or r.get("MÉTODO PAGO") or "").strip(),
            "EERR": obtener_eerr(rub),
            "OBSERVACIONES": str(r.get("documentos_respaldo") or r.get("OBSERVACIONES") or "").strip(),
        }
        if clave not in paquetes:
            paquetes[clave] = {
                "clave": f"{op} {sem}",
                "anio": anio,
                "op": op,
                "sem": sem,
                "fecha_cierre": str(r.get("fecha_pedido") or date.today()),
                "filas": [],
            }
        paquetes[clave]["filas"].append(fila)
    return paquetes


cargar_cerrados_bd = _db_get("cargar_cerrados_bd", _fallback_dict_vacio)
guardar_cerrado_bd = _db_get("guardar_cerrado_bd", _fallback_bool_false)
eliminar_cerrado_bd = _db_get("eliminar_cerrado_bd", _fallback_bool_false)
cargar_cierres_desde_presupuestos_bd = _db_get(
    "cargar_cierres_desde_presupuestos_bd",
    _fallback_cargar_cierres_desde_presupuestos_bd,
)

METODOS_PAGO_FOSSO = [
    "tarjeta Sr Milagros",
    "telecrédito",
    "Caja chica",
    "Caja pilar",
    "Otros metodos",
]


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
CARPETA_BORRADORES_LOCAL = "borradores_erp"
RUTA_BORRADOR_PRES = os.path.join(CARPETA_BORRADORES_LOCAL, "borrador_presupuesto.json")
CARPETA_CERRADOS_LOCAL = "cerrados_erp"
RUTA_CERRADOS_PRES = os.path.join(CARPETA_CERRADOS_LOCAL, "presupuestos_cerrados.json")
COLS_ORDEN_DESDE_PRES = ["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]
RUBROS_EXONERADOS_IGV = {"verduras", "frutas", "tuberculos", "tubérculos"}
ANIOS_BASE = ["2025", "2026", "2027", "2028"]


def _limpiar_evidencias_sesion() -> None:
    st.session_state["evidencias_sesion_cache"] = {k: [] for k, _ in TIPOS_EVIDENCIA}
    for k_up in ["ev_factura", "ev_boleta", "ev_detraccion", "ev_guia", "ev_cotizacion", "ev_voucher"]:
        st.session_state.pop(k_up, None)


def _rubros_oficiales_lista() -> list[str]:
    return list(RUBROS_OFICIALES)


def _catalogo_rubros_combinado(rubros_actuales: list[str] | None = None, df_extra: pd.DataFrame | None = None) -> list[str]:
    extras = []
    if df_extra is not None and not df_extra.empty and "RUBRO" in df_extra.columns:
        extras = [r for r in df_extra["RUBRO"].dropna().astype(str).map(str.strip).tolist() if r]
    combinados = list(rubros_actuales or []) + list(RUBROS_OFICIALES or []) + extras
    limpios = []
    vistos = set()
    for r in combinados:
        txt = str(r or "").strip()
        if not txt:
            continue
        k = txt.lower()
        if k not in vistos:
            vistos.add(k)
            limpios.append(txt)
    return sorted(limpios, key=lambda x: x.lower())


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


def _normalizar_nombre_proveedor(nombre: str, permitir_vacio: bool = True) -> str:
    txt = str(nombre or "").strip()
    if not txt or txt.lower() in {"nan", "none", "sin proveedor", "sin proveedor."}:
        return "" if permitir_vacio else ""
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
        txt = txt.replace(".", "").replace(",", ".") if txt.rfind(",") > txt.rfind(".") else txt.replace(",", "")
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


def _es_rubro_exonerado_igv(rubro: str) -> bool:
    return str(rubro or "").strip().lower() in RUBROS_EXONERADOS_IGV


def _calcular_sin_igv(total: float, rubro: str) -> float:
    tot = round(float(total or 0.0), 2)
    if tot <= 0:
        return 0.0
    if _es_rubro_exonerado_igv(rubro):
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
                    clave = mapa_carpeta.get(partes[1].lower(), "factura")
                    raw = zf.read(info.filename)
                    resultado[clave].append({"nombre": os.path.basename(info.filename), "sha256": _hash_bytes(raw), "bytes": raw})
    except Exception:
        pass
    return resultado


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
                nombre_seguro = os.path.basename(arch.get("nombre") or f"{clave}_adjunto")
                zf.writestr(f"evidencias/{carpeta}/{nombre_seguro}", raw)
    return buf.getvalue()


def _fusionar_evidencias_dicts(*dicts: dict) -> dict[str, list[dict]]:
    out = {k: [] for k, _ in TIPOS_EVIDENCIA}
    vistos_por_clave = {k: set() for k, _ in TIPOS_EVIDENCIA}
    for d in dicts:
        if not isinstance(d, dict):
            continue
        for k, _ in TIPOS_EVIDENCIA:
            for a in d.get(k) or []:
                raw = a.get("bytes")
                if not raw:
                    continue
                h = a.get("sha256") or _hash_bytes(raw)
                if h in vistos_por_clave[k]:
                    continue
                vistos_por_clave[k].add(h)
                out[k].append({"nombre": a.get("nombre") or f"{k}_adjunto", "sha256": h, "bytes": raw})
    return out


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
    prev = _extraer_archivos_desde_zip(evidencias_previas_zip) if evidencias_previas_zip else {}
    ev_combinada = _fusionar_evidencias_dicts(prev, evidencias_dict)
    total_archivos = sum(len(v) for v in ev_combinada.values())
    bytes_originales = sum(len(a["bytes"]) for v in ev_combinada.values() for a in v)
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
        "proveedor": _normalizar_nombre_proveedor(proveedor) or "VARIOS",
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


def _slug_clave(clave: str) -> str:
    return re.sub(r"\W+", "_", str(clave or "").strip()).strip("_") or "cerrado"


def _clave_cerrado_anio(anio: str, op: str, sem: str) -> str:
    return f"{str(anio or '2026').strip()}|{_normalizar_op_valor(op, 'ACP')} {normalizar_semana(sem) or '0'}"


def _migrar_cerrados_con_anio(cerrados: dict[str, dict]) -> dict[str, dict]:
    if not isinstance(cerrados, dict):
        return {}
    out: dict[str, dict] = {}
    for _, v in cerrados.items():
        if not isinstance(v, dict):
            continue
        op = _normalizar_op_valor(v.get("op"), "ACP")
        sem = normalizar_semana(v.get("sem")) or "0"
        anio_raw = str(v.get("anio") or "").strip() or "2026"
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


def _asegurar_columnas_fila_presupuesto(fila: dict) -> dict:
    out = dict(fila or {})
    ins = str(out.get("INSUMO") or "").strip()
    prov = _normalizar_nombre_proveedor(out.get("PROVEEDOR") or "")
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
        limpias = [{k: v for k, v in (f or {}).items() if k not in ("PREDICCION_RUBRO", "Eliminar")} for f in (filas or [])]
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


def _guardar_cerrados_disco(cerrados: dict[str, dict]) -> None:
    migrados = _migrar_cerrados_con_anio(cerrados)
    try:
        os.makedirs(CARPETA_CERRADOS_LOCAL, exist_ok=True)
        tmp = f"{RUTA_CERRADOS_PRES}.tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(migrados, f, ensure_ascii=False, default=str)
        os.replace(tmp, RUTA_CERRADOS_PRES)
    except Exception:
        pass


def _cargar_cerrados_disco() -> dict[str, dict]:
    if not os.path.exists(RUTA_CERRADOS_PRES):
        return {}
    try:
        with open(RUTA_CERRADOS_PRES, "r", encoding="utf-8") as f:
            data = json.load(f)
        return _migrar_cerrados_con_anio(data) if isinstance(data, dict) else {}
    except Exception:
        return {}


def _cargar_cerrados_persistentes() -> dict[str, dict]:
    bd_cerrados = _migrar_cerrados_con_anio(cargar_cerrados_bd() or {})
    disco_cerrados = _cargar_cerrados_disco()
    bd_presupuestos = _migrar_cerrados_con_anio(cargar_cierres_desde_presupuestos_bd("2026") or {})

    fusion = {**bd_presupuestos, **disco_cerrados, **bd_cerrados}

    if disco_cerrados and not bd_cerrados:
        for k, v in disco_cerrados.items():
            guardar_cerrado_bd(k, v)
    if bd_cerrados and bd_cerrados != disco_cerrados:
        _guardar_cerrados_disco(fusion)
    return fusion


def _persistir_cerrado_permanente(clave: str, paquete: dict) -> None:
    cerrados = _migrar_cerrados_con_anio(st.session_state.setdefault("presupuestos_cerrados", {}))
    cerrados[clave] = paquete
    st.session_state["presupuestos_cerrados"] = cerrados
    guardar_cerrado_bd(clave, paquete)
    _guardar_cerrados_disco(cerrados)


def _eliminar_cerrado_por_clave(clave: str) -> None:
    cerrados = _migrar_cerrados_con_anio(st.session_state.setdefault("presupuestos_cerrados", {}))
    if clave in cerrados:
        del cerrados[clave]
        st.session_state["presupuestos_cerrados"] = cerrados
        eliminar_cerrado_bd(clave)
        _guardar_cerrados_disco(cerrados)


def _deduplicar_df_panel(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    work = df.drop(columns=["PREDICCION_RUBRO", "Eliminar"], errors="ignore").copy()
    subset_cols = [
        c for c in ["AÑO", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM", "CANT", "PRECIO", "DESCUENTO", "NÚMERO DE FACTURA"]
        if c in work.columns
    ]
    if subset_cols:
        work = work.drop_duplicates(subset=subset_cols, keep="last").reset_index(drop=True)
    return work


def _leer_excel_rapido(uploaded_file) -> pd.DataFrame:
    nombre = (uploaded_file.name or "").lower()
    bio = io.BytesIO(uploaded_file.getvalue())
    if nombre.endswith(".csv"):
        return pd.read_csv(bio, header=None, dtype=object, sep=None, engine="python")
    return pd.read_excel(bio, header=None, engine="openpyxl")


def _parsear_excel_orden_pedido(df_raw: pd.DataFrame, prov_defecto: str = "") -> list[dict]:
    if df_raw is None or df_raw.empty:
        return []
    filas = []
    header_idx = None
    col_map = {}

    for idx, row in df_raw.iterrows():
        norm_vals = [re.sub(r"\s+", " ", str(x or "").strip().upper()) for x in row.tolist()]
        if "INSUMO" in norm_vals or "INSUMOS" in norm_vals:
            header_idx = idx
            for c_i, h in enumerate(norm_vals):
                if h in {"PROVEEDOR", "PROV"}:
                    col_map["PROVEEDOR"] = c_i
                elif h in {"INSUMO", "INSUMOS", "DESCRIPCION", "DESCRIPCIÓN"}:
                    col_map["INSUMO"] = c_i
                elif h in {"UNIDAD", "UM", "UND"}:
                    col_map["UNIDAD"] = c_i
                elif h in {"CANTIDAD", "CANT", "CANT."} and "CANTIDAD" not in col_map:
                    col_map["CANTIDAD"] = c_i
                elif h in {"OBSERVACIONES", "OBS", "OBSERVACION", "OBSERVACIÓN"}:
                    col_map["OBSERVACIONES"] = c_i
            break

    start_idx = (header_idx + 1) if header_idx is not None else 0
    for idx in range(start_idx, len(df_raw)):
        raw_vals = df_raw.iloc[idx].tolist()
        vals_str = [str(x).strip() if pd.notna(x) else "" for x in raw_vals]
        if not any(vals_str):
            continue

        if col_map:
            prov = _normalizar_nombre_proveedor(vals_str[col_map["PROVEEDOR"]] if "PROVEEDOR" in col_map and col_map["PROVEEDOR"] < len(vals_str) else "") or _normalizar_nombre_proveedor(prov_defecto)
            ins = vals_str[col_map["INSUMO"]] if "INSUMO" in col_map and col_map["INSUMO"] < len(vals_str) else ""
            und = (vals_str[col_map["UNIDAD"]] if "UNIDAD" in col_map and col_map["UNIDAD"] < len(vals_str) else "") or "und"
            cant = _parsear_cantidad_coma_excel(raw_vals[col_map["CANTIDAD"]] if "CANTIDAD" in col_map and col_map["CANTIDAD"] < len(raw_vals) else 0.0, 2)
            obs = vals_str[col_map["OBSERVACIONES"]] if "OBSERVACIONES" in col_map and col_map["OBSERVACIONES"] < len(vals_str) else ""
        else:
            prov = _normalizar_nombre_proveedor(vals_str[0] if len(vals_str) > 0 else "") or _normalizar_nombre_proveedor(prov_defecto)
            ins = vals_str[1] if len(vals_str) > 1 else ""
            und = (vals_str[2] if len(vals_str) > 2 and vals_str[2] else "") or "und"
            cant = _parsear_cantidad_coma_excel(raw_vals[3] if len(vals_str) > 3 else 0.0, 2)
            obs = vals_str[4] if len(vals_str) > 4 else ""

        if not ins or ins.lower() in {"nan", "none", "total", "subtotal"}:
            continue

        filas.append({
            "PROVEEDOR": prov,
            "INSUMO": ins,
            "UNIDAD": und,
            "CANTIDAD": cant,
            "OBSERVACIONES": obs,
        })
    return filas


def _parsear_excel_migracion_fosso(df_raw: pd.DataFrame, def_sem="0", def_op="ACP", def_anio="2026") -> tuple[list[dict], list[str]]:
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

        prov = _normalizar_nombre_proveedor(c0)
        if prov and prov not in proveedores_nuevos:
            proveedores_nuevos.append(prov)

        rub_raw = "" if c1.lower() in {"", "nan", "none", "sin rubro", "por definir"} else c1
        rub, pred_txt = _mapear_rubro_oficial(rub_raw, insumo=c2, proveedor=prov)
        if rub not in oficiales:
            rub = "Insumos menores"

        um = (vals_str[3] if len(vals_str) > 3 and vals_str[3].lower() != "nan" else "") or "und"
        cant = _parsear_cantidad_coma_excel(raw_vals[4] if len(vals_str) > 4 else 0, 2)
        prec = _parsear_cantidad_coma_excel(raw_vals[5] if len(vals_str) > 5 else 0, 2)
        total_raw = raw_vals[6] if len(vals_str) > 6 else None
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


def _mostrar_preview_predicciones_gris(df_work: pd.DataFrame) -> None:
    if df_work is None or df_work.empty or "PREDICCION_RUBRO" not in df_work.columns:
        return
    df_pred = df_work[df_work["PREDICCION_RUBRO"].fillna("").astype(str).str.strip() != ""].copy()
    if df_pred.empty:
        return
    cols_show = [c for c in ["PROVEEDOR", "INSUMO", "RUBRO", "PREDICCION_RUBRO"] if c in df_pred.columns]
    st.caption(f"Predicciones detectadas ({len(df_pred)} fila(s) en gris suave) — puedes ajustar el RUBRO en la tabla editable de arriba.")
    st.dataframe(
        df_pred[cols_show].style.apply(lambda row: ["color: #6b7280; background-color: #f3f4f6; font-style: italic;" for _ in row.index], axis=1),
        use_container_width=True,
        hide_index=True,
    )


def _df_a_filas_bd(df_src: pd.DataFrame, op_def: str = "ACP", sem_def: str = "0", anio_def: str = "2026") -> list[dict]:
    filas_bd = []
    if df_src is None or df_src.empty:
        return filas_bd
    for _, r in df_src.iterrows():
        if bool(r.get("Eliminar", False)):
            continue
        ins = str(r.get("Insumo") if "Insumo" in r else r.get("INSUMO", "") or "").strip()
        if not ins:
            continue
        prov = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or "")
        rub, _ = _mapear_rubro_oficial(r.get("RUBRO", ""), insumo=ins, proveedor=prov)
        met = str(r.get("MÉTODO PAGO") or "").strip()
        est = "Pendiente" if not met else str(r.get("ESTADO PAGO") or "Cancelado")
        cant = _parsear_cantidad_coma_excel(r.get("CANT") if "CANT" in r else r.get("CANTIDAD", 0.0), 2)
        prec = _parsear_cantidad_coma_excel(r.get("PRECIO", 0.0), 2)
        desc = _parsear_cantidad_coma_excel(r.get("DESCUENTO", 0.0), 2)
        tot_fila = _parsear_cantidad_coma_excel(r.get("TOTAL", (cant * prec) - desc), 2)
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
            "total": tot_fila,
            "documentos_respaldo": str(r.get("OBSERVACIONES") or "").strip(),
        })
    return filas_bd


def _ajustar_anchos_excel(ws, min_w: int = 10, max_w: int = 48, extra: int = 4):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            if cell.row in (1, 2, 3, 4):
                continue
            val = cell.value
            if val is None:
                continue
            txt = str(val)
            if txt.startswith("="):
                txt = "S/ 99.999,00"
            max_len = max(max_len, len(txt))
        if max_len > 0:
            actual = ws.column_dimensions[col_letter].width or 0
            ws.column_dimensions[col_letter].width = max(actual, min(max_w, max(min_w, max_len + extra)))


def _orden_desde_presupuesto_excel(filas_calc: list[dict], centro_costo: str, semana: str, fecha_ped: date | None = None, obs_gral: str = "", anio: str = "2026", logo_path: str | None = None) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OrdenPedido"
    ws.views.sheetView[0].showGridLines = True

    verde_fosso = PatternFill(start_color="1B6B3A", end_color="1B6B3A", fill_type="solid")
    gris_ficha = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    borde = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[12].height = 26

    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width, img.height = 140, 48
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("B3:E3")
    ws["B3"] = "ORDEN DE PEDIDO - FOSSO"
    ws["B3"].font = Font(name="Calibri", size=14, bold=True, color="1B6B3A")
    ws["B3"].alignment = Alignment(horizontal="center", vertical="center")

    ficha = [
        ("OP", centro_costo or "ACP"),
        ("AÑO", str(anio or "2026")),
        ("FECHA PEDIDO", str(fecha_ped or date.today())),
        ("SEM", str(semana or "0")),
        ("OBSERVACIONES", (obs_gral or "").strip() or ""),
    ]
    for idx_f, (lbl, val) in enumerate(ficha, start=5):
        ws.row_dimensions[idx_f].height = 21
        ws.merge_cells(start_row=idx_f, start_column=2, end_row=idx_f, end_column=5)
        c_lbl = ws.cell(row=idx_f, column=1, value=lbl)
        c_lbl.font = Font(name="Calibri", size=10, bold=True, color="1B6B3A")
        c_lbl.fill = gris_ficha
        c_lbl.alignment = Alignment(horizontal="left", vertical="center")
        c_val = ws.cell(row=idx_f, column=2, value=val)
        c_val.font = Font(name="Calibri", size=10, color="0F172A")
        c_val.alignment = Alignment(horizontal="left", vertical="center")
        for col_i in range(1, 6):
            ws.cell(row=idx_f, column=col_i).border = borde

    for idx_c, h in enumerate(COLS_ORDEN_DESDE_PRES, start=1):
        c = ws.cell(row=12, column=idx_c, value=h)
        c.fill = verde_fosso
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde

    fila_act = 13
    for i, x in enumerate(filas_calc):
        if bool(x.get("Eliminar", False)):
            continue
        ws.row_dimensions[fila_act].height = 20
        prov_limpio = _normalizar_nombre_proveedor(x.get("PROVEEDOR") or "")
        cant_val = _parsear_cantidad_coma_excel(x.get("CANTIDAD"), 2)
        vals = [
            prov_limpio,
            str(x.get("INSUMO") or "").strip(),
            str(x.get("UNIDAD") or "und").strip() or "und",
            cant_val,
            str(x.get("OBSERVACIONES") or "").strip(),
        ]
        for idx_c, v in enumerate(vals, start=1):
            c = ws.cell(row=fila_act, column=idx_c, value=v)
            c.border = borde
            c.font = Font(name="Calibri", size=10, color="0F172A")
            if i % 2 == 1:
                c.fill = zebra
            if idx_c == 4:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif idx_c == 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
        fila_act += 1

    ws.auto_filter.ref = f"A12:E{max(12, fila_act - 1)}"
    anchos_fijos = {1: 24, 2: 38, 3: 13, 4: 14, 5: 30}
    for col_idx, w in anchos_fijos.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    _ajustar_anchos_excel(ws, min_w=12, max_w=46, extra=4)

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
    borde = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[4].height = 28
    ws.row_dimensions[7].height = 26

    if logo_path and os.path.exists(logo_path):
        try:
            img = XLImage(logo_path)
            img.width, img.height = 136, 46
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A4:P4")
    ws["A4"] = "Reporte de presupuestos - FOSSO"
    ws["A4"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A5:P5")
    ws["A5"] = f"AÑO: {filtro_anio} | SEM: {filtro_sem} | OP: {filtro_op} | PROVEEDOR: {filtro_prov} | RUBRO: {filtro_rubro}"
    ws["A5"].font = Font(name="Calibri", size=10, italic=True, color="334155")

    headers = [
        "AÑO", "SEM", "OP", "PROVEEDOR", "RUBRO", "Insumo", "UM", "CANT",
        "PRECIO SIN IGV", "PRECIO", "DESCUENTO", "TOTAL",
        "NÚMERO DE FACTURA", "ESTADO PAGO", "MÉTODO PAGO", "EERR",
    ]
    for idx_c, h in enumerate(headers, start=1):
        c = ws.cell(row=7, column=idx_c, value=h)
        c.fill = verde_osc if idx_c in (1, 2, 3, 14, 15, 16) else coral_cab
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = borde

    fila_act = 8
    totales_rubro: dict[str, float] = {}
    for _, r in (df_exp if df_exp is not None else pd.DataFrame()).iterrows():
        if bool(r.get("Eliminar", False)):
            continue
        ins = str(r.get("Insumo") if "Insumo" in r else r.get("INSUMO", "") or "").strip()
        if not ins:
            continue
        prov = _normalizar_nombre_proveedor(r.get("PROVEEDOR") or "")
        rub, _ = _mapear_rubro_oficial(r.get("RUBRO", ""), insumo=ins, proveedor=prov)
        cant = _parsear_cantidad_coma_excel(r.get("CANT") if "CANT" in r else r.get("CANTIDAD", 0.0), 2)
        prec = _parsear_cantidad_coma_excel(r.get("PRECIO", 0.0), 2)
        desc = _parsear_cantidad_coma_excel(r.get("DESCUENTO", 0.0), 2)
        tot_raw = r.get("TOTAL", None)
        tot = _parsear_cantidad_coma_excel(tot_raw, 2) if tot_raw is not None and str(tot_raw).strip() != "" else round((cant * prec) - desc, 2)
        sin_igv_unit = round(_calcular_sin_igv(tot, rub) / cant, 2) if cant > 0 else _calcular_sin_igv(tot, rub)
        anio_v = str(r.get("AÑO") or filtro_anio or "2026").strip()
        sem_v = normalizar_semana(r.get("SEM")) or filtro_sem
        op_v = _normalizar_op_valor(r.get("OP"), filtro_op)
        fac_v = str(r.get("NÚMERO DE FACTURA") or r.get("FACTURA") or "").strip()
        est_v = str(r.get("ESTADO PAGO") or "Pendiente").strip()
        met_v = str(r.get("MÉTODO PAGO") or "").strip()
        um_v = str(r.get("UM") or r.get("UNIDAD") or "und").strip() or "und"

        vals = [anio_v, sem_v, op_v, prov, rub, ins, um_v, cant, sin_igv_unit, prec, desc, tot, fac_v, est_v, met_v, obtener_eerr(rub)]
        for idx_c, v in enumerate(vals, start=1):
            c = ws.cell(row=fila_act, column=idx_c, value=v)
            c.border = borde
            c.font = Font(name="Calibri", size=10, color="0F172A")
            if idx_c in (8, 9, 10, 11, 12):
                c.number_format = '"S/ " #,##0.00' if idx_c != 8 else "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif idx_c in (1, 2, 3, 7, 14):
                c.alignment = Alignment(horizontal="center", vertical="center")
            if idx_c == 12:
                c.fill = azul_tot
                c.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        totales_rubro[rub] = round(totales_rubro.get(rub, 0.0) + tot, 2)
        fila_act += 1

    ws.auto_filter.ref = f"A7:P{max(7, fila_act - 1)}"

    res_start = fila_act + 2
    c_r_hdr = ws.cell(row=res_start, column=5, value="RUBRO")
    c_r_hdr.fill = coral_cab
    c_r_hdr.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c_r_hdr.alignment = Alignment(horizontal="center", vertical="center")
    c_r_hdr.border = borde

    c_t_hdr = ws.cell(row=res_start, column=6, value="TOTAL POR RUBRO")
    c_t_hdr.fill = verde_osc
    c_t_hdr.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c_t_hdr.alignment = Alignment(horizontal="center", vertical="center")
    c_t_hdr.border = borde

    r_act = res_start + 1
    for rub_k, val_t in sorted(totales_rubro.items(), key=lambda item: item[1], reverse=True):
        c1 = ws.cell(row=r_act, column=5, value=rub_k)
        c1.border = borde
        c1.font = Font(name="Calibri", size=10, color="0F172A")
        c2 = ws.cell(row=r_act, column=6, value=val_t)
        c2.fill = azul_tot
        c2.border = borde
        c2.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
        c2.number_format = '"S/ " #,##0.00'
        c2.alignment = Alignment(horizontal="right", vertical="center")
        r_act += 1

    anchos_pres = {
        1: 9, 2: 8, 3: 11, 4: 22, 5: 22, 6: 36, 7: 10, 8: 12,
        9: 18, 10: 14, 11: 14, 12: 16, 13: 20, 14: 16, 15: 18, 16: 30,
    }
    for col_idx, w in anchos_pres.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    _ajustar_anchos_excel(ws, min_w=10, max_w=46, extra=4)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _firma_df_export(df: pd.DataFrame, extra: str = "") -> str:
    if df is None or df.empty:
        return f"empty|{extra}"
    df_clean = df.drop(columns=["PREDICCION_RUBRO", "Eliminar"], errors="ignore")
    return f"{hashlib.sha256(df_clean.to_csv(index=False).encode('utf-8', errors='ignore')).hexdigest()}|{extra}"


@st.cache_data(show_spinner=False, max_entries=32)
def _excel_cerrado_cached(firma_df: str, records_json: str, logo_path: str | None, sem: str, op: str, prov: str, rubro: str, anio: str) -> bytes:
    df_tmp = pd.DataFrame(json.loads(records_json)) if records_json else pd.DataFrame()
    return _exportar_presupuesto_excel_formato_imagen2(df_tmp, logo_path, filtro_sem=sem, filtro_op=op, filtro_prov=prov, filtro_rubro=rubro, filtro_anio=anio)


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
        prov = _normalizar_nombre_proveedor(x.get("PROVEEDOR") or "")
        rub, _ = _mapear_rubro_oficial(x.get("RUBRO", ""), insumo=ins, proveedor=prov)
        met = str(x.get("MÉTODO PAGO") or "").strip()
        est = "Pendiente" if not met else str(x.get("ESTADO PAGO") or "Cancelado")
        rows.append({
            "LOTE": lote_id or f"{anio_v} {_normalizar_op_valor(x.get('OP'), 'ACP')} {normalizar_semana(x.get('SEM')) or '0'}",
            "AÑO": anio_v,
            "SEM": normalizar_semana(x.get("SEM")) or "0",
            "OP": _normalizar_op_valor(x.get("OP"), "ACP"),
            "PROVEEDOR": prov,
            "RUBRO": rub,
            "Insumo": ins,
            "UM": str(x.get("UNIDAD") if "UNIDAD" in x else x.get("UM", "und") or "und"),
            "CANT": cant,
            "COSTO SIN IGV": _calcular_sin_igv(tot, rub),
            "PRECIO": prec,
            "DESCUENTO": desc,
            "TOTAL": tot,
            "NÚMERO DE FACTURA": str(x.get("FACTURA") if "FACTURA" in x else x.get("NÚMERO DE FACTURA", "") or ""),
            "ESTADO PAGO": est,
            "MÉTODO PAGO": met,
            "EERR": obtener_eerr(rub),
            "OBSERVACIONES": str(x.get("OBSERVACIONES") or ""),
            "EVIDENCIAS": str(x.get("EVIDENCIAS") or evidencias_resumen or "Sin evidencias adjuntas").strip(),
        })
    return pd.DataFrame(rows)


def _preparar_df_con_check_eliminar(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    work = df.drop(columns=["PREDICCION_RUBRO"], errors="ignore").reset_index(drop=True).copy()
    if "Eliminar" in work.columns:
        work["Eliminar"] = work["Eliminar"].fillna(False).astype(bool)
        cols = ["Eliminar"] + [c for c in work.columns if c != "Eliminar"]
        work = work[cols]
    else:
        work.insert(0, "Eliminar", False)
    return work


def _sincronizar_edicion_panel(df_antes: pd.DataFrame, df_editado: pd.DataFrame) -> pd.DataFrame:
    if df_editado is None or df_editado.empty:
        return pd.DataFrame()
    work = df_editado.drop(columns=["PREDICCION_RUBRO"], errors="ignore").copy()
    elim_s = work["Eliminar"].fillna(False).astype(bool) if "Eliminar" in work.columns else pd.Series(False, index=work.index)
    cant_n = pd.to_numeric(work.get("CANT", work.get("CANTIDAD", 0.0)), errors="coerce").fillna(0.0).round(2)
    prec_n = pd.to_numeric(work.get("PRECIO", 0.0), errors="coerce").fillna(0.0).round(2)
    desc_n = pd.to_numeric(work.get("DESCUENTO", 0.0), errors="coerce").fillna(0.0).round(2)
    tot_n = pd.to_numeric(work.get("TOTAL", 0.0), errors="coerce").fillna(0.0).round(2)

    tot_calc = ((cant_n * prec_n) - desc_n).round(2)
    tot_final = tot_n.copy()

    if df_antes is not None and not df_antes.empty and len(df_antes) == len(work):
        cant_a = pd.to_numeric(df_antes.get("CANT", df_antes.get("CANTIDAD", 0.0)), errors="coerce").fillna(0.0).round(2)
        prec_a = pd.to_numeric(df_antes.get("PRECIO", 0.0), errors="coerce").fillna(0.0).round(2)
        desc_a = pd.to_numeric(df_antes.get("DESCUENTO", 0.0), errors="coerce").fillna(0.0).round(2)
        tot_a = pd.to_numeric(df_antes.get("TOTAL", 0.0), errors="coerce").fillna(0.0).round(2)

        cambio_total_directo = (tot_n - tot_a).abs() > 0.005
        cambio_insumo_precio = (
            ((cant_n - cant_a).abs() > 0.005)
            | ((prec_n - prec_a).abs() > 0.005)
            | ((desc_n - desc_a).abs() > 0.005)
        )

        for idx in work.index:
            if cambio_total_directo.loc[idx] and not cambio_insumo_precio.loc[idx]:
                tot_final.loc[idx] = tot_n.loc[idx]
                if cant_n.loc[idx] > 0:
                    prec_n.loc[idx] = round((tot_n.loc[idx] + desc_n.loc[idx]) / cant_n.loc[idx], 4)
            else:
                tot_final.loc[idx] = tot_calc.loc[idx]
    else:
        tot_final = tot_calc

    rub_s = work.get("RUBRO", pd.Series(["Insumos menores"] * len(work), index=work.index)).map(lambda x: _mapear_rubro_oficial(x)[0])
    work["Eliminar"] = elim_s
    work["PROVEEDOR"] = work.get("PROVEEDOR", pd.Series([""] * len(work), index=work.index)).map(_normalizar_nombre_proveedor)
    work["RUBRO"] = rub_s
    if "CANT" in work.columns:
        work["CANT"] = cant_n
    work["PRECIO"] = prec_n
    work["DESCUENTO"] = desc_n
    work["TOTAL"] = tot_final
    if "COSTO SIN IGV" in work.columns:
        work["COSTO SIN IGV"] = [_calcular_sin_igv(t, r) for t, r in zip(tot_final, rub_s)]
    work["EERR"] = rub_s.map(obtener_eerr)
    return work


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
    return _obtener_proveedores_bd()


@st.cache_data(ttl=600, show_spinner=False)
def get_semanas_cached():
    return [normalizar_semana(s) for s in _obtener_semanas_bd() if normalizar_semana(s)]


@st.cache_data(ttl=600, show_spinner=False)
def get_memoria_cached():
    return obtener_memoria_predictiva()


@st.cache_data(ttl=600, show_spinner=False)
def get_prov_verduras_cached():
    return obtener_proveedores_verduras()


@st.cache_data(ttl=120, show_spinner=False)
def get_presupuestos_cached(semana, proveedor, centro_costo, metodo_pago, estado_pago):
    sem_filtro = normalizar_semana(semana) if semana and semana != "Todas" else semana
    kwargs_posibles = {
        "semana": sem_filtro,
        "semana_abastece": sem_filtro,
        "proveedor": proveedor,
        "centro_costo": centro_costo,
        "op": centro_costo,
        "metodo_pago": metodo_pago,
        "estado_pago": estado_pago,
    }
    try:
        sig = inspect.signature(_consultar_presupuestos_bd)
        params = list(sig.parameters.values())
        acepta_kwargs = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params)
        if acepta_kwargs:
            return _consultar_presupuestos_bd(sem_filtro, proveedor, centro_costo, metodo_pago, estado_pago)
        call_kwargs = {p.name: kwargs_posibles[p.name] for p in params if p.name in kwargs_posibles}
        if call_kwargs:
            return _consultar_presupuestos_bd(**call_kwargs)
        pos_args = [sem_filtro, proveedor, centro_costo, metodo_pago, estado_pago][: len(params)]
        return _consultar_presupuestos_bd(*pos_args)
    except TypeError:
        for intento in (
            lambda: _consultar_presupuestos_bd(sem_filtro, proveedor, centro_costo),
            lambda: _consultar_presupuestos_bd(sem_filtro, centro_costo),
            lambda: _consultar_presupuestos_bd(sem_filtro),
            lambda: _consultar_presupuestos_bd(),
        ):
            try:
                return intento()
            except TypeError:
                continue
        return []
    except Exception:
        return []


def limpiar_caches_bd():
    get_operaciones_cached.clear()
    get_catalogo_cached.clear()
    get_proveedores_cached.clear()
    get_semanas_cached.clear()
    get_memoria_cached.clear()
    get_prov_verduras_cached.clear()
    get_presupuestos_cached.clear()


MODULOS = ["Orden de pedido", "Presupuestos", "Cerrar presupuestos"]

st.session_state.setdefault("entro_erp", False)
st.session_state.setdefault("modulo_activo", "Orden de pedido")
st.session_state.setdefault("nav_modulo_radio", "Orden de pedido")
st.session_state.setdefault("_ir_modulo_pendiente", None)
st.session_state.setdefault("proveedores_creados_sesion", [])
st.session_state.setdefault("proveedores_verduras_sesion", [])
st.session_state.setdefault("operaciones_creadas_sesion", [])
st.session_state.setdefault("operaciones_eliminadas_sesion", [])
st.session_state.setdefault("items_pedido", [])
st.session_state.setdefault("cola_nuevos_pedido", [])
st.session_state.setdefault("aviso_importacion_ord", "")
st.session_state.setdefault("items_presupuesto", [])
st.session_state.setdefault("cola_nuevos_presupuesto", [])
st.session_state.setdefault("filas_calc_pres_actual", [])
st.session_state.setdefault("historial_panel_vista_previa", [])
st.session_state.setdefault("presupuestos_cerrados", _cargar_cerrados_persistentes())
st.session_state.setdefault("archivo_evidencias_erp", [])
st.session_state.setdefault("evidencias_sesion_cache", {k: [] for k, _ in TIPOS_EVIDENCIA})
st.session_state.setdefault("observaciones_presupuesto", "")
st.session_state.setdefault("panel_importado_df", None)
st.session_state.setdefault("ia_semana", "")
st.session_state.setdefault("ia_proveedor", "")
st.session_state.setdefault("ia_factura_num", "")
st.session_state.setdefault("aviso_importacion_pres", "")
st.session_state.setdefault("mensaje_sap", "Listo | 23 rubros oficiales activos")

if not st.session_state.items_presupuesto:
    borrador_prev = _cargar_borrador_presupuesto_disco()
    if borrador_prev and borrador_prev.get("filas"):
        st.session_state.items_presupuesto = borrador_prev["filas"]

if st.session_state.get("_ir_modulo_pendiente") in MODULOS:
    destino = st.session_state["_ir_modulo_pendiente"]
    st.session_state["modulo_activo"] = destino
    st.session_state["nav_modulo_radio"] = destino
    st.session_state["_ir_modulo_pendiente"] = None


def _ir_a_modulo(nombre_modulo: str):
    if nombre_modulo in MODULOS:
        st.session_state["_ir_modulo_pendiente"] = nombre_modulo


if not st.session_state.entro_erp:
    logo_b64 = ""
    logo_mime = "image/png"
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        ext = os.path.splitext(LOGO_PATH)[1].lower()
        if ext in (".jpg", ".jpeg"):
            logo_mime = "image/jpeg"
        elif ext == ".webp":
            logo_mime = "image/webp"
        try:
            with open(LOGO_PATH, "rb") as f:
                logo_b64 = base64.b64encode(f.read()).decode("utf-8")
        except Exception:
            logo_b64 = ""

    logo_html = (
        f'<img src="data:{logo_mime};base64,{logo_b64}" class="logo-img" alt="FOSSO">'
        if logo_b64
        else '<div class="logo-fallback">FOSSO</div>'
    )

    st.markdown(
        """
        <style>
        [data-testid="stSidebar"],
        [data-testid="stHeader"],
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        #MainMenu,
        footer {
            display: none !important;
        }
        html, body, #root, .stApp, [data-testid="stAppViewContainer"], .main, .block-container {
            padding: 0 !important;
            margin: 0 !important;
            max-width: 100% !important;
            width: 100vw !important;
            height: 100dvh !important;
            min-height: 100dvh !important;
            overflow: hidden !important;
            background: #FFFFFF !important;
        }
        div[data-testid="stHtml"],
        div.stCustomComponentV1,
        div[data-testid="stElementContainer"]:has(iframe) {
            position: fixed !important;
            inset: 0 !important;
            width: 100vw !important;
            height: 100dvh !important;
            margin: 0 !important;
            padding: 0 !important;
            z-index: 1 !important;
            pointer-events: none !important;
        }
        iframe {
            position: fixed !important;
            inset: 0 !important;
            width: 100vw !important;
            height: 100dvh !important;
            min-height: 100dvh !important;
            border: none !important;
            display: block !important;
            z-index: 1 !important;
            pointer-events: none !important;
        }
        div.stButton:has(> button[kind="primary"]) {
            position: fixed !important;
            left: 50% !important;
            top: calc(50dvh + 132px) !important;
            transform: translateX(-50%) !important;
            width: min(460px, 72vw) !important;
            z-index: 30 !important;
            margin: 0 !important;
        }
        div.stButton > button[kind="primary"] {
            width: 100% !important;
            height: 62px !important;
            background-color: #C43B47 !important;
            border: none !important;
            border-radius: 10px !important;
            color: #FFFFFF !important;
            font-size: 19px !important;
            font-weight: 700 !important;
            letter-spacing: 0.3px !important;
            box-shadow: 0 10px 24px rgba(196, 59, 71, 0.25) !important;
            transition: background-color 0.15s ease, transform 0.15s ease !important;
        }
        div.stButton > button[kind="primary"]:hover {
            background-color: #AE313C !important;
            transform: translateY(-1px) !important;
        }
        @media (max-height: 760px) {
            div.stButton:has(> button[kind="primary"]) {
                top: calc(50dvh + 114px) !important;
            }
            div.stButton > button[kind="primary"] {
                height: 54px !important;
                font-size: 17px !important;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    components.html(
        f"""
        <!DOCTYPE html>
        <html>
        <head>
        <style>
            * {{ box-sizing: border-box; margin: 0; padding: 0; }}
            html, body {{
                width: 100vw;
                height: 100dvh;
                background: #FFFFFF;
                overflow: hidden;
                font-family: "Segoe UI", Calibri, Arial, sans-serif;
            }}
            .stage {{
                position: fixed;
                inset: 0;
                width: 100vw;
                height: 100dvh;
                display: flex;
                align-items: center;
                justify-content: center;
                background: #FFFFFF;
            }}
            .waves {{
                position: fixed;
                inset: 0;
                width: 100vw;
                height: 100dvh;
                z-index: 0;
                pointer-events: none;
            }}
            .content {{
                position: relative;
                z-index: 1;
                display: flex;
                flex-direction: column;
                align-items: center;
                justify-content: center;
                transform: translateY(-116px);
                padding: 0 28px;
                gap: 18px;
            }}
            .logo-img {{
                width: min(720px, 66vw);
                max-height: 310px;
                object-fit: contain;
                display: block;
            }}
            .logo-fallback {{
                font-size: 96px;
                font-weight: 800;
                color: #0E6B34;
            }}
            .subtitle {{
                color: #0E6B34;
                font-size: clamp(38px, 4.4vw, 68px);
                font-weight: 700;
                letter-spacing: -0.6px;
                line-height: 1.12;
                text-align: center;
            }}
            @media (max-height: 760px) {{
                .content {{
                    transform: translateY(-96px);
                    gap: 14px;
                }}
                .logo-img {{
                    max-height: 235px;
                }}
                .subtitle {{
                    font-size: clamp(32px, 3.8vw, 54px);
                }}
            }}
        </style>
        </head>
        <body>
            <div class="stage">
                <svg class="waves" viewBox="0 0 1600 1000" preserveAspectRatio="none" xmlns="http://www.w3.org/2000/svg">
                    <defs>
                        <linearGradient id="gDark" x1="0%" y1="0%" x2="100%" y2="100%">
                            <stop offset="0%" stop-color="#073B1D"/>
                            <stop offset="100%" stop-color="#147A3C"/>
                        </linearGradient>
                        <linearGradient id="gMid" x1="0%" y1="0%" x2="0%" y2="100%">
                            <stop offset="0%" stop-color="#58A618"/>
                            <stop offset="100%" stop-color="#8CCB2B"/>
                        </linearGradient>
                        <linearGradient id="gLight" x1="0%" y1="0%" x2="0%" y2="100%">
                            <stop offset="0%" stop-color="#A6D94B"/>
                            <stop offset="100%" stop-color="#DCEFB8"/>
                        </linearGradient>
                    </defs>
                    <path d="M-10,-10 L560,-10 C360,40 215,130 155,280 C95,435 190,715 75,1010 L-10,1010 Z" fill="url(#gLight)"/>
                    <path d="M-10,-10 L425,-10 C245,55 130,160 100,335 C70,515 140,750 40,1010 L-10,1010 Z" fill="url(#gMid)"/>
                    <path d="M-10,-10 L315,-10 C175,70 78,195 52,400 C30,575 72,785 0,1010 L-10,1010 Z" fill="url(#gDark)"/>
                </svg>
                <div class="content">
                    {logo_html}
                    <div class="subtitle">Enterprise Resource Planning</div>
                </div>
            </div>
        </body>
        </html>
        """,
        height=900,
        scrolling=False,
    )

    if st.button("Ingresar al ERP", type="primary", key="btn_ingresar_erp_portada"):
        st.session_state.entro_erp = True
        st.rerun()
    st.stop()


with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    st.markdown("<h3 style='color:#1B6B3A; margin-bottom:2px;'>FOSSO ERP</h3>", unsafe_allow_html=True)
    st.radio("Módulos", MODULOS, key="nav_modulo_radio", on_change=lambda: setattr(st.session_state, "modulo_activo", st.session_state.nav_modulo_radio))
    st.divider()
    with st.expander("Gestionar operaciones (OP)", expanded=False):
        nueva_op_txt = st.text_input("Nombre de la operación", key="txt_crear_op_sidebar")
        if st.button("Guardar operación", type="primary", use_container_width=True, key="btn_crear_op_sidebar"):
            op_ok = registrar_nueva_operacion(nueva_op_txt)
            if op_ok:
                limpiar_caches_bd()
                st.rerun()
    with st.expander("Crear nuevo proveedor", expanded=False):
        st.text_input("Nombre del proveedor", key="txt_crear_prov_sidebar")
        st.button("Guardar proveedor", type="primary", use_container_width=True, on_click=_crear_proveedor_y_limpiar, args=("txt_crear_prov_sidebar", "aviso_crear_prov_sidebar", False))
    with st.expander("Crear nuevo rubro", expanded=False):
        nuevo_rub_txt = st.text_input("Nombre del rubro", key="txt_crear_rubro_sidebar")
        if st.button("Guardar rubro", use_container_width=True, key="btn_crear_rubro_sidebar"):
            registrar_nuevo_rubro(nuevo_rub_txt)
            st.info("El sistema usa únicamente los 23 rubros oficiales.")
    if st.button("Refrescar datos", use_container_width=True):
        limpiar_caches_bd()
        st.session_state["presupuestos_cerrados"] = _cargar_cerrados_persistentes()
        st.rerun()

modulo = st.session_state.modulo_activo
operaciones_actuales = get_operaciones_cached()
rubros_actuales = obtener_rubros_actuales()
memoria_pred = get_memoria_cached()

st.markdown(
    f"<div style='background:linear-gradient(90deg,#1B6B3A 0%,#14532D 100%);color:#FFF;padding:10px 16px;border-radius:6px;border-bottom:3px solid #F27D16;margin-bottom:8px;'>"
    f"<strong>FOSSO - ERP (LOGÍSTICA)</strong> &nbsp;|&nbsp; <span style='color:#FFD1A3;'>{modulo.upper()}</span></div>",
    unsafe_allow_html=True,
)
st.caption(f"Estado: {st.session_state.mensaje_sap}")


if modulo == "Orden de pedido":
    proveedores_hist = _lista_proveedores_actualizada(get_proveedores_cached()) + get_prov_verduras_cached()
    catalogo = get_catalogo_cached()
    nombres_catalogo = [c["insumo"] for c in catalogo]

    c1, c2, c3, c4 = st.columns([1.8, 1.3, 1.1, 1.1])
    proveedor_general = c1.selectbox("Proveedor general (opcional)", [""] + proveedores_hist, key="sel_prov_ord_gral")
    centro_costo = c2.selectbox("OP / Centro de costo", operaciones_actuales, key="cc_ord")
    fecha_pedido = c3.date_input("Fecha pedido", value=date.today(), key="fp_ord")
    semana_abastece = normalizar_semana(c4.text_input("SEM (solo N°)", key="sem_ord_input", on_change=_sanitizar_semana_key, args=("sem_ord_input",)))
    observaciones = st.text_input("Observaciones generales", key="obs_ord_gral")

    st.subheader("Importar Excel para armar y descargar la orden")
    u_col1, u_col2 = st.columns([3.8, 1.4])
    arch_ord_up = u_col1.file_uploader("Subir Excel de pedido (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_orden_excel")
    with u_col2:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("Analizar Excel", type="primary", use_container_width=True, disabled=(arch_ord_up is None), key="btn_analizar_ord_excel"):
            df_raw_ord = _leer_excel_rapido(arch_ord_up)
            filas_ord = _parsear_excel_orden_pedido(df_raw_ord, prov_defecto=proveedor_general)
            st.session_state.items_pedido = filas_ord
            st.session_state.cola_nuevos_pedido = []
            st.session_state.pop("orden_xlsx_descarga", None)
            if EDITOR_PEDIDO_KEY in st.session_state:
                del st.session_state[EDITOR_PEDIDO_KEY]
            st.session_state.aviso_importacion_ord = f"Se analizaron {len(filas_ord)} fila(s) desde **{arch_ord_up.name}**."
            st.rerun()

    if st.session_state.aviso_importacion_ord:
        st.success(st.session_state.aviso_importacion_ord)

    f_pr, f_ins, f_und, f_cnt, f_btn = st.columns([1.5, 2.4, 0.8, 0.9, 1.0])
    sel_prov_fila = f_pr.selectbox("Proveedor", [""] + proveedores_hist, key="sel_prov_fila_v3")
    sugerencia_sel = f_ins.selectbox("Insumo", [""] + nombres_catalogo, key="sel_ins_ord_v3")
    und_f = f_und.text_input("Unidad", value="und", key="txt_und_ord_v3")
    cnt_f = f_cnt.number_input("Cantidad", min_value=0.0, value=1.0, key="txt_cnt_ord_v3")
    with f_btn:
        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("Añadir", type="primary", use_container_width=True) and sugerencia_sel:
            st.session_state.cola_nuevos_pedido.append({
                "PROVEEDOR": _normalizar_nombre_proveedor(sel_prov_fila or proveedor_general),
                "INSUMO": sugerencia_sel, "UNIDAD": und_f or "und", "CANTIDAD": cnt_f, "OBSERVACIONES": "",
            })
            st.rerun()

    if st.session_state.cola_nuevos_pedido:
        st.session_state.items_pedido.extend(st.session_state.cola_nuevos_pedido)
        st.session_state.cola_nuevos_pedido = []
        if EDITOR_PEDIDO_KEY in st.session_state:
            del st.session_state[EDITOR_PEDIDO_KEY]

    df_ped_base = _preparar_df_con_check_eliminar(pd.DataFrame(st.session_state.items_pedido, columns=COLS_ORDEN_DESDE_PRES)) if st.session_state.items_pedido else pd.DataFrame(columns=["Eliminar"] + COLS_ORDEN_DESDE_PRES)
    if not df_ped_base.empty:
        df_ped_base["Eliminar"] = df_ped_base["Eliminar"].fillna(False).astype(bool)

    df_ped_edit = st.data_editor(
        df_ped_base,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        column_config={"Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False)},
        key=EDITOR_PEDIDO_KEY,
    )

    elim_ped = df_ped_edit["Eliminar"].fillna(False).astype(bool) if "Eliminar" in df_ped_edit.columns else pd.Series(False, index=df_ped_edit.index)
    n_elim_ped = int(elim_ped.sum())
    df_ped_activas = df_ped_edit[~elim_ped].copy()

    items_calc_ord = [
        {
            "PROVEEDOR": _normalizar_nombre_proveedor(r.get("PROVEEDOR") or proveedor_general),
            "INSUMO": str(r.get("INSUMO") or "").strip(),
            "UNIDAD": str(r.get("UNIDAD") or "und").strip() or "und",
            "CANTIDAD": _parsear_cantidad_coma_excel(r.get("CANTIDAD"), 2),
            "OBSERVACIONES": str(r.get("OBSERVACIONES") or "").strip(),
        }
        for _, r in df_ped_activas.iterrows()
        if str(r.get("INSUMO") or "").strip()
    ]

    oa1, oa2, oa3 = st.columns([1.2, 1.5, 1.8])
    if oa1.button(f"Eliminar marcadas ({n_elim_ped})", disabled=(n_elim_ped == 0), use_container_width=True, key="btn_del_marcadas_ord"):
        st.session_state.items_pedido = items_calc_ord
        st.session_state.pop("orden_xlsx_descarga", None)
        if EDITOR_PEDIDO_KEY in st.session_state:
            del st.session_state[EDITOR_PEDIDO_KEY]
        st.rerun()

    if oa2.button("Limpiar tabla", use_container_width=True, key="btn_limpiar_ord"):
        st.session_state.items_pedido = []
        st.session_state.aviso_importacion_ord = ""
        st.session_state.pop("orden_xlsx_descarga", None)
        if EDITOR_PEDIDO_KEY in st.session_state:
            del st.session_state[EDITOR_PEDIDO_KEY]
        st.rerun()

    if oa3.button("Generar Orden (.xlsx) para descargar", type="primary", disabled=(not items_calc_ord), use_container_width=True, key="btn_gen_ord_xlsx"):
        sem_dl = semana_abastece or "0"
        anio_dl = str(fecha_pedido.year if fecha_pedido else 2026)
        xlsx_ord = _orden_desde_presupuesto_excel(
            items_calc_ord, centro_costo, sem_dl, fecha_ped=fecha_pedido, obs_gral=observaciones, anio=anio_dl, logo_path=LOGO_PATH,
        )
        st.session_state["orden_xlsx_descarga"] = {
            "bytes": xlsx_ord, "nombre": f"OrdenPedido_{anio_dl}_{centro_costo}_Sem{sem_dl}.xlsx",
        }

    ord_dl = st.session_state.get("orden_xlsx_descarga")
    if ord_dl:
        st.download_button(f"Descargar {ord_dl['nombre']}", data=ord_dl["bytes"], file_name=ord_dl["nombre"], mime=EXCEL_MIME, use_container_width=True)

    if st.button("Guardar orden de pedido (y enlazar a Presupuesto)"):
        items_save = [{"proveedor": x["PROVEEDOR"], "insumo": x["INSUMO"], "unidad": x["UNIDAD"], "cantidad": x["CANTIDAD"], "observaciones": x["OBSERVACIONES"]} for x in items_calc_ord]
        if not semana_abastece or not items_save:
            st.error("Ingresa SEM y al menos un insumo.")
        else:
            cod = guardar_orden_pedido(items_save[0]["proveedor"], "Insumos menores", centro_costo, fecha_pedido, semana_abastece, observaciones, items_save, True, str(fecha_pedido.year))
            limpiar_caches_bd()
            st.success(f"Orden **{cod}** guardada.")


elif modulo == "Presupuestos":
    todos_proveedores = _lista_proveedores_actualizada(get_proveedores_cached()) + get_prov_verduras_cached()
    catalogo = get_catalogo_cached()
    nombres_cat_pres = [c["insumo"] for c in catalogo]
    rubros_catalogo_pres = _catalogo_rubros_combinado(rubros_actuales)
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
                _limpiar_evidencias_sesion()
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                st.rerun()

        st.subheader("1. Datos generales")
        p1, p2, p3, p4 = st.columns(4)
        semana_pres = normalizar_semana(p1.text_input("SEM (solo N°)", value=normalizar_semana(st.session_state.ia_semana), key="sem_pres_input", on_change=_sanitizar_semana_key, args=("sem_pres_input",)))
        fecha_pedido_p = p2.date_input("Fecha de pedido", value=date.today(), key="fp_pres")
        estado_pago = p3.selectbox("Estado de pago", ESTADOS_PAGO, key="est_pres")
        centro_costo_p = p4.selectbox("OP / Centro de costo", operaciones_actuales, key="cc_pres")

        p5, p6, p7 = st.columns(3)
        metodo_pago = "" if estado_pago == "Pendiente" else p5.selectbox("Método de pago", METODOS_PAGO_FOSSO, key="met_pres")
        numero_factura = p6.text_input("FACTURA", value=st.session_state.ia_factura_num, key="fac_pres")
        proveedor_p = p7.selectbox("Proveedor", [""] + todos_proveedores, key="prov_pres")
        anio_pres_def = str(fecha_pedido_p.year if fecha_pedido_p else 2026)

        st.divider()
        st.subheader("2. Subir Archivo .xlsx")
        tab_xlsx_p, tab_ia_p = st.tabs(["Archivo .xlsx / .csv", "Analisis con IA"])
        with tab_xlsx_p:
            imp1, imp2, imp3 = st.columns([1.4, 1.1, 2.5])
            op_import_sel = imp1.selectbox("Fundo / OP del Excel", operaciones_actuales, key="sel_op_imp_pres")
            sem_import_sel = normalizar_semana(imp2.text_input("SEM del Excel", value=semana_pres or "", key="txt_sem_imp_pres", on_change=_sanitizar_semana_key, args=("txt_sem_imp_pres",))) or semana_pres or "0"
            arch_pres_up = imp3.file_uploader("Selecciona archivo (.xlsx, .xls, .csv)", type=["xlsx", "xls", "csv"], key="up_pres_excel")
            if arch_pres_up is not None and st.button("Importar Excel a vista previa", type="primary", key="btn_imp_excel_pres"):
                with st.spinner("Leyendo Excel y prediciendo rubros..."):
                    df_raw = _leer_excel_rapido(arch_pres_up)
                    filas_imp, provs_nuevos = _parsear_excel_migracion_fosso(df_raw, def_sem=sem_import_sel, def_op=op_import_sel, def_anio=anio_pres_def)
                    for pn in provs_nuevos:
                        if pn not in st.session_state.proveedores_creados_sesion:
                            st.session_state.proveedores_creados_sesion.append(pn)
                    st.session_state.items_presupuesto = filas_imp
                    st.session_state.cola_nuevos_presupuesto = []
                    st.session_state.pop("paquete_descargas_pres", None)
                    if EDITOR_PRES_KEY in st.session_state:
                        del st.session_state[EDITOR_PRES_KEY]
                    if len(filas_imp) <= 500:
                        _guardar_borrador_presupuesto_disco(filas_imp, {"anio": anio_pres_def, "sem": sem_import_sel, "op": op_import_sel})
                    n_pred = sum(1 for f in filas_imp if str(f.get("PREDICCION_RUBRO") or "").strip())
                    st.session_state.aviso_importacion_pres = f"Se cargaron {len(filas_imp)} filas para **{op_import_sel}** | **{anio_pres_def} · SEM {sem_import_sel}** ({n_pred} con predicción)."
                st.rerun()

        with tab_ia_p:
            archivo_subido = st.file_uploader("Subir foto o PDF de factura / boleta", type=["png", "jpg", "jpeg", "pdf"], key="up_ia_factura_pres")
            if archivo_subido and st.button("Analizar con IA", type="primary"):
                mime = archivo_subido.type or "image/jpeg"
                resultado = analizar_factura_con_ia(archivo_subido.getvalue(), mime, catalogo)
                for it in resultado.get("items", []):
                    ins_ia = str(it.get("insumo") or "").strip()
                    rub_det, pred_ia = _mapear_rubro_oficial(it.get("rubro_sugerido", ""), insumo=ins_ia, proveedor=proveedor_p)
                    cant_ia = _parsear_cantidad_coma_excel(it.get("cantidad") or 1, 2)
                    prec_ia = _parsear_cantidad_coma_excel(it.get("precio") or 0, 2)
                    tot_ia = round(cant_ia * prec_ia, 2)
                    st.session_state.cola_nuevos_presupuesto.append({
                        "Eliminar": False, "AÑO": anio_pres_def, "SEM": semana_pres or "0", "OP": centro_costo_p,
                        "PROVEEDOR": _normalizar_nombre_proveedor(proveedor_p), "FACTURA": numero_factura, "INSUMO": ins_ia,
                        "UNIDAD": it.get("unidad") or "und", "CANTIDAD": cant_ia, "PRECIO": prec_ia, "DESCUENTO": 0.0,
                        "COSTO SIN IGV": _calcular_sin_igv(tot_ia, rub_det), "TOTAL": tot_ia, "RUBRO": rub_det,
                        "PREDICCION_RUBRO": pred_ia, "EERR": obtener_eerr(rub_det), "ESTADO PAGO": "Pendiente",
                        "MÉTODO PAGO": "", "OBSERVACIONES": "",
                    })
                st.rerun()

        if st.session_state.aviso_importacion_pres:
            st.success(st.session_state.aviso_importacion_pres)

        st.divider()
        st.subheader("3. Agregar ítems")
        r1, r2, r3, r4, r5 = st.columns([2.4, 0.9, 1.0, 1.0, 1.6])
        ins_p = r1.selectbox("Insumo", [""] + nombres_cat_pres, key="sel_ins_pres")
        und_p = r2.text_input("Unidad", value="und", key="und_pres")
        cant_p = r3.number_input("Cantidad", min_value=0.0, value=1.0, step=0.5, format="%.2f", key="cant_pres")
        prec_def = round(float((memoria_pred.get(ins_p) or {}).get("ultimo_precio") or 0.0), 2)
        prec_p = r4.number_input("Precio", min_value=0.0, value=prec_def, step=0.1, format="%.2f", key="prec_pres")
        rub_p = r5.selectbox("Rubros", rubros_catalogo_pres, key="rub_pres")
        if st.button("Añadir ítem al presupuesto", type="primary") and ins_p:
            tot_p = round(cant_p * prec_p, 2)
            st.session_state.cola_nuevos_presupuesto.append({
                "Eliminar": False, "AÑO": anio_pres_def, "SEM": semana_pres or "0", "OP": centro_costo_p,
                "PROVEEDOR": _normalizar_nombre_proveedor(proveedor_p), "FACTURA": numero_factura, "INSUMO": ins_p,
                "UNIDAD": und_p, "CANTIDAD": cant_p, "PRECIO": prec_p, "DESCUENTO": 0.0,
                "COSTO SIN IGV": _calcular_sin_igv(tot_p, rub_p), "TOTAL": tot_p, "RUBRO": rub_p,
                "PREDICCION_RUBRO": "", "EERR": obtener_eerr(rub_p), "ESTADO PAGO": estado_pago,
                "MÉTODO PAGO": metodo_pago, "OBSERVACIONES": "",
            })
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
                _limpiar_evidencias_sesion()
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                _borrar_borrador_presupuesto_disco()
                st.rerun()

        if st.session_state.items_presupuesto:
            filas_norm = [_asegurar_columnas_fila_presupuesto(f) for f in st.session_state.items_presupuesto if isinstance(f, dict)]
            df_pres_base = _preparar_df_con_check_eliminar(pd.DataFrame(filas_norm))
            rubros_ed_pres = _catalogo_rubros_combinado(rubros_actuales, df_pres_base)
            df_pres_edit = st.data_editor(
                df_pres_base, num_rows="dynamic", use_container_width=True, hide_index=True,
                column_config={
                    "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False),
                    "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_ed_pres, required=True),
                    "PREDICCION_RUBRO": st.column_config.TextColumn("SUGERENCIA RUBRO", disabled=True),
                    "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                    "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO_FOSSO),
                },
                key=EDITOR_PRES_KEY,
            )

            elim_mask_pres = df_pres_edit["Eliminar"].fillna(False).astype(bool) if "Eliminar" in df_pres_edit.columns else pd.Series(False, index=df_pres_edit.index)
            n_elim_pres = int(elim_mask_pres.sum())

            col_del_p, _ = st.columns([1.4, 4.0])
            if col_del_p.button(f"Eliminar marcadas ({n_elim_pres})", disabled=(n_elim_pres == 0), use_container_width=True, key="btn_del_marcadas_pres"):
                df_restante = df_pres_edit[~elim_mask_pres].drop(columns=["Eliminar"], errors="ignore").copy()
                if "INSUMO" in df_restante.columns:
                    df_restante = df_restante[df_restante["INSUMO"].fillna("").astype(str).str.strip() != ""]
                nuevas_filas = [_asegurar_columnas_fila_presupuesto(rec) for rec in df_restante.to_dict("records")]
                st.session_state.items_presupuesto = nuevas_filas
                st.session_state["filas_calc_pres_actual"] = [{k: v for k, v in rec.items() if k not in ("PREDICCION_RUBRO", "Eliminar")} for rec in nuevas_filas]
                if nuevas_filas:
                    _guardar_borrador_presupuesto_disco(nuevas_filas, {"anio": anio_pres_def, "sem": semana_pres or "0", "op": centro_costo_p})
                else:
                    _borrar_borrador_presupuesto_disco()
                st.session_state.pop("paquete_descargas_pres", None)
                if EDITOR_PRES_KEY in st.session_state:
                    del st.session_state[EDITOR_PRES_KEY]
                st.rerun()

            df_work = df_pres_edit[~elim_mask_pres].copy()
            if "INSUMO" in df_work.columns:
                df_work = df_work[df_work["INSUMO"].fillna("").astype(str).str.strip() != ""].copy()

            if not df_work.empty:
                cant_s = pd.to_numeric(df_work.get("CANTIDAD", 0.0), errors="coerce").fillna(0.0).round(2)
                prec_s = pd.to_numeric(df_work.get("PRECIO", 0.0), errors="coerce").fillna(0.0).round(2)
                desc_s = pd.to_numeric(df_work.get("DESCUENTO", 0.0), errors="coerce").fillna(0.0).round(2)
                tot_s = ((cant_s * prec_s) - desc_s).round(2)
                rub_s = df_work.get("RUBRO", pd.Series(["Insumos menores"] * len(df_work), index=df_work.index)).map(lambda x: _mapear_rubro_oficial(x)[0])
                sin_igv_s = pd.Series([_calcular_sin_igv(t, r) for t, r in zip(tot_s, rub_s)], index=df_work.index)
                df_work["PROVEEDOR"] = df_work.get("PROVEEDOR", pd.Series([""] * len(df_work), index=df_work.index)).map(_normalizar_nombre_proveedor)
                df_work["RUBRO"] = rub_s
                df_work["TOTAL"] = tot_s
                df_work["COSTO SIN IGV"] = sin_igv_s
                df_work["EERR"] = rub_s.map(obtener_eerr)
                if "PREDICCION_RUBRO" not in df_work.columns:
                    df_work["PREDICCION_RUBRO"] = ""

                _mostrar_preview_predicciones_gris(df_work)

                total_con_igv = float(tot_s.sum())
                total_sin_igv = float(sin_igv_s.sum())
                st.dataframe(pd.DataFrame([
                    {"CONCEPTO": "Costo sin IGV", "MONTO": _fmt_soles(total_sin_igv)},
                    {"CONCEPTO": "IGV (18% gravado)", "MONTO": _fmt_soles(round(total_con_igv - total_sin_igv, 2))},
                    {"CONCEPTO": "Costo con IGV", "MONTO": _fmt_soles(total_con_igv)},
                ]), use_container_width=True, hide_index=True)

                st.session_state["filas_calc_pres_actual"] = [{k: v for k, v in rec.items() if k not in ("PREDICCION_RUBRO", "Eliminar")} for rec in df_work.to_dict("records")]
        else:
            st.info("Aún no hay filas en la vista previa. Sube un Excel en el punto 2 o agrega ítems en el punto 3.")

        filas_calc = st.session_state.get("filas_calc_pres_actual") or []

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
        ev_upload_actual = {k: [{"nombre": u.name, "sha256": _hash_bytes(u.getvalue()), "bytes": u.getvalue()} for u in (v or [])] for k, v in mapa_ev.items()}
        if any(ev_upload_actual.values()):
            st.session_state["evidencias_sesion_cache"] = _fusionar_evidencias_dicts(st.session_state.get("evidencias_sesion_cache") or {}, ev_upload_actual)
            evidencias_dict = st.session_state["evidencias_sesion_cache"]
        else:
            evidencias_dict = {k: [] for k, _ in TIPOS_EVIDENCIA}
            st.session_state["evidencias_sesion_cache"] = evidencias_dict

        total_ev_adj = sum(len(v) for v in evidencias_dict.values())
        resumen_ev_actual = _construir_resumen_evidencias(evidencias_dict)
        if total_ev_adj > 0:
            col_ev_txt, col_ev_btn = st.columns([4.5, 1.2])
            col_ev_txt.caption(f"Adjuntos listos ({total_ev_adj}): {resumen_ev_actual}")
            if col_ev_btn.button("Limpiar adjuntos", use_container_width=True, key="btn_limpiar_evidencias_pres"):
                _limpiar_evidencias_sesion()
                st.rerun()

        obs_pres = st.text_area("Observaciones de evidencia / orden", value=st.session_state.observaciones_presupuesto, key="txt_obs_pres")
        st.session_state.observaciones_presupuesto = obs_pres

        if filas_calc:
            anio_ord_dl = str(filas_calc[0].get("AÑO") or anio_pres_def or "2026").strip()
            sem_ord_dl = normalizar_semana(filas_calc[0].get("SEM")) or (semana_pres or "0")
            op_ord_dl = _normalizar_op_valor(filas_calc[0].get("OP"), centro_costo_p)

            if st.button("Generar archivos para descargar (Orden / Excel / ZIP)", use_container_width=True):
                df_exp_fosso = _filas_presupuesto_a_df_panel(filas_calc, lote_id=f"{anio_ord_dl} {op_ord_dl} {sem_ord_dl}", anio_def=anio_ord_dl, evidencias_resumen=resumen_ev_actual)
                excel_pres_bytes = _exportar_presupuesto_excel_formato_imagen2(df_exp_fosso, LOGO_PATH, filtro_sem=sem_ord_dl, filtro_op=op_ord_dl, filtro_prov=proveedor_p or "Todos", filtro_anio=anio_ord_dl)
                orden_xlsx_bytes = _orden_desde_presupuesto_excel(filas_calc, op_ord_dl, sem_ord_dl, fecha_ped=fecha_pedido_p, obs_gral=obs_pres.strip(), anio=anio_ord_dl, logo_path=LOGO_PATH)
                zip_bytes = _comprimir_evidencias_zip(evidencias_dict, excel_bytes=excel_pres_bytes, nombre_excel=f"Reporte_Presupuesto_{anio_ord_dl}_{op_ord_dl}_Sem{sem_ord_dl}.xlsx")
                st.session_state["paquete_descargas_pres"] = {"anio": anio_ord_dl, "op": op_ord_dl, "sem": sem_ord_dl, "orden_xlsx": orden_xlsx_bytes, "excel_pres": excel_pres_bytes, "zip": zip_bytes, "n_evidencias": total_ev_adj}

            paq_dl = st.session_state.get("paquete_descargas_pres")
            if paq_dl:
                d1, d2, d3 = st.columns(3)
                d1.download_button("Descargar Orden (.xlsx)", data=paq_dl["orden_xlsx"], file_name=f"OrdenPedido_{paq_dl['anio']}_{paq_dl['op']}_Sem{paq_dl['sem']}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                d2.download_button("Descargar Presupuesto (.xlsx)", data=paq_dl["excel_pres"], file_name=f"Reporte_Presupuesto_{paq_dl['anio']}_{paq_dl['op']}_Sem{paq_dl['sem']}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                d3.download_button(f"Descargar Excel + Evidencias ({paq_dl.get('n_evidencias', 0)}) (.zip)", data=paq_dl["zip"], file_name=f"Presupuesto_Evidencias_{paq_dl['anio']}_{paq_dl['op']}_Sem{paq_dl['sem']}.zip", mime="application/zip", use_container_width=True)

            if st.button("Enviar a Cerrar presupuestos", type="primary", use_container_width=True):
                anio_lote = str(filas_calc[0].get("AÑO") or anio_pres_def or "2026").strip()
                sem_lote = normalizar_semana(filas_calc[0].get("SEM")) or (semana_pres or "0")
                op_lote = _normalizar_op_valor(filas_calc[0].get("OP"), centro_costo_p)
                lote_nombre = f"{anio_lote} · {op_lote} {sem_lote}"
                zip_prev = _obtener_zip_cierre(anio_lote, op_lote, sem_lote)
                paquete_ev = _archivar_evidencias_en_memoria_erp(sem_lote, op_lote, proveedor_p, numero_factura, evidencias_dict, obs_pres.strip(), anio=anio_lote, evidencias_previas_zip=zip_prev)
                resumen_ev_panel = paquete_ev["resumen"] if paquete_ev else "Sin evidencias adjuntas"
                df_envio = _deduplicar_df_panel(_filas_presupuesto_a_df_panel(filas_calc, lote_id=lote_nombre, anio_def=anio_lote, evidencias_resumen=resumen_ev_panel))
                st.session_state.panel_importado_df = df_envio
                if EDITOR_PANEL_KEY in st.session_state:
                    del st.session_state[EDITOR_PANEL_KEY]
                _limpiar_evidencias_sesion()
                st.session_state["historial_panel_vista_previa"] = [{"lote": lote_nombre, "anio": anio_lote, "fecha": str(date.today()), "sem": sem_lote, "op": op_lote, "filas": df_envio.to_dict("records")}]
                st.session_state.mensaje_sap = f"Enviado a Cerrar presupuestos: {lote_nombre}"
                _ir_a_modulo("Cerrar presupuestos")
                st.rerun()

    with tab_pres_guardados:
        semanas_bd_p = get_semanas_cached()
        fg1, fg2, fg3 = st.columns([1.5, 1.5, 2.0])
        gf_op = fg1.selectbox("Operación / Fundo (OP)", ["Todos"] + operaciones_actuales, key="gf_op_pres")
        gf_sem = fg2.selectbox("Semana (SEM)", ["Todas"] + semanas_bd_p, key="gf_sem_pres")
        gf_prov = fg3.selectbox("Proveedor", ["Todos"] + todos_proveedores, key="gf_prov_pres")
        regs_guardados = get_presupuestos_cached(gf_sem, gf_prov, gf_op, "Todos", "Todos")
        st.dataframe(pd.DataFrame(regs_guardados), use_container_width=True, hide_index=True)


elif modulo == "Cerrar presupuestos":
    cerrados_dict = _cargar_cerrados_persistentes()
    st.session_state["presupuestos_cerrados"] = cerrados_dict
    anios_opts = sorted(set(ANIOS_BASE + [str(v.get("anio") or "2026") for v in cerrados_dict.values()]))
    anio_sel = st.selectbox("Año cierre", anios_opts, index=anios_opts.index("2026") if "2026" in anios_opts else 0, key="vp_anio_sel")
    tabs_vp = st.tabs(["Panel activo", "Cierres archivados"])

    with tabs_vp[0]:
        _, top_limpiar = st.columns([4.5, 1.3])
        if top_limpiar.button("Limpiar tabla de vista previa", use_container_width=True, key="btn_limpiar_panel_vp"):
            st.session_state.panel_importado_df = None
            if EDITOR_PANEL_KEY in st.session_state:
                del st.session_state[EDITOR_PANEL_KEY]
            st.session_state["historial_panel_vista_previa"] = []
            st.session_state.items_presupuesto = []
            st.session_state["filas_calc_pres_actual"] = []
            _limpiar_evidencias_sesion()
            _borrar_borrador_presupuesto_disco()
            st.rerun()

        df_base_panel = st.session_state.panel_importado_df
        if df_base_panel is None or df_base_panel.empty:
            st.info("El panel está limpio. Envía un presupuesto desde **Presupuestos**.")
        else:
            rubros_catalogo_panel = _catalogo_rubros_combinado(rubros_actuales, df_base_panel)
            f1, f2, f3, f4, f5 = st.columns([1.1, 1.0, 1.5, 1.6, 1.8])
            ops_p = ["Todos"] + sorted(df_base_panel["OP"].dropna().astype(str).unique().tolist()) if "OP" in df_base_panel else ["Todos"]
            sems_p = ["Todas"] + sorted(df_base_panel["SEM"].dropna().astype(str).unique().tolist()) if "SEM" in df_base_panel else ["Todas"]
            provs_p = ["Todos"] + sorted([p for p in df_base_panel["PROVEEDOR"].dropna().astype(str).unique().tolist() if p]) if "PROVEEDOR" in df_base_panel else ["Todos"]
            rubs_p = ["Todos"] + rubros_catalogo_panel
            buscar_p = f5.text_input("Buscar insumo / factura", key="vp_buscar_txt").strip().lower()

            f_op = f1.selectbox("OP", ops_p, key="vp_f_op")
            f_sem = f2.selectbox("SEM", sems_p, key="vp_f_sem")
            f_prov = f3.selectbox("Proveedor", provs_p, key="vp_f_prov")
            f_rub = f4.selectbox("Rubro", rubs_p, key="vp_f_rub")

            df_filt = df_base_panel.copy()
            if f_op != "Todos":
                df_filt = df_filt[df_filt["OP"].astype(str) == f_op]
            if f_sem != "Todas":
                df_filt = df_filt[df_filt["SEM"].astype(str) == f_sem]
            if f_prov != "Todos":
                df_filt = df_filt[df_filt["PROVEEDOR"].astype(str) == f_prov]
            if f_rub != "Todos":
                df_filt = df_filt[df_filt["RUBRO"].astype(str) == f_rub]
            if buscar_p:
                mask = (
                    df_filt.get("Insumo", pd.Series("", index=df_filt.index)).astype(str).str.lower().str.contains(buscar_p, na=False)
                    | df_filt.get("NÚMERO DE FACTURA", pd.Series("", index=df_filt.index)).astype(str).str.lower().str.contains(buscar_p, na=False)
                )
                df_filt = df_filt[mask]

            @st.fragment
            def _render_panel_activo_fragment():
                df_panel_entrada = _preparar_df_con_check_eliminar(df_filt)
                df_panel_edit = st.data_editor(
                    df_panel_entrada, num_rows="dynamic", use_container_width=True, hide_index=True,
                    column_config={
                        "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False),
                        "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_catalogo_panel, required=True),
                        "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                        "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO_FOSSO),
                    },
                    key=EDITOR_PANEL_KEY,
                )

                df_panel_sync = _sincronizar_edicion_panel(df_panel_entrada, df_panel_edit)
                elim_mask = df_panel_sync["Eliminar"].fillna(False).astype(bool) if "Eliminar" in df_panel_sync.columns else pd.Series(False, index=df_panel_sync.index)
                n_marcadas = int(elim_mask.sum())
                df_panel_activas = df_panel_sync[~elim_mask].copy()

                tot_panel = float(pd.to_numeric(df_panel_activas.get("TOTAL", 0.0), errors="coerce").fillna(0.0).sum())
                sin_igv_panel = float(pd.to_numeric(df_panel_activas.get("COSTO SIN IGV", 0.0), errors="coerce").fillna(0.0).sum())

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Ítems activos", len(df_panel_activas), delta=f"-{n_marcadas} marcadas" if n_marcadas else None, delta_color="inverse")
                m2.metric("Costo sin IGV", _fmt_soles(sin_igv_panel))
                m3.metric("IGV estimado", _fmt_soles(round(tot_panel - sin_igv_panel, 2)))
                m4.metric("Total con IGV", _fmt_soles(tot_panel))

                c_del, c_sync, c_exp, c_save, c_cerrar = st.columns([1.2, 1.1, 1.3, 1.2, 1.2])
                if c_del.button(f"Eliminar marcadas ({n_marcadas})", disabled=(n_marcadas == 0), use_container_width=True, key="btn_del_marcadas_panel"):
                    df_base_actual = st.session_state.panel_importado_df.drop(index=df_filt.index, errors="ignore").copy()
                    df_sin_elim = df_panel_activas.drop(columns=["Eliminar"], errors="ignore")
                    df_base_actual = pd.concat([df_base_actual, df_sin_elim], ignore_index=True)
                    st.session_state.panel_importado_df = df_base_actual if not df_base_actual.empty else None
                    if EDITOR_PANEL_KEY in st.session_state:
                        del st.session_state[EDITOR_PANEL_KEY]
                    st.rerun(scope="fragment")

                if c_sync.button("Consolidar en sesión", use_container_width=True, key="btn_consolidar_panel"):
                    df_sin_elim = df_panel_activas.drop(columns=["Eliminar"], errors="ignore")
                    df_base_actual = st.session_state.panel_importado_df.drop(index=df_filt.index, errors="ignore").copy()
                    df_base_actual = pd.concat([df_base_actual, df_sin_elim], ignore_index=True)
                    st.session_state.panel_importado_df = df_base_actual if not df_base_actual.empty else None
                    if EDITOR_PANEL_KEY in st.session_state:
                        del st.session_state[EDITOR_PANEL_KEY]
                    st.rerun(scope="fragment")

                excel_monitoreo = _excel_cerrado_cached(
                    _firma_df_export(df_panel_activas, f"{anio_sel}|{f_sem}|{f_op}|{f_prov}|{f_rub}"),
                    df_panel_activas.drop(columns=["Eliminar"], errors="ignore").to_json(orient="records", force_ascii=False),
                    LOGO_PATH, f_sem, f_op, f_prov, f_rub, str(anio_sel),
                )
                c_exp.download_button("Exportar presupuesto filtrado (.xlsx)", data=excel_monitoreo, file_name=f"Reporte_Presupuestos_{anio_sel}_{f_op}_Sem{f_sem}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                if c_save.button("Guardar cambios filtrados en BD", use_container_width=True):
                    filas_rep = _df_a_filas_bd(df_panel_activas, anio_def=str(anio_sel))
                    if filas_rep:
                        guardar_presupuesto_filas(filas_rep, anio_def=str(anio_sel))
                        limpiar_caches_bd()
                        st.success(f"Guardadas {len(filas_rep)} filas en BD.")
                if c_cerrar.button("Cerrar presupuesto", type="primary", use_container_width=True):
                    df_cierre = df_panel_activas.drop(columns=["Eliminar"], errors="ignore").copy()
                    df_cierre["OP"] = df_cierre["OP"].apply(lambda x: _normalizar_op_valor(x, "ACP"))
                    df_cierre["SEM"] = df_cierre["SEM"].apply(lambda x: normalizar_semana(x) or "0")
                    for (op_g, sem_g), grp in df_cierre.groupby(["OP", "SEM"]):
                        clave_c = _clave_cerrado_anio(anio_sel, op_g, sem_g)
                        paquete_c = {
                            "clave": f"{op_g} {sem_g}",
                            "anio": str(anio_sel),
                            "op": op_g,
                            "sem": sem_g,
                            "fecha_cierre": str(date.today()),
                            "filas": grp.to_dict("records"),
                        }
                        _persistir_cerrado_permanente(clave_c, paquete_c)
                        filas_bd_grp = _df_a_filas_bd(grp, op_def=op_g, sem_def=sem_g, anio_def=str(anio_sel))
                        if filas_bd_grp:
                            guardar_presupuesto_filas(filas_bd_grp, anio_def=str(anio_sel))
                    limpiar_caches_bd()
                    st.session_state.panel_importado_df = None
                    st.session_state.items_presupuesto = []
                    st.session_state["filas_calc_pres_actual"] = []
                    _limpiar_evidencias_sesion()
                    _borrar_borrador_presupuesto_disco()
                    st.rerun()

            _render_panel_activo_fragment()

    with tabs_vp[1]:
        cerrados_anio = {k: v for k, v in cerrados_dict.items() if str(v.get("anio") or "2026") == str(anio_sel)}
        if not cerrados_anio:
            st.info(f"No hay semanas cerradas para {anio_sel}.")
        else:
            claves_arch = sorted(cerrados_anio.keys())
            clave_sel = st.selectbox("Semana cerrada", claves_arch, key=f"arch_sel_{anio_sel}")
            paq_c = cerrados_anio[clave_sel]
            df_c_base = pd.DataFrame(paq_c.get("filas") or [])
            if df_c_base.empty:
                st.info("Este cierre no tiene filas.")
            else:
                slug_c = _slug_clave(clave_sel)
                rubros_cat_cierre = _catalogo_rubros_combinado(rubros_actuales, df_c_base)
                estados_en_cierre = [e.strip() for e in df_c_base.get("ESTADO PAGO", pd.Series(dtype=str)).dropna().astype(str).tolist() if e.strip()] if "ESTADO PAGO" in df_c_base.columns else []
                est_c_opts = ["Todos"] + sorted(list(dict.fromkeys(list(ESTADOS_PAGO or ["Pendiente", "Cancelado"]) + estados_en_cierre)), key=lambda x: x.lower())

                cf1, cf2, cf3, cf4 = st.columns([1.5, 1.6, 1.3, 1.8])
                provs_c = ["Todos"] + sorted([p for p in df_c_base.get("PROVEEDOR", pd.Series(dtype=str)).dropna().astype(str).unique().tolist() if p])
                cf_prov = cf1.selectbox("Proveedor", provs_c, key=f"cf_prov_{slug_c}")
                cf_rub = cf2.selectbox("Rubro", ["Todos"] + rubros_cat_cierre, key=f"cf_rub_{slug_c}")
                cf_est = cf3.selectbox("Estado pago", est_c_opts, key=f"cf_est_{slug_c}")
                cf_txt = cf4.text_input("Buscar insumo / factura", key=f"cf_txt_{slug_c}").strip().lower()

                df_c_filt = df_c_base.copy()
                if cf_prov != "Todos" and "PROVEEDOR" in df_c_filt.columns:
                    df_c_filt = df_c_filt[df_c_filt["PROVEEDOR"].astype(str) == cf_prov]
                if cf_rub != "Todos" and "RUBRO" in df_c_filt.columns:
                    df_c_filt = df_c_filt[df_c_filt["RUBRO"].astype(str) == cf_rub]
                if cf_est != "Todos" and "ESTADO PAGO" in df_c_filt.columns:
                    df_c_filt = df_c_filt[df_c_filt["ESTADO PAGO"].astype(str) == cf_est]
                if cf_txt:
                    mask_c = (
                        df_c_filt.get("Insumo", pd.Series("", index=df_c_filt.index)).astype(str).str.lower().str.contains(cf_txt, na=False)
                        | df_c_filt.get("NÚMERO DE FACTURA", pd.Series("", index=df_c_filt.index)).astype(str).str.lower().str.contains(cf_txt, na=False)
                    )
                    df_c_filt = df_c_filt[mask_c]

                @st.fragment
                def _render_cierre_fragment():
                    df_c_entrada = _preparar_df_con_check_eliminar(df_c_filt)
                    df_c_edit = st.data_editor(
                        df_c_entrada, num_rows="dynamic", use_container_width=True, hide_index=True,
                        column_config={
                            "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False),
                            "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_cat_cierre, required=True),
                            "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=ESTADOS_PAGO),
                            "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + METODOS_PAGO_FOSSO),
                        },
                        key=f"editor_cierre_{slug_c}",
                    )

                    df_c_calc = _sincronizar_edicion_panel(df_c_entrada, df_c_edit)
                    elim_c = df_c_calc["Eliminar"].fillna(False).astype(bool) if "Eliminar" in df_c_calc.columns else pd.Series(False, index=df_c_calc.index)
                    n_marc_c = int(elim_c.sum())
                    df_c_activas = df_c_calc[~elim_c].copy()

                    tot_c = float(pd.to_numeric(df_c_activas.get("TOTAL", 0.0), errors="coerce").fillna(0.0).sum())
                    sin_igv_c = float(pd.to_numeric(df_c_activas.get("COSTO SIN IGV", 0.0), errors="coerce").fillna(0.0).sum())
                    cm1, cm2, cm3 = st.columns(3)
                    cm1.metric("Ítems en cierre", len(df_c_activas), delta=f"-{n_marc_c} marcadas" if n_marc_c else None, delta_color="inverse")
                    cm2.metric("Costo sin IGV", _fmt_soles(sin_igv_c))
                    cm3.metric("Total con IGV", _fmt_soles(tot_c))

                    cdel_btn, csave_btn = st.columns([1.2, 1.8])
                    if cdel_btn.button(f"Eliminar marcadas ({n_marc_c})", disabled=(n_marc_c == 0), use_container_width=True, key=f"btn_del_cierre_{slug_c}"):
                        df_sin_elim_c = df_c_activas.drop(columns=["Eliminar"], errors="ignore")
                        paquete_upd = dict(paq_c)
                        paquete_upd["filas"] = df_sin_elim_c.to_dict("records")
                        _persistir_cerrado_permanente(clave_sel, paquete_upd)
                        if f"editor_cierre_{slug_c}" in st.session_state:
                            del st.session_state[f"editor_cierre_{slug_c}"]
                        st.rerun(scope="fragment")

                    if csave_btn.button("Guardar cambios en cierre", type="primary", use_container_width=True, key=f"btn_save_cierre_{slug_c}"):
                        df_sin_elim_c = df_c_activas.drop(columns=["Eliminar"], errors="ignore")
                        paquete_upd = dict(paq_c)
                        paquete_upd["filas"] = df_sin_elim_c.to_dict("records")
                        _persistir_cerrado_permanente(clave_sel, paquete_upd)
                        filas_bd_c = _df_a_filas_bd(df_sin_elim_c, op_def=paq_c.get("op", "ACP"), sem_def=paq_c.get("sem", "0"), anio_def=str(anio_sel))
                        if filas_bd_c:
                            guardar_presupuesto_filas(filas_bd_c, anio_def=str(anio_sel))
                            limpiar_caches_bd()
                        st.success("Cambios guardados de forma permanente en el cierre.")
                        st.rerun(scope="fragment")

                    zip_c = _obtener_zip_cierre(str(anio_sel), paq_c.get("op", "ACP"), paq_c.get("sem", "0"))
                    excel_c = _excel_cerrado_cached(
                        _firma_df_export(df_c_activas, f"{clave_sel}|{cf_prov}|{cf_rub}|{cf_est}"),
                        df_c_activas.drop(columns=["Eliminar"], errors="ignore").to_json(orient="records", force_ascii=False),
                        LOGO_PATH, paq_c.get("sem", "0"), paq_c.get("op", "ACP"), cf_prov, cf_rub, str(anio_sel),
                    )
                    ca1, ca2, ca3 = st.columns(3)
                    ca1.download_button("Descargar Excel cierre (.xlsx)", data=excel_c, file_name=f"Cierre_{anio_sel}_{paq_c.get('op')}_Sem{paq_c.get('sem')}.xlsx", mime=EXCEL_MIME, use_container_width=True)
                    if zip_c:
                        ca2.download_button("Descargar evidencias (.zip)", data=zip_c, file_name=f"Evidencias_{anio_sel}_{paq_c.get('op')}_Sem{paq_c.get('sem')}.zip", mime="application/zip", use_container_width=True)
                    if ca3.button("Eliminar semana cerrada", key=f"del_c_{slug_c}", use_container_width=True):
                        _eliminar_cerrado_por_clave(clave_sel)
                        st.rerun()

                _render_cierre_fragment()
