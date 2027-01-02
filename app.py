import base64
import difflib
import io
import json
import math
import os
import re
import time
import urllib.error
import urllib.request
from datetime import date

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import auth
import db as db
import login_ui

LOGO_PATH = next(
    (p for p in ["logo_fosso.png", "Logotipo FGSSG con emblema verde y naranja.png"] if os.path.exists(p)),
    None,
)
st.set_page_config(
    page_title="FOSSO ERP - Logística & Finanzas",
    page_icon=LOGO_PATH or "🟢",
    layout="wide",
)

_GRID_DIR = os.path.join(os.path.dirname(__file__), "fosso_grid")
_fosso_grid = components.declare_component("fosso_grid", path=_GRID_DIR) if os.path.isdir(_GRID_DIR) else None
_BASE_DIR = os.path.dirname(__file__)
_DRAFT_PATH = os.path.join(_BASE_DIR, ".fosso_activo_draft.json")
_SESSION_PATH = os.path.join(_BASE_DIR, ".fosso_session.json")
_CXP_CUENTAS_PATH = os.path.join(_BASE_DIR, ".fosso_cxp_cuentas.json")
_PRES_GUARDADOS_PATH = os.path.join(_BASE_DIR, ".fosso_presupuestos_guardados.json")
_CERRADOS_PATH = os.path.join(_BASE_DIR, ".fosso_cerrados.json")
_ELIMINADOS_PATH = os.path.join(_BASE_DIR, ".fosso_eliminados.json")
_SESSION_TTL_SEG = 60 * 60 * 24 * 7  # 7 días

MODULOS = [
    "Orden de pedido",
    "Presupuestos",
    "Cuentas por pagar",
    "Cerrar presupuestos",
    "Control de precios",
    "Consultar Factura/Compra",
]

RUBROS_EXONERADOS_IGV = {"verduras", "frutas"}

DEFAULT_OPERACIONES = [
    "ACP", "UNIFRUTTI", "ALAYA", "DANPER CHEPEN", "DANPER MUCHIK",
    "DANPER GRAU", "STI", "CARRANZA", "AGROLMOS", "FOOD BANK",
]

DEFAULT_PROVEEDORES = [
    "MAKRO TRUX", "MAKRO CIX", "HALEMA", "HALEMA TRUX", "HALEMA CIX",
    "MOLINO", "PROLACNOR", "FRIGONOR", "SHUGUR", "YUGOCORP",
    "SANTA ISABEL", "BODE", "JOSAB", "SALDAÑA", "OVOFRESH",
    "SUPERAVE", "HUEVOS", "KALIDAD", "RAVINES ARROZ", "CHARLY",
    "INDUSTRIAS REGINA CHU S.A.C", "FOOD BANK",
]

DEFAULT_RUBROS = [
    "Abarrotes", "Carnes", "Verduras", "Frutas", "Lácteos", "Bebidas",
    "Limpieza", "Insumos menores", "Descartables", "Condimentos",
    "Panadería", "Embutidos", "Pescados y mariscos", "Tubérculos",
    "Gas y combustible", "Mantenimiento", "EPP y seguridad",
    "Administración", "Fletes y transporte", "Congelados",
    "Abarrotes secos", "Higiene", "Otros",
]

st.session_state.setdefault("entro_erp", False)
st.session_state.setdefault("auth_vista", "login")
st.session_state.setdefault("usuario_autenticado", None)
st.session_state.setdefault("modulo_activo", "Orden de pedido")
st.session_state.setdefault("nav_modulo_radio", "Orden de pedido")
st.session_state.setdefault("pendiente_modulo", None)
st.session_state.setdefault("proveedores_extra", [])
st.session_state.setdefault("rubros_extra", [])
st.session_state.setdefault("operaciones_extra", [])
st.session_state.setdefault("borrador_orden_items", [])
st.session_state.setdefault("ordenes_en_curso", {})
st.session_state.setdefault("presupuestos_guardados_bd", {})
st.session_state.setdefault("ordenes_con_adjuntos", [])
st.session_state.setdefault("adjuntos_por_orden", {})
st.session_state.setdefault("_adj_up_nonce", 0)
st.session_state.setdefault("_adj_last_ord", "")
st.session_state.setdefault("_adj_bd_checked_sig", "")
st.session_state.setdefault("_cxp_force_reload", True)
st.session_state.setdefault("_cxp_editor_nonce", 0)
st.session_state.setdefault("_cxp_vista_grid", True)
st.session_state.setdefault("_ord_editor_nonce", 0)
st.session_state.setdefault("_pres_grid_nonce", 0)
st.session_state.setdefault("_pres_fecha_ref", str(date.today()))
st.session_state.setdefault("_ia_factura_abierta", False)
st.session_state.setdefault("_ia_factura_resumen", None)
st.session_state.setdefault("_ia_factura_error", "")
st.session_state.setdefault("_ia_factura_firma", "")
st.session_state.setdefault("_draft_last_sig", "")
st.session_state.setdefault("cxp_cuentas_yape_map", {})
st.session_state.setdefault("cxp_pagos_manuales_map", {})
st.session_state.setdefault("cxp_credito_prov_map", {})
st.session_state.setdefault("consulta_fc_modo", None)


def _cargar_json_seguro(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, type(default)) else default
    except Exception:
        return default


def _guardar_json_atomico(path: str, data) -> None:
    try:
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp, path)
    except Exception:
        pass


def _cargar_eliminados_disco() -> set[str]:
    data = _cargar_json_seguro(_ELIMINADOS_PATH, [])
    return {str(x).strip() for x in data if str(x).strip()} if isinstance(data, list) else set()


def _guardar_eliminados_disco(claves: set[str]) -> None:
    _guardar_json_atomico(_ELIMINADOS_PATH, sorted({str(c).strip() for c in claves if str(c).strip()}))


def _desmarcar_eliminado_al_guardar(clave_cerrado: str, anio: str = "", op: str = "", sem: str = "") -> None:
    elim = _cargar_eliminados_disco()
    if not elim:
        return
    candidatos = {str(clave_cerrado).strip()}
    if anio and op:
        sem_n = _norm_sem(sem)
        candidatos.update({
            f"{anio}|{op} {sem_n}".strip(),
            f"{anio}|{op}|{sem_n}".strip(),
            f"{op} {sem_n}".strip(),
        })
    nueva = elim - candidatos
    if nueva != elim:
        _guardar_eliminados_disco(nueva)


def _cargar_presupuestos_guardados_disco() -> dict[str, list[dict]]:
    data = _cargar_json_seguro(_PRES_GUARDADOS_PATH, {})
    return {
        str(k): v
        for k, v in data.items()
        if str(k) != "ACTIVO" and isinstance(v, list)
    }


def _guardar_presupuestos_guardados_disco() -> None:
    pres = st.session_state.get("presupuestos_guardados_bd") or {}
    payload = {
        str(k): v
        for k, v in pres.items()
        if str(k) != "ACTIVO" and isinstance(v, list)
    }
    _guardar_json_atomico(_PRES_GUARDADOS_PATH, payload)


def _cargar_cerrados_disco() -> dict[str, dict]:
    data = _cargar_json_seguro(_CERRADOS_PATH, {})
    return {
        str(k): v
        for k, v in data.items()
        if isinstance(v, dict)
    }


def _guardar_cerrado_disco(clave: str, paquete: dict) -> None:
    actual = _cargar_cerrados_disco()
    actual[str(clave)] = paquete
    _guardar_json_atomico(_CERRADOS_PATH, actual)


def _eliminar_cerrado_disco(clave: str) -> None:
    actual = _cargar_cerrados_disco()
    if str(clave) in actual:
        actual.pop(str(clave), None)
        _guardar_json_atomico(_CERRADOS_PATH, actual)


def _marcar_eliminado_permanente(claves: list[str], anio: str = "", op: str = "", sem: str = "") -> None:
    candidatos = [str(c).strip() for c in claves if str(c).strip()]
    if anio and op:
        sem_n = _norm_sem(sem)
        candidatos.extend([
            f"{anio}|{op} {sem_n}".strip(),
            f"{anio}|{op}|{sem_n}".strip(),
            f"{op} {sem_n}".strip(),
        ])
    candidatos = list(dict.fromkeys(candidatos))

    elim = _cargar_eliminados_disco()
    elim.update(candidatos)
    _guardar_eliminados_disco(elim)

    for c in candidatos:
        _eliminar_cerrado_disco(c)

    pres = st.session_state.get("presupuestos_guardados_bd") or {}
    if anio and op:
        sem_n = _norm_sem(sem)
        for k_p in list(pres.keys()):
            if k_p == f"{anio}|{op}|{sem_n}" or k_p == f"{anio}|{op} {sem_n}":
                pres.pop(k_p, None)
        _guardar_presupuestos_guardados_disco()

    for fn_name in (
        "eliminar_cerrado_bd",
        "borrar_cerrado_bd",
        "eliminar_presupuesto_cerrado_bd",
        "delete_cerrado_bd",
    ):
        fn_del = getattr(db, fn_name, None)
        if callable(fn_del):
            for c in candidatos:
                try:
                    fn_del(c)
                except Exception:
                    pass

    sb = getattr(db, "supabase", None) or getattr(db, "sb", None)
    if sb is not None:
        for tabla in ("cerrados", "presupuestos_cerrados", "cierres_presupuesto"):
            for col in ("clave", "id", "codigo"):
                for c in candidatos:
                    try:
                        sb.table(tabla).delete().eq(col, c).execute()
                    except Exception:
                        pass


def _cargar_cxp_meta_disco() -> dict:
    data = _cargar_json_seguro(_CXP_CUENTAS_PATH, {})
    if isinstance(data, dict):
        return {
            "cuentas_yape": data.get("cuentas_yape") or {},
            "pagos_manuales": data.get("pagos_manuales") or {},
            "credito_prov": data.get("credito_prov") or {},
        }
    return {"cuentas_yape": {}, "pagos_manuales": {}, "credito_prov": {}}


def _guardar_cxp_meta_disco():
    _guardar_json_atomico(
        _CXP_CUENTAS_PATH,
        {
            "cuentas_yape": st.session_state.get("cxp_cuentas_yape_map") or {},
            "pagos_manuales": st.session_state.get("cxp_pagos_manuales_map") or {},
            "credito_prov": st.session_state.get("cxp_credito_prov_map") or {},
        },
    )


if not st.session_state.get("cxp_cuentas_yape_map") and not st.session_state.get("cxp_pagos_manuales_map"):
    _cxp_meta_boot = _cargar_cxp_meta_disco()
    st.session_state["cxp_cuentas_yape_map"] = _cxp_meta_boot["cuentas_yape"]
    st.session_state["cxp_pagos_manuales_map"] = _cxp_meta_boot["pagos_manuales"]
    st.session_state["cxp_credito_prov_map"] = _cxp_meta_boot["credito_prov"]


_pres_disk_boot = _cargar_presupuestos_guardados_disco()
if _pres_disk_boot:
    for _k_d, _v_d in _pres_disk_boot.items():
        if _k_d not in st.session_state["presupuestos_guardados_bd"]:
            st.session_state["presupuestos_guardados_bd"][_k_d] = _v_d


def _limpiar_txt_ui(val, default: str = "") -> str:
    if val is None:
        return default
    if isinstance(val, float) and math.isnan(val):
        return default
    txt = str(val).strip()
    if txt.upper() in {"NAN", "NONE", "NULL", "<NA>"}:
        return default
    return txt


def _parsear_monto_seguro(val, default: float = 0.0) -> float:
    if val is None or val == "":
        return float(default)
    if isinstance(val, (int, float)):
        return float(default) if math.isnan(float(val)) or not math.isfinite(float(val)) else round(float(val), 2)
    txt = re.sub(r"S/\s*", "", str(val), flags=re.IGNORECASE).replace("\u00a0", "").strip()
    if not txt:
        return float(default)
    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        partes = txt.split(",")
        if len(partes) == 2 and len(partes[1]) <= 2:
            txt = partes[0].replace(".", "") + "." + partes[1]
        else:
            txt = txt.replace(",", "")
    txt = re.sub(r"[^0-9.-]", "", txt)
    try:
        n = float(txt)
        return float(default) if math.isnan(n) or not math.isfinite(n) else round(n, 2)
    except ValueError:
        return float(default)


def _guardar_borrador_activo_disco(filas: list[dict]):
    try:
        sig = json.dumps(filas, sort_keys=True, ensure_ascii=False)
        if sig == st.session_state.get("_draft_last_sig"):
            return
        _guardar_json_atomico(_DRAFT_PATH, {"updated_at": time.time(), "filas": filas})
        st.session_state["_draft_last_sig"] = sig
    except Exception:
        pass


def _cargar_borrador_activo_disco() -> list[dict]:
    data = _cargar_json_seguro(_DRAFT_PATH, {})
    filas = data.get("filas") if isinstance(data, dict) else []
    return filas if isinstance(filas, list) else []


def _leer_sesion_disco() -> dict | None:
    data = _cargar_json_seguro(_SESSION_PATH, {})
    if not data:
        return None
    try:
        ts = float(data.get("ts") or 0)
        if time.time() - ts > _SESSION_TTL_SEG:
            return None
        usr = data.get("usuario")
        if isinstance(usr, dict) and usr.get("dni"):
            return usr
    except Exception:
        pass
    return None


def _guardar_sesion_disco(usr: dict | None):
    try:
        if not usr:
            if os.path.exists(_SESSION_PATH):
                os.remove(_SESSION_PATH)
            return
        _guardar_json_atomico(_SESSION_PATH, {"ts": time.time(), "usuario": usr})
    except Exception:
        pass


def _restaurar_sesion_query_params():
    if st.session_state.get("entro_erp") and st.session_state.get("usuario_autenticado"):
        return

    token = st.query_params.get("fosso_s")
    fn_verify = getattr(auth, "verificar_token_sesion", None) or getattr(auth, "validar_sesion", None)
    if token and callable(fn_verify):
        try:
            usr = fn_verify(token)
            if isinstance(usr, dict) and usr.get("dni"):
                st.session_state["usuario_autenticado"] = usr
                st.session_state["entro_erp"] = True
                _guardar_sesion_disco(usr)
                return
        except Exception:
            pass

    dni_qp = st.query_params.get("fosso_d")
    nom_qp = st.query_params.get("fosso_n")
    usr_disk = _leer_sesion_disco()

    if usr_disk and (not dni_qp or str(usr_disk.get("dni")) == str(dni_qp)):
        st.session_state["usuario_autenticado"] = usr_disk
        st.session_state["entro_erp"] = True
        return

    if dni_qp:
        usr_fb = {"dni": str(dni_qp), "nombre_saludo": str(nom_qp or dni_qp)}
        st.session_state["usuario_autenticado"] = usr_fb
        st.session_state["entro_erp"] = True
        _guardar_sesion_disco(usr_fb)


def _persistir_sesion_query_params(usr: dict | None):
    _guardar_sesion_disco(usr)
    if not usr:
        for k in ("fosso_s", "fosso_d", "fosso_n"):
            if k in st.query_params:
                del st.query_params[k]
        return
    fn_tok = getattr(auth, "crear_token_sesion", None) or getattr(auth, "generar_token_sesion", None)
    if callable(fn_tok):
        try:
            st.query_params["fosso_s"] = str(fn_tok(usr))
            return
        except Exception:
            pass
    if usr.get("dni"):
        st.query_params["fosso_d"] = str(usr.get("dni"))
        st.query_params["fosso_n"] = str(usr.get("nombre_saludo") or "")


@st.cache_data(ttl=300, show_spinner=False)
def _cached_cerrados() -> dict[str, dict]:
    eliminados = _cargar_eliminados_disco()
    merged: dict[str, dict] = {}
    fn = getattr(db, "cargar_cerrados_bd", None)
    if callable(fn):
        try:
            bd_data = fn() or {}
            if isinstance(bd_data, dict):
                merged.update(bd_data)
        except Exception:
            pass
    merged.update(_cargar_cerrados_disco())
    return {k: v for k, v in merged.items() if str(k).strip() not in eliminados}


@st.cache_data(ttl=300, show_spinner=False)
def _cached_cuentas() -> list[dict]:
    fn = getattr(db, "listar_cuentas_por_pagar_bd", None)
    return fn() if callable(fn) else []


@st.cache_data(ttl=600, show_spinner=False)
def _cached_proveedores_bd() -> list[str]:
    fn = getattr(db, "listar_proveedores_bd", None)
    return fn() if callable(fn) else []


def _limpiar_cache_bd():
    _cached_cerrados.clear()
    _cached_cuentas.clear()
    _cached_proveedores_bd.clear()
    st.session_state["_cxp_force_reload"] = True
    st.session_state["_adj_bd_checked_sig"] = ""


def _limpiar_prov(val) -> str:
    txt = _limpiar_txt_ui(val, "")
    if not txt:
        return ""
    txt = re.sub(r"\s+", " ", txt.upper())
    if txt in {"SIN PROVEEDOR"}:
        return ""
    return txt


def _es_exonerado_igv(rubro: str) -> bool:
    return str(rubro or "").strip().lower() in RUBROS_EXONERADOS_IGV


def _calc_sin_igv(total: float, rubro: str) -> float:
    tot = round(float(total or 0.0), 2)
    return tot if _es_exonerado_igv(rubro) else round(tot / 1.18, 2)


def _fmt_soles(val: float) -> str:
    n = round(float(val or 0.0), 2)
    return f"S/ {n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _parse_cancelado(val, fallback: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    txt = str(val or "").replace("🟢", "").replace("🔴", "").strip().upper()
    if txt in {"CANCELADO", "PAGADO", "TRUE", "1", "SI", "SÍ"}:
        return True
    if txt in {"PENDIENTE", "FALSE", "0", "NO"}:
        return False
    return bool(fallback)


def _obtener_insumo(row: dict) -> str:
    return _limpiar_txt_ui(row.get("INSUMO") or row.get("Insumo") or row.get("insumo"), "").upper()


def _obtener_um(row: dict) -> str:
    return _limpiar_txt_ui(row.get("UNIDAD") or row.get("UM") or row.get("unidad"), "und")


def _obtener_cant(row: dict) -> float:
    return float(row.get("CANTIDAD") if row.get("CANTIDAD") is not None else (row.get("CANT") or 0.0))


def _obtener_orden(row: dict) -> str:
    return _limpiar_txt_ui(
        row.get("ORDEN") or row.get("ORDEN DE PEDIDO") or row.get("codigo_orden") or row.get("ORDEN_ORIGEN"), ""
    ).upper()


def _lista_proveedores() -> list[str]:
    maestros = getattr(db, "PROVEEDORES_MAESTROS", DEFAULT_PROVEEDORES)
    fn_verd = getattr(db, "obtener_proveedores_verduras", None)
    verduras = fn_verd() if callable(fn_verd) else []
    en_bd = _cached_proveedores_bd()
    base = list(DEFAULT_PROVEEDORES) + list(maestros or []) + list(verduras or []) + list(en_bd or []) + list(st.session_state.proveedores_extra)
    out = []
    for p in base:
        limpio = _limpiar_prov(p)
        if limpio and limpio not in out:
            out.append(limpio)
    return sorted(out)


def _lista_rubros() -> list[str]:
    fn_rub = getattr(db, "obtener_rubros_actuales", None)
    base_db = fn_rub() if callable(fn_rub) else getattr(db, "RUBROS_OFICIALES", DEFAULT_RUBROS)
    base = list(base_db or DEFAULT_RUBROS) + list(st.session_state.rubros_extra)
    out = []
    for r in base:
        limpio = _limpiar_txt_ui(r, "")
        if limpio and limpio not in out:
            out.append(limpio)
    return out


def _lista_operaciones() -> list[str]:
    base_db = getattr(db, "CENTROS_COSTO", DEFAULT_OPERACIONES)
    base = list(base_db or DEFAULT_OPERACIONES) + list(st.session_state.operaciones_extra)
    out = []
    for op in base:
        limpio = _limpiar_txt_ui(op, "").upper()
        if limpio and limpio not in out:
            out.append(limpio)
    return out


def _metodos_pago() -> list[str]:
    met = getattr(db, "METODOS_PAGO_FOSSO", None)
    return list(met) if met else ["tarjeta Sr Milagros", "telecrédito", "Caja chica", "Caja pilar", "Otros metodos"]


def _norm_sem(val) -> str:
    fn = getattr(db, "normalizar_semana", None)
    if callable(fn):
        return fn(val)
    txt = "".join(ch for ch in str(val or "") if ch.isdigit())
    return txt.lstrip("0") or ("0" if txt else "")


def _predecir_rubro(insumo: str, proveedor: str) -> str:
    fn = getattr(db, "predecir_rubro_insumo", None)
    if callable(fn):
        res = fn(insumo, proveedor)
        if isinstance(res, (tuple, list)) and res:
            return str(res[0])
    return "Insumos menores"


def _clasificar_rubro_inteligente(insumo: str, proveedor: str = "", rubros_opts: list[str] | None = None) -> str:
    opts = rubros_opts or _lista_rubros()

    def _match_opt(nombre: str) -> str:
        for o in opts:
            if o.strip().lower() == nombre.strip().lower():
                return o
        return nombre

    txt = re.sub(r"\s+", " ", str(insumo or "").strip().lower())
    if not txt:
        return _match_opt("Insumos menores")
    if any(k in txt for k in ["cocona", "platano", "plátano", "banana", "manzana", "pera", "naranja", "mandarina", "papaya", "piña", "pina", "mango", "uva", "fresa", "sandia", "sandía", "melon", "melón", "palta", "maracuya", "maracuyá", "limon", "limón", "chirimoya", "granadilla", "kiwi", "durazno", "tuna", "arandano", "arándano"]):
        return _match_opt("Frutas")
    if any(k in txt for k in ["arveja", "camote", "cebolla", "repollo", "culantro", "espinaca", "lechuga", "pepinillo", "pimiento", "rabanito", "tomate", "zanahoria", "apio", "poro", "zapallo", "choclo", "maiz morado", "maíz morado", "brocoli", "brócoli", "coliflor", "berenjena", "vainita", "ajo", "kion", "jengibre", "beterraga", "nabo", "acelga", "albahaca", "hierba buena", "hierbabuena", "rocoto", "aji", "ají", "papa ", "papa", "yuca", "olluco", "oca", "mashua"]):
        return _match_opt("Verduras")
    if any(k in txt for k in ["pollo", "gallina", "res ", "carne", "cerdo", "chancho", "churrasco", "panceta", "mondongo", "molleja", "higado", "hígado", "pavita", "pavo", "cordero", "cabrito", "pescado", "tilapia", "bonito", "jurel", "caballa", "langostino", "camaron", "camarón", "atun filete"]):
        return _match_opt("Carnes")
    if any(k in txt for k in ["hot dog", "salchicha", "jamon", "jamón", "chorizo", "tocino", "mortadela", "cabano"]):
        return _match_opt("Embutidos")
    if any(k in txt for k in ["leche", "queso", "yogurt", "mantequilla", "crema de leche", "natilla"]):
        return _match_opt("Lácteos")
    if any(k in txt for k in ["arroz", "azucar", "azúcar", "aceite", "fideo", "tallarin", "tallarín", "lenteja", "frejol", "frijol", "garbanzo", "alverja", "arveja partida", "sal ", "sal x", "aji nomoto", "ajinomoto", "conserva", "atun", "atún", "galleta", "avena", "quinua", "chocolate para taza", "gelatina", "harina", "maicena", "vinagre", "sillao", "mayonesa", "mostaza", "ketchup", "mani", "maní"]):
        return _match_opt("Abarrotes")
    if any(k in txt for k in ["lejia", "lejía", "detergente", "lavavajilla", "desinfectante", "trapeador", "escoba", "esponja", "bolsa", "taper", "envase", "servilleta", "papel higienico"]):
        return _match_opt("Descartables") if any(d in txt for d in ["taper", "envase", "bolsa", "servilleta", "vaso", "plato"]) else _match_opt("Limpieza")
    return _match_opt(_predecir_rubro(insumo, proveedor))


def _mapa_historico_proveedores_insumo(op_preferida: str = "") -> dict[str, str]:
    mapa_global, mapa_op = {}, {}

    def _norm_ins(txt: str) -> str:
        return re.sub(r"\s+", " ", str(txt or "").strip().upper())

    def _registrar(filas: list[dict] | None) -> None:
        if not isinstance(filas, list):
            return
        for f in filas:
            ins = _norm_ins(_obtener_insumo(f))
            prov = _limpiar_prov(f.get("PROVEEDOR"))
            if not ins or not prov:
                continue
            mapa_global[ins] = prov
            if op_preferida and str(f.get("OP") or "").strip().upper() == op_preferida.strip().upper():
                mapa_op[ins] = prov

    cerrados = _cached_cerrados()
    for clave in sorted(cerrados.keys()):
        _registrar((cerrados.get(clave) or {}).get("filas"))
    for k, filas in (st.session_state.get("presupuestos_guardados_bd") or {}).items():
        if k != "ACTIVO":
            _registrar(filas)
    merged = dict(mapa_global)
    merged.update(mapa_op)
    return merged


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
        cant_txt = (partes[2] if len(partes) >= 3 else "1").replace(",", ".")
        try:
            cantidad = round(float(re.sub(r"[^0-9.-]", "", cant_txt) or 1), 2)
        except ValueError:
            cantidad = 1.0
        filas.append({"INSUMO": partes[0].upper(), "UNIDAD": (partes[1].lower() if len(partes) >= 2 else "und") or "und", "CANTIDAD": cantidad, "PROVEEDOR": ""})
    return filas


def _normalizar_filas_borrador(df_or_rows) -> list[dict]:
    records = df_or_rows.to_dict("records") if isinstance(df_or_rows, pd.DataFrame) else list(df_or_rows or [])
    out = []
    for r in records:
        ins = _limpiar_txt_ui(r.get("INSUMO"), "").upper()
        und = _limpiar_txt_ui(r.get("UNIDAD"), "und")
        try:
            cant = float(r.get("CANTIDAD") if r.get("CANTIDAD") is not None else 0.0)
            if math.isnan(cant):
                cant = 0.0
        except (ValueError, TypeError):
            cant = 0.0
        prov = _limpiar_prov(r.get("PROVEEDOR"))
        if ins or und != "und" or cant or prov:
            out.append({"INSUMO": ins, "UNIDAD": und, "CANTIDAD": cant, "PROVEEDOR": prov})
    return out


def _fusionar_estado_editor_orden(base_rows: list[dict], df_actual: pd.DataFrame, editor_key: str) -> tuple[list[dict], list[int]]:
    filas = [{"SEL": False, **r} for r in _normalizar_filas_borrador(base_rows)]
    state = st.session_state.get(editor_key)
    if isinstance(state, dict):
        for idx_k, cambios in (state.get("edited_rows") or {}).items():
            idx = int(idx_k)
            if 0 <= idx < len(filas) and isinstance(cambios, dict):
                filas[idx].update(cambios)
        for row_add in state.get("added_rows") or []:
            if isinstance(row_add, dict):
                filas.append({
                    "SEL": bool(row_add.get("SEL", False)),
                    "INSUMO": _limpiar_txt_ui(row_add.get("INSUMO"), "").upper(),
                    "UNIDAD": _limpiar_txt_ui(row_add.get("UNIDAD"), "und"),
                    "CANTIDAD": float(row_add.get("CANTIDAD") or 0.0),
                    "PROVEEDOR": _limpiar_prov(row_add.get("PROVEEDOR")),
                })
        deleted = {int(i) for i in (state.get("deleted_rows") or [])}
        if deleted:
            filas = [r for i, r in enumerate(filas) if i not in deleted]
    elif isinstance(df_actual, pd.DataFrame) and not df_actual.empty:
        filas = [
            {
                "SEL": bool(r.get("SEL", False)),
                "INSUMO": _limpiar_txt_ui(r.get("INSUMO"), "").upper(),
                "UNIDAD": _limpiar_txt_ui(r.get("UNIDAD"), "und"),
                "CANTIDAD": float(r.get("CANTIDAD") or 0.0),
                "PROVEEDOR": _limpiar_prov(r.get("PROVEEDOR")),
            }
            for r in df_actual.to_dict("records")
        ]

    limpias, sel_indices = [], []
    for r in filas:
        ins = _limpiar_txt_ui(r.get("INSUMO"), "").upper()
        und = _limpiar_txt_ui(r.get("UNIDAD"), "und")
        try:
            cant = float(r.get("CANTIDAD") if r.get("CANTIDAD") is not None else 0.0)
            if math.isnan(cant):
                cant = 0.0
        except (ValueError, TypeError):
            cant = 0.0
        prov = _limpiar_prov(r.get("PROVEEDOR"))
        if ins or und != "und" or cant or prov:
            limpias.append({"INSUMO": ins, "UNIDAD": und, "CANTIDAD": cant, "PROVEEDOR": prov})
            if bool(r.get("SEL", False)):
                sel_indices.append(len(limpias) - 1)
    return limpias, sel_indices


def _analizar_factura_con_ia(archivo_bytes: bytes, mime_type: str, filas_ref: list[dict], proveedores_ref: list[str]) -> dict:
    api_key = ""
    if hasattr(st, "secrets"):
        api_key = str(st.secrets.get("GEMINI_API_KEY") or "").strip()
        if not api_key and "general" in st.secrets:
            api_key = str(st.secrets["general"].get("GEMINI_API_KEY") or "").strip()
    if not api_key:
        api_key = str(os.getenv("GEMINI_API_KEY") or "").strip()
    if not api_key:
        return {"error": "Falta GEMINI_API_KEY en secrets o variables de entorno."}

    try:
        with urllib.request.urlopen(f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}", timeout=20) as resp:
            data_list = json.loads(resp.read().decode("utf-8"))
        modelos_disponibles = [
            str(m.get("name") or "").replace("models/", "", 1)
            for m in (data_list.get("models") or [])
            if "generateContent" in (m.get("supportedGenerationMethods") or []) and "gemini" in str(m.get("name") or "").lower()
        ]
    except Exception as exc:
        return {"error": f"Error al consultar modelos disponibles: {exc}"}

    modelos_texto_vision = [
        m for m in modelos_disponibles
        if not any(bad in m.lower() for bad in ("image", "audio", "tts", "live", "embedding", "veo", "imagen"))
    ]
    modelos_ordenados = sorted(
        modelos_texto_vision or modelos_disponibles,
        key=lambda n: (0 if n == "gemini-2.5-flash" else (1 if "2.5-flash" in n else (2 if "flash" in n.lower() else 3)), n),
    )

    resumen_filas = [
        {"idx": i, "orden": str(f.get("ORDEN") or ""), "insumo": str(f.get("INSUMO") or ""), "unidad": str(f.get("UNIDAD") or ""), "cantidad": float(f.get("CANTIDAD") or 0.0)}
        for i, f in enumerate(filas_ref[:60])
    ]
    prompt = (
        "Analiza esta factura o boleta comercial peruana (imagen o PDF). Devuelve SOLO JSON válido sin texto extra:\n"
        '{"proveedor": "STRING", "numero_factura": "STRING", "items": [{"insumo_factura": "STRING", "cantidad": 0.0, "precio_unitario": 0.0, "descuento": 0.0, "total_linea": 0.0}]}\n'
        "Reglas: incluye descuentos reales por línea en 'descuento' (número positivo); 'total_linea' debe ser el importe final de la línea ya descontado; extrae el número de serie y correlativo en 'numero_factura' (ej. F001-0012345).\n"
        f"Proveedores conocidos: {json.dumps(proveedores_ref[:60], ensure_ascii=False)}\n"
        f"Insumos referencia de la tabla: {json.dumps(resumen_filas, ensure_ascii=False)}"
    )
    payload = {
        "contents": [{"parts": [{"text": prompt}, {"inline_data": {"mime_type": mime_type or "image/jpeg", "data": base64.b64encode(archivo_bytes).decode("utf-8")}}]}],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
    }

    ultimo_error = ""
    for idx_m, modelo in enumerate(modelos_ordenados[:3]):
        if idx_m > 0:
            time.sleep(1.5)
        req = urllib.request.Request(
            f"https://generativelanguage.googleapis.com/v1beta/models/{modelo}:generateContent?key={api_key}",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            texto = re.sub(r"^```json\s*|\s*```$", "", data["candidates"][0]["content"]["parts"][0]["text"].strip(), flags=re.IGNORECASE)
            parsed = json.loads(texto)
            return parsed if isinstance(parsed, dict) else {"error": "Respuesta IA inválida."}
        except Exception as exc:
            ultimo_error = f"{modelo}: {exc}"
    return {"error": f"No se pudo analizar con ningún modelo ({ultimo_error})."}


def _aplicar_factura_ia_a_filas(resultado_ia: dict, filas: list[dict], proveedores_opts: list[str]) -> tuple[list[dict], dict]:
    actualizadas = [dict(f) for f in filas]
    items_ia = resultado_ia.get("items") or []
    num_fac = _limpiar_txt_ui(resultado_ia.get("numero_factura"), "").upper()
    prov_raw = _limpiar_prov(resultado_ia.get("proveedor"))
    prov_match = prov_raw
    if prov_raw:
        candidatos = difflib.get_close_matches(prov_raw, proveedores_opts, n=1, cutoff=0.65)
        if candidatos:
            prov_match = candidatos[0]

    nombres_filas = [str(f.get("INSUMO") or "").strip().upper() for f in actualizadas]
    usados, matches, ordenes_tocadas = set(), 0, set()
    for it in items_ia:
        nom_ia = str(it.get("insumo_factura") or "").strip().upper()
        if not nom_ia:
            continue
        best_idx, best_ratio = -1, 0.0
        for i, nom_f in enumerate(nombres_filas):
            if i in usados or not nom_f:
                continue
            if nom_ia == nom_f or nom_f in nom_ia or nom_ia in nom_f:
                best_idx, best_ratio = i, 1.0
                break
            ratio = difflib.SequenceMatcher(None, nom_ia, nom_f).ratio()
            if ratio > best_ratio:
                best_ratio, best_idx = ratio, i
        if best_idx >= 0 and best_ratio >= 0.45:
            usados.add(best_idx)
            matches += 1
            fila = actualizadas[best_idx]
            cant_tabla = float(fila.get("CANTIDAD") or 0.0)
            cant_ia = abs(float(it.get("cantidad") or 0.0))
            cant = cant_tabla if cant_tabla > 0 else cant_ia
            prec_ia = abs(float(it.get("precio_unitario") or 0.0))
            desc_ia = abs(float(it.get("descuento") or 0.0))
            tot_ia = abs(float(it.get("total_linea") or 0.0))
            bruto_calc = round(cant * prec_ia, 2) if (cant > 0 and prec_ia > 0) else 0.0
            if prec_ia <= 0 and tot_ia > 0 and cant > 0:
                prec_ia = round((tot_ia + desc_ia) / cant, 2)
                bruto_calc = round(cant * prec_ia, 2)
            if tot_ia <= 0 and bruto_calc > 0:
                tot_ia = round(max(0.0, bruto_calc - desc_ia), 2)
            if cant_tabla <= 0 and cant_ia > 0:
                fila["CANTIDAD"] = round(cant_ia, 2)
            fila["PRECIO"] = round(prec_ia, 2)
            fila["DESCUENTO"] = round(desc_ia, 2)
            fila["TOTAL"] = round(tot_ia, 2)
            fila["TOTAL_MANUAL"] = tot_ia > 0
            fila["COSTO SIN IGV"] = _calc_sin_igv(fila["TOTAL"], fila.get("RUBRO") or "")
            if num_fac:
                fila["NÚMERO DE FACTURA"] = num_fac
            if prov_match and not _limpiar_prov(fila.get("PROVEEDOR")):
                fila["PROVEEDOR"] = prov_match
            if fila.get("ORDEN"):
                ordenes_tocadas.add(str(fila["ORDEN"]).strip().upper())

    if num_fac and ordenes_tocadas:
        for fila in actualizadas:
            if str(fila.get("ORDEN") or "").strip().upper() in ordenes_tocadas and not _limpiar_txt_ui(fila.get("NÚMERO DE FACTURA"), ""):
                fila["NÚMERO DE FACTURA"] = num_fac

    return actualizadas, {"proveedor": prov_match, "numero_factura": num_fac, "matches": matches, "total_items_ia": len(items_ia), "ordenes": sorted(ordenes_tocadas)}


def _parsear_num_pegado(val) -> float:
    return _parsear_monto_seguro(val, 0.0)


def _aplicar_pegado_precios_a_filas(texto: str, filas: list[dict], rubros_opts: list[str]) -> tuple[list[dict], dict]:
    actualizadas = [dict(f) for f in filas]
    lineas_parsed = []

    for raw in str(texto or "").splitlines():
        linea = raw.strip()
        if not linea:
            continue
        partes = [p.strip() for p in re.split(r"\t+|\s{2,}|[|;]", linea) if p.strip()]
        if len(partes) < 2:
            tokens_sp = linea.split()
            nums_idx = [i for i, t in enumerate(tokens_sp) if re.match(r"^(?:S/)?[\d.,]+$", t, flags=re.IGNORECASE)]
            if len(nums_idx) >= 2:
                first_num = nums_idx[0]
                posible_und = (
                    tokens_sp[first_num - 1]
                    if first_num >= 2 and re.match(r"^[a-zA-Z]{1,10}\.?$", tokens_sp[first_num - 1])
                    else ""
                )
                nom_end = first_num - 1 if posible_und else first_num
                insumo_txt = " ".join(tokens_sp[:nom_end]).strip()
                nums = tokens_sp[first_num:]
                if insumo_txt and len(nums) >= 2:
                    partes = [insumo_txt] + ([posible_und] if posible_und else []) + nums

        if len(partes) < 2:
            continue
        cab = " ".join(partes[:3]).lower()
        if "insumo" in cab and ("precio" in " ".join(partes).lower() or "total" in " ".join(partes).lower()):
            continue

        insumo = partes[0].upper()
        prec = 0.0
        tot = 0.0

        if len(partes) == 2:
            prec = abs(_parsear_num_pegado(partes[1]))
        elif len(partes) == 3:
            prec = abs(_parsear_num_pegado(partes[1]))
            tot = abs(_parsear_num_pegado(partes[2]))
        elif len(partes) >= 5 and re.search(r"[a-zA-Z]", partes[1]):
            prec = abs(_parsear_num_pegado(partes[3]))
            tot = abs(_parsear_num_pegado(partes[4]))
        else:
            prec = abs(_parsear_num_pegado(partes[2]))
            tot = abs(_parsear_num_pegado(partes[3]))

        if insumo:
            lineas_parsed.append({"insumo": insumo, "prec": prec, "tot": tot})

    stop_tokens = {"DE", "CON", "SIN", "PARA", "POR", "LA", "EL", "LOS", "LAS", "X", "ML", "GR", "KG", "LT", "UND", "GALON", "SACO", "PAQT"}

    def _tokens(txt: str) -> set[str]:
        limpio = re.sub(r"[^A-Z0-9ÁÉÍÓÚÑ ]+", " ", str(txt or "").upper())
        return {t for t in limpio.split() if len(t) >= 3 and t not in stop_tokens}

    nombres_filas = [str(f.get("INSUMO") or "").strip().upper() for f in actualizadas]
    tokens_filas = [_tokens(n) for n in nombres_filas]
    usados = set()
    matches = 0
    sin_cruce = []

    for item in lineas_parsed:
        nom = item["insumo"]
        toks = _tokens(nom)
        best_idx, best_score = -1, 0.0
        for i, nom_f in enumerate(nombres_filas):
            if i in usados or not nom_f:
                continue
            if nom == nom_f or nom_f in nom or nom in nom_f:
                best_idx, best_score = i, 1.0
                break
            seq = difflib.SequenceMatcher(None, nom, nom_f).ratio()
            overlap = (len(toks & tokens_filas[i]) / max(1, min(len(toks), len(tokens_filas[i])))) if (toks and tokens_filas[i]) else 0.0
            score = max(seq, overlap * 0.92)
            if score > best_score:
                best_score, best_idx = score, i

        if best_idx >= 0 and best_score >= 0.45:
            usados.add(best_idx)
            matches += 1
            fila = actualizadas[best_idx]
            cant_tabla = float(fila.get("CANTIDAD") or 0.0)
            desc_tabla = float(fila.get("DESCUENTO") or 0.0)
            prec = item["prec"]
            tot = item["tot"]

            if tot > 0:
                fila["TOTAL"] = round(tot, 2)
                fila["TOTAL_MANUAL"] = True
                fila["PRECIO"] = round(prec, 2) if prec > 0 else (round((tot + desc_tabla) / cant_tabla, 2) if cant_tabla > 0 else 0.0)
            else:
                fila["PRECIO"] = round(prec, 2)
                fila["TOTAL"] = round(max(0.0, (cant_tabla * prec) - desc_tabla), 2) if cant_tabla > 0 else 0.0
                fila["TOTAL_MANUAL"] = False

            rub = _limpiar_txt_ui(fila.get("RUBRO"), "") or _clasificar_rubro_inteligente(nom, fila.get("PROVEEDOR") or "", rubros_opts)
            fila["RUBRO"] = rub
            fila["COSTO SIN IGV"] = _calc_sin_igv(fila["TOTAL"], rub)
        else:
            sin_cruce.append(nom)

    return actualizadas, {"total": len(lineas_parsed), "matches": matches, "sin_cruce": sin_cruce}


def _generar_excel_orden_pedido(filas: list[dict], op: str, sem: str, fecha_pedido: str, observaciones: str = "—") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Orden de Pedido"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    green_fill = PatternFill("solid", fgColor="1B6B3A")
    zebra_fill = PatternFill("solid", fgColor="F2F7F4")

    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            img = XLImage(LOGO_PATH)
            img.height, img.width = 42, 130
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A3:E3")
    ws["A3"] = "ORDEN DE PEDIDO - FOSSO"
    ws["A3"].font = Font(name="Calibri", size=14, bold=True)
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")

    for i, (k, v) in enumerate([("OP", op), ("FECHA PEDIDO", fecha_pedido), ("SEM", sem), ("OBSERVACIONES", observaciones or "—")], start=4):
        ws[f"A{i}"] = k
        ws[f"A{i}"].font = Font(name="Calibri", size=10, bold=True, color="1B6B3A")
        ws.merge_cells(f"B{i}:E{i}")
        ws[f"B{i}"] = v
        for col in ("A", "B", "C", "D", "E"):
            ws[f"{col}{i}"].border = border

    headers = ["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=9, column=idx, value=h)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = green_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    start_row = 10
    for r_i, f in enumerate(filas, start=start_row):
        vals = [
            _limpiar_prov(f.get("PROVEEDOR")),
            _obtener_insumo(f),
            _obtener_um(f),
            _obtener_cant(f),
            _limpiar_txt_ui(f.get("OBSERVACIONES"), ""),
        ]
        fill = zebra_fill if r_i % 2 == 0 else None
        for c_i, val in enumerate(vals, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=val)
            cell.border = border
            if fill:
                cell.fill = fill

    last_row = max(start_row, start_row + len(filas) - 1)
    ws.auto_filter.ref = f"A9:E{last_row}"

    for i, w in enumerate([22, 44, 14, 14, 26], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _generar_pdf_orden_pedido(filas: list[dict], op: str, sem: str, fecha_pedido: str, observaciones: str = "—") -> bytes | None:
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except Exception:
        return None
    bio = io.BytesIO()
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=18, rightMargin=18, topMargin=16, bottomMargin=18)
    styles = getSampleStyleSheet()
    elems = []

    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            logo = RLImage(LOGO_PATH, width=120, height=38)
            logo.hAlign = "LEFT"
            elems.append(logo)
            elems.append(Spacer(1, 4))
        except Exception:
            pass

    elems.append(Paragraph("<b>ORDEN DE PEDIDO - FOSSO</b>", styles["Title"]))
    elems.append(Paragraph(f"<b>OP:</b> {op} | <b>FECHA PEDIDO:</b> {fecha_pedido} | <b>SEM:</b> {sem} | <b>OBS:</b> {observaciones}", styles["Normal"]))
    elems.append(Spacer(1, 10))

    data = [["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]] + [
        [_limpiar_prov(f.get("PROVEEDOR")), _obtener_insumo(f), _obtener_um(f), f"{_obtener_cant(f):.2f}", _limpiar_txt_ui(f.get("OBSERVACIONES"), "")]
        for f in filas
    ]
    t = Table(data, repeatRows=1, colWidths=[150, 340, 80, 85, 145])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B6B3A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F7F4")]),
    ]))
    elems.append(t)
    doc.build(elems)
    return bio.getvalue()


def _generar_excel_cxp_por_proveedor(df_cxp: pd.DataFrame) -> bytes:
    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1B6B3A")
    ok_fill = PatternFill("solid", fgColor="D9EAD3")
    pend_fill = PatternFill("solid", fgColor="F4CCCC")
    headers = [
        "FECHA PEDIDO", "FECHA PAGO", "SEM", "OP", "PROVEEDOR", "ORDEN",
        "MONTO DEUDA", "MONTO PAGADO", "SALDO RESTANTE", "SALDO A FAVOR",
        "ESTADO", "MÉTODO PAGO", "FACTURA", "CUENTA / YAPE",
    ]
    ws_res = wb.active
    ws_res.title = "RESUMEN"

    def _escribir_hoja(ws, sub_df: pd.DataFrame):
        ws.append(headers)
        for col_i in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_i)
            c.fill, c.font, c.border = hdr_fill, Font(name="Calibri", size=10, bold=True, color="FFFFFF"), border
        for _, r in sub_df.iterrows():
            est_txt = str(r.get("ESTADO") or "Pendiente").upper()
            cancelado = "CANCELADO" in est_txt
            ws.append([
                _limpiar_txt_ui(r.get("FECHA_PEDIDO"), ""),
                _limpiar_txt_ui(r.get("FECHA_PAGO"), "") if cancelado else "",
                _limpiar_txt_ui(r.get("SEM"), ""),
                _limpiar_txt_ui(r.get("OP"), ""),
                _limpiar_prov(r.get("PROVEEDOR")),
                _limpiar_txt_ui(r.get("ORDEN"), ""),
                round(float(r.get("MONTO_DEUDA") or 0.0), 2),
                round(float(r.get("MONTO_PAGADO") or 0.0), 2),
                round(float(r.get("SALDO_RESTANTE") or 0.0), 2),
                round(float(r.get("SALDO_A_FAVOR") or 0.0), 2),
                "CANCELADO" if cancelado else "PENDIENTE",
                _limpiar_txt_ui(r.get("METODO_PAGO"), ""),
                _limpiar_txt_ui(r.get("FACTURA"), ""),
                _limpiar_txt_ui(r.get("CUENTA_YAPE"), ""),
            ])
            curr_r = ws.max_row
            for c_i in range(1, len(headers) + 1):
                cell = ws.cell(row=curr_r, column=c_i)
                cell.border = border
                if c_i in (7, 8, 9, 10):
                    cell.number_format = '"S/ "#,##0.00'
                if c_i == 11:
                    cell.fill = ok_fill if cancelado else pend_fill

    if not df_cxp.empty:
        _escribir_hoja(ws_res, df_cxp)
        for prov in sorted({str(p).strip().upper() for p in df_cxp["PROVEEDOR"].dropna() if str(p).strip()}):
            ws_p = wb.create_sheet(title=re.sub(r"[\\/*?:\[\]]", "_", prov)[:31] or "PROV")
            _escribir_hoja(ws_p, df_cxp[df_cxp["PROVEEDOR"].astype(str).str.upper() == prov])
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _generar_excel_reporte_presupuesto(filas: list[dict], anio: str, sem: str, op: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ReportePresupuestos"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    green_fill = PatternFill("solid", fgColor="1B6B3A")
    red_fill = PatternFill("solid", fgColor="C0392B")
    blue_fill = PatternFill("solid", fgColor="00B0F0")

    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            img = XLImage(LOGO_PATH)
            img.height, img.width = 38, 122
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A4:Q4")
    ws["A4"] = "Reporte de presupuestos - FOSSO"
    ws["A4"].font = Font(name="Calibri", size=13, bold=True)
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center")

    provs = sorted({_limpiar_prov(f.get("PROVEEDOR")) for f in filas if _limpiar_prov(f.get("PROVEEDOR"))})
    rubs = sorted({_limpiar_txt_ui(f.get("RUBRO")) for f in filas if _limpiar_txt_ui(f.get("RUBRO"))})
    prov_txt = ", ".join(provs) if provs else "Todos"
    rub_txt = ", ".join(rubs) if rubs else "Todos"
    ws.merge_cells("A5:Q5")
    ws["A5"] = f"AÑO: {anio} | SEM: {sem} | OP: {op} | PROVEEDOR: {prov_txt} | RUBRO: {rub_txt}"
    ws["A5"].font = Font(name="Calibri", size=9, italic=True)
    ws["A5"].alignment = Alignment(horizontal="left", vertical="center")

    headers = [
        ("AÑO", green_fill), ("SEM", green_fill), ("OP", green_fill), ("ORDEN", green_fill),
        ("PROVEEDOR", red_fill), ("RUBRO", red_fill), ("Insumo", red_fill), ("UM", red_fill),
        ("CANT", red_fill), ("PRECIO SIN IGV", red_fill), ("PRECIO", red_fill), ("DESCUENTO", red_fill),
        ("TOTAL", red_fill), ("NÚMERO DE FACTURA", red_fill), ("ESTADO PAGO", green_fill),
        ("MÉTODO PAGO", green_fill), ("EERR", green_fill),
    ]
    for i, (h, fill) in enumerate(headers, start=1):
        c = ws.cell(row=7, column=i, value=h)
        c.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    fn_eerr = getattr(db, "obtener_eerr", None)
    totales_por_rubro: dict[str, float] = {}
    start_row = 8

    for idx, f in enumerate(filas, start=start_row):
        rub = _limpiar_txt_ui(f.get("RUBRO"), "Insumos menores")
        cant = round(float(f.get("CANTIDAD") or 0.0), 2)
        prec = round(float(f.get("PRECIO") or 0.0), 2)
        desc = round(float(f.get("DESCUENTO") or 0.0), 2)
        tot_num = round(max(0.0, (cant * prec) - desc), 2)
        totales_por_rubro[rub] = round(totales_por_rubro.get(rub, 0.0) + tot_num, 2)

        est_raw = _limpiar_txt_ui(f.get("ESTADO PAGO") or ("Cancelado" if f.get("CANCELADO") else "Pendiente"), "Pendiente")
        est = est_raw.replace("🟢", "").replace("🔴", "").strip()
        eerr = _limpiar_txt_ui(f.get("EERR") or (fn_eerr(rub) if callable(fn_eerr) else "Costo de ventas - Materia prima"), "Costo de ventas - Materia prima")

        vals = [
            _limpiar_txt_ui(f.get("AÑO"), anio),
            _limpiar_txt_ui(f.get("SEM"), sem),
            _limpiar_txt_ui(f.get("OP"), op),
            _limpiar_txt_ui(_obtener_orden(f)),
            _limpiar_prov(f.get("PROVEEDOR")),
            rub,
            _limpiar_txt_ui(_obtener_insumo(f)),
            _limpiar_txt_ui(_obtener_um(f), "und"),
            cant,
            f'=IF(OR(LOWER(F{idx})="verduras",LOWER(F{idx})="frutas"),K{idx},ROUND(K{idx}/1.18,2))',
            prec,
            desc,
            f"=ROUND((I{idx}*K{idx})-L{idx},2)",
            _limpiar_txt_ui(f.get("NÚMERO DE FACTURA")),
            est,
            _limpiar_txt_ui(f.get("MÉTODO PAGO")),
            eerr,
        ]
        for c_i, val in enumerate(vals, start=1):
            cell = ws.cell(row=idx, column=c_i, value=val)
            cell.border = border
            cell.font = Font(name="Calibri", size=9)
            if c_i in (9, 10, 11, 12, 13):
                cell.number_format = '"S/ "#,##0.00' if c_i != 9 else "#,##0.00"
            if c_i == 13:
                cell.fill = blue_fill
                cell.font = Font(name="Calibri", size=9, bold=True)

    last_row = max(start_row, start_row + len(filas) - 1)
    ws.auto_filter.ref = f"A7:Q{last_row}"

    res_start = last_row + 3
    ws.cell(row=res_start, column=6, value="RUBRO").fill = red_fill
    ws.cell(row=res_start, column=6).font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    ws.cell(row=res_start, column=6).border = border
    ws.cell(row=res_start, column=7, value="TOTAL POR RUBRO").fill = green_fill
    ws.cell(row=res_start, column=7).font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    ws.cell(row=res_start, column=7).border = border

    r_ptr = res_start + 1
    for rb, _mt in sorted(totales_por_rubro.items(), key=lambda x: -x[1]):
        c_rb = ws.cell(row=r_ptr, column=6, value=rb)
        c_rb.border = border
        c_rb.font = Font(name="Calibri", size=9)
        c_mt = ws.cell(row=r_ptr, column=7, value=f'=SUMIF($F${start_row}:$F${last_row},F{r_ptr},$M${start_row}:$M${last_row})')
        c_mt.border = border
        c_mt.fill = blue_fill
        c_mt.font = Font(name="Calibri", size=9, bold=True)
        c_mt.number_format = '"S/ "#,##0.00'
        r_ptr += 1

    anchos = [8, 7, 13, 14, 18, 16, 32, 10, 10, 14, 12, 12, 14, 18, 13, 16, 28]
    for i, w in enumerate(anchos, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _generar_pdf_reporte_presupuesto(filas: list[dict], anio: str, sem: str, op: str) -> bytes | None:
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import Image as RLImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except Exception:
        return None
    bio = io.BytesIO()
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=10, rightMargin=10, topMargin=12, bottomMargin=12)
    styles = getSampleStyleSheet()
    elems = []

    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            logo = RLImage(LOGO_PATH, width=105, height=32)
            logo.hAlign = "LEFT"
            elems.append(logo)
            elems.append(Spacer(1, 3))
        except Exception:
            pass

    provs = sorted({_limpiar_prov(f.get("PROVEEDOR")) for f in filas if _limpiar_prov(f.get("PROVEEDOR"))})
    rubs = sorted({_limpiar_txt_ui(f.get("RUBRO")) for f in filas if _limpiar_txt_ui(f.get("RUBRO"))})
    elems.append(Paragraph("<b>Reporte de presupuestos - FOSSO</b>", styles["Title"]))
    elems.append(Paragraph(
        f"AÑO: {anio} | SEM: {sem} | OP: {op} | PROVEEDOR: {', '.join(provs) or 'Todos'} | RUBRO: {', '.join(rubs) or 'Todos'}",
        styles["Normal"],
    ))
    elems.append(Spacer(1, 6))

    headers = [
        "AÑO", "SEM", "OP", "ORDEN", "PROVEEDOR", "RUBRO", "INSUMO", "UM",
        "CANT", "P. S/IGV", "PRECIO", "DESC", "TOTAL", "FACTURA", "ESTADO", "MÉTODO", "EERR",
    ]
    fn_eerr = getattr(db, "obtener_eerr", None)
    totales_por_rubro: dict[str, float] = {}
    rows_pdf = [headers]

    for f in filas:
        rub = _limpiar_txt_ui(f.get("RUBRO"), "Insumos menores")
        cant = round(float(f.get("CANTIDAD") or 0.0), 2)
        prec = round(float(f.get("PRECIO") or 0.0), 2)
        desc = round(float(f.get("DESCUENTO") or 0.0), 2)
        tot = round(max(0.0, (cant * prec) - desc), 2)
        p_sin_igv = _calc_sin_igv(prec, rub)
        totales_por_rubro[rub] = round(totales_por_rubro.get(rub, 0.0) + tot, 2)
        est = _limpiar_txt_ui(f.get("ESTADO PAGO") or ("Cancelado" if f.get("CANCELADO") else "Pendiente"), "Pendiente").replace("🟢", "").replace("🔴", "").strip()
        eerr = _limpiar_txt_ui(f.get("EERR") or (fn_eerr(rub) if callable(fn_eerr) else "Costo de ventas - Materia prima"), "Costo de ventas - Materia prima")

        rows_pdf.append([
            _limpiar_txt_ui(f.get("AÑO"), anio),
            _limpiar_txt_ui(f.get("SEM"), sem),
            _limpiar_txt_ui(f.get("OP"), op),
            _limpiar_txt_ui(_obtener_orden(f)),
            _limpiar_prov(f.get("PROVEEDOR")),
            rub,
            _limpiar_txt_ui(_obtener_insumo(f))[:26],
            _limpiar_txt_ui(_obtener_um(f), "und"),
            f"{cant:.2f}",
            f"S/ {p_sin_igv:.2f}",
            f"S/ {prec:.2f}",
            f"S/ {desc:.2f}",
            f"S/ {tot:.2f}",
            _limpiar_txt_ui(f.get("NÚMERO DE FACTURA")),
            est,
            _limpiar_txt_ui(f.get("MÉTODO PAGO")),
            eerr[:24],
        ])

    col_widths = [30, 26, 42, 54, 58, 54, 96, 30, 34, 44, 40, 36, 46, 56, 42, 46, 76]
    t = Table(rows_pdf, repeatRows=1, colWidths=col_widths)
    green_c = colors.HexColor("#1B6B3A")
    red_c = colors.HexColor("#C0392B")
    blue_c = colors.HexColor("#00B0F0")

    style_cmds = [
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, 0), 6.2),
        ("FONTSIZE", (0, 1), (-1, -1), 6.0),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("BACKGROUND", (12, 1), (12, -1), blue_c),
        ("ALIGN", (8, 1), (12, -1), "RIGHT"),
    ]
    for col_i in (0, 1, 2, 3, 14, 15, 16):
        style_cmds.append(("BACKGROUND", (col_i, 0), (col_i, 0), green_c))
    for col_i in (4, 5, 6, 7, 8, 9, 10, 11, 12, 13):
        style_cmds.append(("BACKGROUND", (col_i, 0), (col_i, 0), red_c))
    t.setStyle(TableStyle(style_cmds))
    elems.append(t)
    elems.append(Spacer(1, 10))

    res_rows = [["RUBRO", "TOTAL POR RUBRO"]] + [
        [rb, f"S/ {mt:,.2f}"] for rb, mt in sorted(totales_por_rubro.items(), key=lambda x: -x[1])
    ]
    t_res = Table(res_rows, colWidths=[120, 95], hAlign="LEFT")
    t_res.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), red_c),
        ("BACKGROUND", (1, 0), (1, 0), green_c),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 7.0),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("BACKGROUND", (1, 1), (1, -1), blue_c),
        ("ALIGN", (1, 1), (1, -1), "RIGHT"),
    ]))
    elems.append(t_res)

    doc.build(elems)
    return bio.getvalue()


def _sincronizar_ordenes_y_cuentas(filas_pres: list[dict], anio_def: str = "2027") -> list[dict]:
    grupos: dict[tuple[str, str, str, str], list[dict]] = {}
    for f in filas_pres:
        grupos.setdefault((str(f.get("AÑO") or anio_def).strip(), str(f.get("OP") or "ACP").strip().upper(), _norm_sem(f.get("SEM")) or "0", _limpiar_prov(f.get("PROVEEDOR"))), []).append(f)
    codigos_activos, filas_actualizadas = set(), []
    ordenes_map = dict(st.session_state.ordenes_en_curso)
    fn_gen = getattr(db, "generar_siguiente_codigo_orden", None)
    fn_reg = getattr(db, "registrar_orden_pedido_erp", None)
    fn_limp = getattr(db, "limpiar_ordenes_vacias_bd", None)
    fn_sync_cxp = getattr(db, "sincronizar_cuentas_desde_filas_bd", None)
    for (anio, op, sem, prov), items in grupos.items():
        clave_grupo = f"{anio}|{op}|{sem}|{prov}"
        cod_orden = next((k for k, v in ordenes_map.items() if v.get("clave_grupo") == clave_grupo), None)
        if not cod_orden:
            cod_orden = fn_gen(anio) if callable(fn_gen) else f"ORD-{anio}-1"
            ordenes_map[cod_orden] = {"codigo_orden": cod_orden, "clave_grupo": clave_grupo, "anio": anio, "op": op, "sem": sem, "proveedor": prov, "fecha_pedido": str(items[0].get("FECHA_PEDIDO") or date.today())}
        codigos_activos.add(cod_orden)
        if callable(fn_reg):
            fn_reg(codigo_orden=cod_orden, anio=anio, op=op, sem=sem, proveedor=prov, fecha_pedido=str(items[0].get("FECHA_PEDIDO") or date.today()), estado="EN_PRESUPUESTO")
        for it in items:
            copia = dict(it)
            copia["ORDEN"] = cod_orden
            copia.pop("ORDEN_ORIGEN", None)
            filas_actualizadas.append(copia)
    st.session_state.ordenes_en_curso = ordenes_map
    if callable(fn_limp):
        fn_limp(codigos_activos)
    if callable(fn_sync_cxp):
        fn_sync_cxp(filas_actualizadas, anio_def=anio_def)
    _limpiar_cache_bd()
    return filas_actualizadas


def _eliminar_cxp_de_grupo(anio_d: str, op_d: str, sem_d: str, filas_borradas: list[dict]):
    ordenes_borradas = {
        _obtener_orden(f) for f in (filas_borradas or []) if _obtener_orden(f)
    }
    clave_grupo_corto = f"{anio_d}|{op_d}|{_norm_sem(sem_d) or '0'}"

    pagos_map = dict(st.session_state.get("cxp_pagos_manuales_map") or {})
    keys_a_quitar = [
        k for k in pagos_map
        if k in ordenes_borradas or k.startswith(clave_grupo_corto + "|")
    ]
    for k in keys_a_quitar:
        pagos_map.pop(k, None)
    st.session_state["cxp_pagos_manuales_map"] = pagos_map
    _guardar_cxp_meta_disco()

    for fn_name in (
        "eliminar_cuentas_por_grupo_bd",
        "eliminar_cuentas_por_pagar_grupo_bd",
        "eliminar_cuenta_por_pagar_bd",
    ):
        fn_del = getattr(db, fn_name, None)
        if not callable(fn_del):
            continue
        try:
            if fn_name == "eliminar_cuenta_por_pagar_bd":
                for cod in ordenes_borradas:
                    fn_del(cod)
            else:
                fn_del(anio_d, op_d, _norm_sem(sem_d) or "0")
            break
        except Exception:
            pass

    st.session_state.pop("cxp_rows_cache", None)
    st.session_state["_cxp_force_reload"] = True
    st.session_state["_cxp_editor_nonce"] = st.session_state.get("_cxp_editor_nonce", 0) + 1


def _construir_cxp_consolidado() -> list[dict]:
    cuentas_yape_map = st.session_state.get("cxp_cuentas_yape_map") or {}
    pagos_man_map = st.session_state.get("cxp_pagos_manuales_map") or {}
    credito_prov_map = st.session_state.get("cxp_credito_prov_map") or {}

    pres_map = st.session_state.get("presupuestos_guardados_bd") or {}
    grupos: dict[str, dict] = {}

    if isinstance(pres_map, dict):
        for k, filas in pres_map.items():
            if k == "ACTIVO" or not isinstance(filas, list):
                continue
            for f in filas:
                prov = _limpiar_prov(f.get("PROVEEDOR"))
                if not prov:
                    continue
                ord_c = _obtener_orden(f)
                anio_c = _limpiar_txt_ui(f.get("AÑO"), str(date.today().year))
                op_c = _limpiar_txt_ui(f.get("OP"), "ACP").upper()
                sem_c = _norm_sem(f.get("SEM")) or "0"
                clave = ord_c if ord_c else f"{anio_c}|{op_c}|{sem_c}|{prov}"
                g = grupos.setdefault(clave, {
                    "KEY": clave,
                    "ORDEN": ord_c,
                    "AÑO": anio_c,
                    "OP": op_c,
                    "SEM": sem_c,
                    "PROVEEDOR": prov,
                    "FECHA_PEDIDO": _limpiar_txt_ui(f.get("FECHA_PEDIDO"), str(date.today())),
                    "FECHA_PAGO": "",
                    "MONTO_DEUDA": 0.0,
                    "PAGADO_PRES": 0.0,
                    "ITEMS_TOTAL": 0,
                    "ITEMS_CANC": 0,
                    "METODOS": set(),
                    "FACTURAS": set(),
                })
                tot_i = _parsear_monto_seguro(f.get("TOTAL"), 0.0)
                g["MONTO_DEUDA"] = round(g["MONTO_DEUDA"] + tot_i, 2)
                g["ITEMS_TOTAL"] += 1
                if _parse_cancelado(f.get("ESTADO PAGO"), fallback=bool(f.get("CANCELADO", False))):
                    g["ITEMS_CANC"] += 1
                    g["PAGADO_PRES"] = round(g["PAGADO_PRES"] + tot_i, 2)
                met = _limpiar_txt_ui(f.get("MÉTODO PAGO"), "")
                if met:
                    for p_m in re.split(r"[,;]+", met):
                        if p_m.strip():
                            g["METODOS"].add(p_m.strip())
                fac = _limpiar_txt_ui(f.get("NÚMERO DE FACTURA"), "")
                if fac:
                    for p_f in re.split(r"[,;]+", fac):
                        if p_f.strip():
                            g["FACTURAS"].add(p_f.strip().upper())

    por_prov: dict[str, list[dict]] = {}
    for g in grupos.values():
        por_prov.setdefault(g["PROVEEDOR"], []).append(g)

    filas_finales = []
    for prov, items in sorted(por_prov.items()):
        items.sort(key=lambda x: (str(x.get("FECHA_PEDIDO") or ""), str(x.get("ORDEN") or "")))
        excedente = _parsear_monto_seguro(credito_prov_map.get(prov), 0.0)
        filas_prov = []
        for it in items:
            meta_p = pagos_man_map.get(it["KEY"]) or {}
            deuda = _parsear_monto_seguro(it.get("MONTO_DEUDA"), 0.0)
            forzado_canc = meta_p.get("estado_forzado") == "Cancelado"
            forzado_pend = meta_p.get("estado_forzado") == "Pendiente"

            if "monto_pagado" in meta_p:
                pagado_base = _parsear_monto_seguro(meta_p["monto_pagado"], 0.0)
                pagado_total_disp = pagado_base
            elif forzado_canc:
                pagado_base = deuda
                pagado_total_disp = round(pagado_base + excedente, 2)
            else:
                pagado_base = _parsear_monto_seguro(it.get("PAGADO_PRES"), 0.0)
                pagado_total_disp = round(pagado_base + excedente, 2)

            if forzado_canc:
                pagado_aplicado = pagado_base if "monto_pagado" in meta_p else deuda
                saldo_rest = round(max(0.0, deuda - pagado_aplicado), 2)
                saldo_favor_fila = round(max(0.0, pagado_aplicado - deuda), 2) if "monto_pagado" in meta_p else 0.0
                if "monto_pagado" not in meta_p:
                    excedente = round(max(0.0, pagado_total_disp - deuda), 2)
                estado_final = "Cancelado"
            elif forzado_pend:
                pagado_aplicado = round(min(deuda, pagado_base), 2)
                saldo_rest = round(max(0.0, deuda - pagado_aplicado), 2)
                saldo_favor_fila = 0.0
                estado_final = "Pendiente"
            elif pagado_total_disp >= deuda and deuda > 0:
                pagado_aplicado = deuda
                saldo_rest = 0.0
                saldo_favor_fila = 0.0
                excedente = round(pagado_total_disp - deuda, 2)
                estado_final = "Cancelado"
            elif deuda == 0 and it.get("ITEMS_TOTAL", 0) > 0 and it.get("ITEMS_CANC", 0) == it.get("ITEMS_TOTAL", 0):
                pagado_aplicado = 0.0
                saldo_rest = 0.0
                saldo_favor_fila = 0.0
                estado_final = "Cancelado"
            else:
                pagado_aplicado = round(min(deuda, pagado_total_disp), 2)
                saldo_rest = round(max(0.0, deuda - pagado_aplicado), 2)
                saldo_favor_fila = 0.0
                excedente = 0.0
                estado_final = "Pendiente"

            fecha_pago = _limpiar_txt_ui(meta_p.get("fecha_pago") or it.get("FECHA_PAGO"), "")
            if estado_final == "Cancelado" and not fecha_pago:
                fecha_pago = str(date.today())
            elif estado_final == "Pendiente":
                fecha_pago = ""

            filas_prov.append({
                "KEY": it["KEY"],
                "ORDEN": it["ORDEN"],
                "PROVEEDOR": prov,
                "FECHA_PEDIDO": it["FECHA_PEDIDO"],
                "FECHA_PAGO": fecha_pago,
                "SEM": it["SEM"],
                "OP": it["OP"],
                "MONTO_DEUDA": deuda,
                "MONTO_PAGADO": pagado_aplicado,
                "SALDO_RESTANTE": saldo_rest,
                "SALDO_A_FAVOR": saldo_favor_fila,
                "ESTADO": estado_final,
                "METODO_PAGO": ", ".join(sorted(it["METODOS"])),
                "FACTURA": ", ".join(sorted(it["FACTURAS"])),
                "CUENTA_YAPE": _limpiar_txt_ui(cuentas_yape_map.get(prov), ""),
                "ITEMS_TOTAL": it["ITEMS_TOTAL"],
                "ITEMS_CANC": it["ITEMS_CANC"],
            })

        if excedente > 0 and filas_prov:
            filas_prov[-1]["SALDO_A_FAVOR"] = round(float(filas_prov[-1]["SALDO_A_FAVOR"]) + excedente, 2)
        filas_finales.extend(filas_prov)

    return filas_finales


def _propagar_estado_cxp_a_presupuestos(orden_key: str, proveedor: str, estado_nuevo: str, fecha_pago: str):
    canc = estado_nuevo.strip().lower() == "cancelado"
    est_str = "🟢 Cancelado" if canc else "🔴 Pendiente"
    cambio_activo = False
    cambio_guardado = False
    for k, filas in (st.session_state.get("presupuestos_guardados_bd") or {}).items():
        if not isinstance(filas, list):
            continue
        for f in filas:
            ord_f = _obtener_orden(f)
            prov_f = _limpiar_prov(f.get("PROVEEDOR"))
            clave_f = ord_f if ord_f else f"{f.get('AÑO')}|{f.get('OP')}|{_norm_sem(f.get('SEM')) or '0'}|{prov_f}"
            if clave_f == orden_key and prov_f == proveedor:
                f["CANCELADO"] = canc
                f["ESTADO PAGO"] = est_str
                if k == "ACTIVO":
                    cambio_activo = True
                else:
                    cambio_guardado = True
    if cambio_activo:
        _guardar_borrador_activo_disco(st.session_state.presupuestos_guardados_bd.get("ACTIVO") or [])
        st.session_state["_pres_grid_nonce"] += 1
    if cambio_guardado:
        _guardar_presupuestos_guardados_disco()

    fn_upd = getattr(db, "actualizar_estado_cuenta_bd", None)
    if callable(fn_upd) and orden_key.startswith("ORD-"):
        try:
            fn_upd(orden_key, "CANCELADO" if canc else "PENDIENTE", fecha_pago if canc else "")
        except Exception:
            pass


def _render_tabla_cxp_visual(filas: list[dict], metodos_opts: list[str], nonce: int):
    filas_json = json.dumps(filas, ensure_ascii=False)
    metodos_json = json.dumps([""] + list(metodos_opts or []), ensure_ascii=False)
    alto_px = min(560, max(210, 56 + len(filas) * 38))

    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8" />
    <style>
      body {{ margin: 0; font-family: "Segoe UI", Arial, sans-serif; background: #fff; user-select: none; }}
      .wrap {{ width: 100%; overflow-x: auto; border: 1px solid #d0d7de; border-radius: 4px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
      thead th {{
        background: #1B6B3A; color: #fff; font-weight: 600; padding: 7px 6px;
        border: 1px solid #14532d; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 2;
      }}
      tbody td {{ border: 1px solid #d8dee4; padding: 4px 5px; background: #fff; white-space: nowrap; }}
      tbody tr:nth-child(even) td {{ background: #f8fafc; }}
      tbody tr.row-selected td {{ background: #dcfce7 !important; }}
      tbody tr.row-selected .num-col {{ background: #1B6B3A !important; color: #fff !important; }}
      .num-col {{ text-align: center; color: #475569; font-weight: 600; background: #f1f5f9 !important; width: 34px; cursor: pointer; }}
      .chk-col {{ text-align: center; width: 32px; }}
      .ro-txt {{ display: inline-block; padding: 3px 6px; color: #0f172a; font-size: 11.5px; }}
      .saldo-cell {{ background: #e8f8ee !important; border-color: #86efac !important; font-weight: 700; color: #14532d; text-align: right; }}
      input[type="text"], input[type="number"], select {{
        width: 100%; box-sizing: border-box; border: 1px solid #cbd5e1; border-radius: 3px;
        padding: 3px 5px; font-size: 11.5px; background: #fff; color: #0f172a;
      }}
      input[type="number"] {{ text-align: right; }}
      input:focus, select:focus {{ outline: none; border-color: #1B6B3A; }}
    </style>
    </head>
    <body>
      <div class="wrap">
        <table id="cxpTbl">
          <thead>
            <tr>
              <th><input type="checkbox" id="chkAll" /></th>
              <th>#</th>
              <th>ORDEN</th>
              <th>PROVEEDOR</th>
              <th>FECHA PEDIDO</th>
              <th>FECHA PAGO</th>
              <th>SEM</th>
              <th>OP</th>
              <th>MONTO DEUDA</th>
              <th>MONTO PAGADO</th>
              <th>SALDO RESTANTE</th>
              <th>SALDO A FAVOR</th>
              <th>ESTADO</th>
              <th>MÉTODO PAGO</th>
              <th>FACTURA</th>
              <th>CUENTA / YAPE</th>
            </tr>
          </thead>
          <tbody id="cxpBody"></tbody>
        </table>
      </div>
      <script>
        (function() {{
          const ROWS = {filas_json};
          const METODOS = {metodos_json};
          const tbody = document.getElementById("cxpBody");
          const chkAll = document.getElementById("chkAll");
          let lastIdx = null;
          let isDragging = false;
          let dragVal = true;

          function parseNum(v) {{
            if (typeof v === "number") return Number.isFinite(v) ? v : 0;
            let s = String(v ?? "").replace(/S\\//gi, "").replace(/\\s+/g, "").trim();
            if (!s) return 0;
            if (s.includes(",") && s.includes(".")) {{
              if (s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\\./g, "").replace(",", ".");
              else s = s.replace(/,/g, "");
            }} else if (s.includes(",")) {{
              s = s.replace(",", ".");
            }}
            const n = Number(s);
            return Number.isFinite(n) ? n : 0;
          }}

          function fmt(n) {{
            return Number(n || 0).toLocaleString("es-PE", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
          }}

          function refreshRowStyles() {{
            tbody.querySelectorAll("tr").forEach(tr => {{
              const c = tr.querySelector(".row-chk");
              tr.classList.toggle("row-selected", !!(c && c.checked));
            }});
          }}

          function recalcRow(tr, r, syncEstado = true) {{
            const deuda = parseNum(r.MONTO_DEUDA);
            const inpPag = tr.querySelector(".inp-pag");
            const selEst = tr.querySelector(".sel-est");
            const inpFp = tr.querySelector(".inp-fp");
            const saldoCell = tr.querySelector(".saldo-cell");
            const favorCell = tr.querySelector(".favor-cell");

            const rawVal = String(inpPag.value ?? "").trim();
            let pag = rawVal === "" ? parseNum(r.MONTO_PAGADO) : parseNum(rawVal);
            if (pag < 0) pag = 0;

            const saldoRest = Math.max(0, Number((deuda - pag).toFixed(2)));
            const saldoFavor = Math.max(0, Number((pag - deuda).toFixed(2)));

            if (saldoCell) saldoCell.textContent = fmt(saldoRest);
            if (favorCell) favorCell.innerHTML = `<span class="ro-txt">${{fmt(saldoFavor)}}</span>`;

            if (syncEstado && rawVal !== "") {{
              if (deuda > 0 && pag >= deuda) {{
                selEst.value = "Cancelado";
                if (!inpFp.value.trim()) inpFp.value = new Date().toISOString().slice(0, 10);
              }} else if (pag < deuda) {{
                selEst.value = "Pendiente";
                inpFp.value = "";
              }}
            }}
            return {{ pag, saldoRest, saldoFavor }};
          }}

          function syncParent() {{
            refreshRowStyles();
            const out = [];
            const trs = tbody.querySelectorAll("tr");
            trs.forEach((tr, i) => {{
              const r = ROWS[i] || {{}};
              const calc = recalcRow(tr, r, false);
              out.push({{
                KEY: r.KEY || "",
                ORDEN: r.ORDEN || "",
                PROVEEDOR: r.PROVEEDOR || "",
                SEL: tr.querySelector(".row-chk").checked,
                DIRTY: tr.dataset.dirty === "1",
                FECHA_PEDIDO: r.FECHA_PEDIDO || "",
                FECHA_PAGO: tr.querySelector(".inp-fp").value.trim(),
                SEM: r.SEM || "",
                OP: r.OP || "",
                MONTO_DEUDA: parseNum(r.MONTO_DEUDA),
                MONTO_PAGADO: calc.pag,
                SALDO_RESTANTE: calc.saldoRest,
                SALDO_A_FAVOR: calc.saldoFavor,
                ESTADO: tr.querySelector(".sel-est").value,
                METODO_PAGO: tr.querySelector(".inp-met").value.trim(),
                FACTURA: tr.querySelector(".inp-fac").value.trim(),
                CUENTA_YAPE: tr.querySelector(".inp-cta").value.trim()
              }});
            }});
            const payload = JSON.stringify(out);
            try {{
              window.parent.__FOSSO_CXP_LAST_SYNC__ = payload;
              const doc = window.parent.document;
              const ta = Array.from(doc.querySelectorAll("textarea")).find(el => el.getAttribute("aria-label") === "__CXP_GRID_SYNC__");
              if (ta) {{
                const nativeSetter = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, "value").set;
                nativeSetter.call(ta, payload);
                ta.dispatchEvent(new Event("input", {{ bubbles: true }}));
                ta.dispatchEvent(new Event("change", {{ bubbles: true }}));
              }}
            }} catch (e) {{}}
          }}

          ROWS.forEach((r, idx) => {{
            const tr = document.createElement("tr");
            tr.dataset.dirty = "0";
            const estOpts = ["Pendiente", "Cancelado"].map(o => `<option value="${{o}}" ${{r.ESTADO === o ? "selected" : ""}}>${{o}}</option>`).join("");
            tr.innerHTML = `
              <td class="chk-col"><input type="checkbox" class="row-chk" data-idx="${{idx}}" /></td>
              <td class="num-col" data-idx="${{idx}}">${{idx + 1}}</td>
              <td><span class="ro-txt">${{r.ORDEN || ""}}</span></td>
              <td><span class="ro-txt">${{r.PROVEEDOR || ""}}</span></td>
              <td><span class="ro-txt">${{r.FECHA_PEDIDO || ""}}</span></td>
              <td><input type="text" class="inp-fp" value="${{r.FECHA_PAGO || ""}}" placeholder="YYYY-MM-DD" /></td>
              <td><span class="ro-txt">${{r.SEM || ""}}</span></td>
              <td><span class="ro-txt">${{r.OP || ""}}</span></td>
              <td style="text-align:right;"><span class="ro-txt">${{fmt(r.MONTO_DEUDA)}}</span></td>
              <td><input type="number" step="0.01" class="inp-pag" value="${{parseNum(r.MONTO_PAGADO).toFixed(2)}}" /></td>
              <td class="saldo-cell">${{fmt(r.SALDO_RESTANTE)}}</td>
              <td class="favor-cell" style="text-align:right;"><span class="ro-txt">${{fmt(r.SALDO_A_FAVOR)}}</span></td>
              <td><select class="sel-est">${{estOpts}}</select></td>
              <td><input type="text" class="inp-met" list="dlMet_{nonce}" value="${{r.METODO_PAGO || ""}}" /></td>
              <td><input type="text" class="inp-fac" value="${{r.FACTURA || ""}}" /></td>
              <td><input type="text" class="inp-cta" value="${{r.CUENTA_YAPE || ""}}" /></td>
            `;
            tbody.appendChild(tr);
          }});

          const dl = document.createElement("datalist");
          dl.id = "dlMet_{nonce}";
          METODOS.forEach(m => {{
            if (!m) return;
            const opt = document.createElement("option");
            opt.value = m;
            dl.appendChild(opt);
          }});
          document.body.appendChild(dl);

          chkAll.addEventListener("change", () => {{
            tbody.querySelectorAll(".row-chk").forEach(c => c.checked = chkAll.checked);
            syncParent();
          }});

          tbody.addEventListener("mousedown", (ev) => {{
            const chk = ev.target.closest(".row-chk");
            const numCell = ev.target.closest(".num-col");
            if (!chk && !numCell) return;
            const idx = Number((chk || numCell).dataset.idx);
            const targetChk = tbody.querySelector(`.row-chk[data-idx="${{idx}}"]`);
            if (ev.shiftKey && lastIdx !== null) {{
              const start = Math.min(lastIdx, idx), end = Math.max(lastIdx, idx);
              const val = targetChk ? !targetChk.checked : true;
              for (let i = start; i <= end; i++) {{
                const c = tbody.querySelector(`.row-chk[data-idx="${{i}}"]`);
                if (c) c.checked = val;
              }}
              ev.preventDefault();
              syncParent();
              return;
            }}
            if (numCell && targetChk) {{
              targetChk.checked = !targetChk.checked;
              ev.preventDefault();
            }}
            lastIdx = idx;
            isDragging = true;
            dragVal = targetChk ? targetChk.checked : true;
            syncParent();
          }});

          tbody.addEventListener("mouseover", (ev) => {{
            if (!isDragging) return;
            const tr = ev.target.closest("tr");
            if (!tr) return;
            const chk = tr.querySelector(".row-chk");
            if (chk) {{ chk.checked = dragVal; syncParent(); }}
          }});

          window.addEventListener("mouseup", () => {{ isDragging = false; }});

          tbody.addEventListener("input", (ev) => {{
            const tr = ev.target.closest("tr");
            if (!tr) return;
            tr.dataset.dirty = "1";
            if (ev.target.classList.contains("inp-pag")) {{
              const idx = Number(tr.querySelector(".row-chk")?.dataset.idx ?? -1);
              if (idx >= 0) recalcRow(tr, ROWS[idx] || {{}}, true);
            }}
            syncParent();
          }});

          tbody.addEventListener("change", (ev) => {{
            const tr = ev.target.closest("tr");
            if (!tr) return;
            tr.dataset.dirty = "1";
            const idx = Number(tr.querySelector(".row-chk")?.dataset.idx ?? -1);
            const r = idx >= 0 ? (ROWS[idx] || {{}}) : {{}};
            if (ev.target.classList.contains("sel-est")) {{
              const inpPag = tr.querySelector(".inp-pag");
              const inpFp = tr.querySelector(".inp-fp");
              const deuda = parseNum(r.MONTO_DEUDA);
              if (ev.target.value === "Cancelado") {{
                if (parseNum(inpPag.value) < deuda) inpPag.value = deuda.toFixed(2);
                if (!inpFp.value.trim()) inpFp.value = new Date().toISOString().slice(0, 10);
              }} else {{
                if (parseNum(inpPag.value) >= deuda && deuda > 0) inpPag.value = "0.00";
                inpFp.value = "";
              }}
            }} else if (ev.target.classList.contains("inp-pag")) {{
              if (String(ev.target.value ?? "").trim() === "") ev.target.value = "0.00";
              recalcRow(tr, r, true);
            }}
            syncParent();
          }});

          tbody.addEventListener("blur", (ev) => {{
            if (ev.target.matches("input, select")) {{
              const tr = ev.target.closest("tr");
              if (tr && ev.target.classList.contains("inp-pag")) {{
                const idx = Number(tr.querySelector(".row-chk")?.dataset.idx ?? -1);
                if (idx >= 0) {{
                  if (String(ev.target.value ?? "").trim() === "") ev.target.value = "0.00";
                  recalcRow(tr, ROWS[idx] || {{}}, true);
                }}
              }}
              syncParent();
            }}
          }}, true);

          try {{
            window.parent.document.addEventListener("mousedown", () => {{
              syncParent();
            }}, true);
          }} catch (e) {{}}

          syncParent();
        }})();
      </script>
    </body>
    </html>
    """
    components.html(html, height=alto_px, scrolling=False)


def _render_tabla_cerrados_visual(filas: list[dict]):
    alto_px = min(560, max(210, 56 + len(filas) * 34))

    def _esc(val) -> str:
        txt = _limpiar_txt_ui(val, "")
        return (
            txt.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )

    def _fmt_num(val) -> str:
        n = _parsear_monto_seguro(val, 0.0)
        return f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    rows_html = []
    for idx, f in enumerate(filas, start=1):
        rub = _limpiar_txt_ui(f.get("RUBRO"), "Insumos menores")
        cant = _parsear_monto_seguro(f.get("CANTIDAD"), 0.0)
        prec = _parsear_monto_seguro(f.get("PRECIO"), 0.0)
        desc = _parsear_monto_seguro(f.get("DESCUENTO"), 0.0)
        tot = _parsear_monto_seguro(f.get("TOTAL"), round(max(0.0, (cant * prec) - desc), 2))
        sin_igv = _parsear_monto_seguro(f.get("COSTO SIN IGV"), _calc_sin_igv(tot, rub))
        canc = _parse_cancelado(
            f.get("ESTADO PAGO") or ("Cancelado" if f.get("CANCELADO") else "Pendiente"),
            fallback=bool(f.get("CANCELADO", False)),
        )
        est_badge = (
            "<span style='color:#14532d;background:#dcfce7;border:1px solid #86efac;"
            "padding:2px 8px;border-radius:10px;font-weight:600;font-size:11px;'>Cancelado</span>"
            if canc
            else "<span style='color:#991b1b;background:#fee2e2;border:1px solid #fca5a5;"
            "padding:2px 8px;border-radius:10px;font-weight:600;font-size:11px;'>Pendiente</span>"
        )
        rows_html.append(
            f"<tr>"
            f"<td class='num-col'>{idx}</td>"
            f"<td>{_esc(_obtener_orden(f))}</td>"
            f"<td class='ctr'>{_esc(f.get('AÑO'))}</td>"
            f"<td class='ctr'>{_esc(f.get('OP'))}</td>"
            f"<td class='ctr'>{_esc(_norm_sem(f.get('SEM')) or f.get('SEM'))}</td>"
            f"<td class='ctr'>{_esc(f.get('FECHA_PEDIDO'))}</td>"
            f"<td>{_esc(_limpiar_prov(f.get('PROVEEDOR')))}</td>"
            f"<td>{_esc(rub)}</td>"
            f"<td>{_esc(_obtener_insumo(f))}</td>"
            f"<td class='ctr'>{_esc(_obtener_um(f))}</td>"
            f"<td class='num'>{_fmt_num(cant)}</td>"
            f"<td class='num'>{_fmt_num(prec)}</td>"
            f"<td class='num'>{_fmt_num(desc)}</td>"
            f"<td class='tot-cell'>{_fmt_num(tot)}</td>"
            f"<td class='num'>{_fmt_num(sin_igv)}</td>"
            f"<td>{_esc(f.get('NÚMERO DE FACTURA'))}</td>"
            f"<td class='ctr'>{est_badge}</td>"
            f"<td>{_esc(f.get('MÉTODO PAGO'))}</td>"
            f"<td>{_esc(f.get('OBSERVACIONES'))}</td>"
            f"</tr>"
        )

    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8" />
    <style>
      body {{ margin: 0; font-family: "Segoe UI", Arial, sans-serif; background: #fff; }}
      .wrap {{ width: 100%; overflow-x: auto; border: 1px solid #d0d7de; border-radius: 4px; }}
      table {{ width: 100%; border-collapse: collapse; font-size: 12px; }}
      thead th {{
        background: #1B6B3A; color: #fff; font-weight: 600; padding: 7px 6px;
        border: 1px solid #14532d; text-align: center; white-space: nowrap; position: sticky; top: 0; z-index: 2;
      }}
      tbody td {{
        border: 1px solid #d8dee4; padding: 5px 6px; background: #fff; white-space: nowrap; color: #0f172a;
      }}
      tbody tr:nth-child(even) td {{ background: #f8fafc; }}
      .num-col {{ text-align: center; color: #475569; font-weight: 600; background: #f1f5f9 !important; width: 32px; }}
      .ctr {{ text-align: center; }}
      .num {{ text-align: right; }}
      .tot-cell {{
        background: #e8f8ee !important; border-color: #86efac !important;
        font-weight: 700; color: #14532d; text-align: right;
      }}
    </style>
    </head>
    <body>
      <div class="wrap">
        <table>
          <thead>
            <tr>
              <th>#</th>
              <th>ORDEN</th>
              <th>AÑO</th>
              <th>OP</th>
              <th>SEM</th>
              <th>FECHA PEDIDO</th>
              <th>PROVEEDOR</th>
              <th>RUBRO</th>
              <th>INSUMO</th>
              <th>UM</th>
              <th>CANTIDAD</th>
              <th>PRECIO</th>
              <th>DESCUENTO</th>
              <th>TOTAL</th>
              <th>COSTO SIN IGV</th>
              <th>N° FACTURA</th>
              <th>ESTADO PAGO</th>
              <th>MÉTODO PAGO</th>
              <th>OBSERVACIONES</th>
            </tr>
          </thead>
          <tbody>
            {''.join(rows_html)}
          </tbody>
        </table>
      </div>
    </body>
    </html>
    """
    components.html(html, height=alto_px, scrolling=False)


_restaurar_sesion_query_params()

if not st.session_state.presupuestos_guardados_bd.get("ACTIVO"):
    draft_boot = _cargar_borrador_activo_disco()
    if draft_boot:
        st.session_state.presupuestos_guardados_bd["ACTIVO"] = draft_boot

if not st.session_state.entro_erp:
    login_ui.render_auth_screen(LOGO_PATH, auth, db)
    if st.session_state.get("entro_erp") and st.session_state.get("usuario_autenticado"):
        _persistir_sesion_query_params(st.session_state.get("usuario_autenticado"))
        st.rerun()
    st.stop()

_persistir_sesion_query_params(st.session_state.get("usuario_autenticado"))

if st.session_state.get("pendiente_modulo"):
    destino = st.session_state.pendiente_modulo
    st.session_state.modulo_activo = destino
    st.session_state.nav_modulo_radio = destino
    st.session_state.pendiente_modulo = None

with st.sidebar:
    if LOGO_PATH:
        st.image(LOGO_PATH, use_container_width=True)
    usr_actual = st.session_state.get("usuario_autenticado") or {}
    if usr_actual:
        st.caption(f"Usuario: **{usr_actual.get('nombre_saludo', '')}** (DNI {usr_actual.get('dni', '')})")
        if st.button("Cerrar sesión", use_container_width=True):
            st.session_state.entro_erp = False
            st.session_state.auth_vista = "login"
            st.session_state.usuario_autenticado = None
            _persistir_sesion_query_params(None)
            st.rerun()
    st.markdown("### FOSSO ERP")
    st.radio(
        "Módulos",
        MODULOS,
        index=MODULOS.index(st.session_state.modulo_activo),
        key="nav_modulo_radio",
        on_change=lambda: setattr(st.session_state, "modulo_activo", st.session_state.nav_modulo_radio),
    )
    st.divider()
    with st.expander("Agregar proveedor"):
        nuevo_prov = st.text_input("Nombre proveedor", key="txt_nuevo_prov_global")
        if st.button("Guardar proveedor", use_container_width=True):
            limpio = _limpiar_prov(nuevo_prov)
            if limpio and limpio not in st.session_state.proveedores_extra:
                st.session_state.proveedores_extra.append(limpio)
                st.toast(f"Proveedor {limpio} agregado.", icon="🟢")
    with st.expander("Agregar rubro"):
        nuevo_rub = st.text_input("Nombre rubro", key="txt_nuevo_rub_global")
        if st.button("Guardar rubro", use_container_width=True):
            limpio = _limpiar_txt_ui(nuevo_rub, "")
            if limpio and limpio not in st.session_state.rubros_extra:
                st.session_state.rubros_extra.append(limpio)
                st.toast(f"Rubro {limpio} agregado.", icon="🟢")
    with st.expander("Agregar Operacion"):
        nueva_op = st.text_input("Nombre operación (OP)", key="txt_nueva_op_global")
        if st.button("Guardar operación", use_container_width=True):
            limpio = _limpiar_txt_ui(nueva_op, "").upper()
            if limpio and limpio not in st.session_state.operaciones_extra:
                st.session_state.operaciones_extra.append(limpio)
                st.toast(f"Operación {limpio} agregado.", icon="🟢")
    if st.button("🔄 Refrescar datos BD", use_container_width=True):
        _limpiar_cache_bd()
        st.rerun()

modulo = st.session_state.modulo_activo
proveedores_opts = _lista_proveedores()
rubros_opts = _lista_rubros()
operaciones_opts = _lista_operaciones()
metodos_opts = _metodos_pago()

st.markdown(
    f"<div style='background:#1B6B3A;color:#fff;padding:10px 16px;border-radius:6px;border-bottom:3px solid #F27D16;margin-bottom:10px;'>"
    f"<strong>FOSSO ERP</strong> | <span>{modulo.upper()}</span></div>",
    unsafe_allow_html=True,
)

# 1. ORDEN DE PEDIDO
if modulo == "Orden de pedido":
    c1, c2, c3, c4 = st.columns(4)
    anio_ord = c1.selectbox("Año", ["2026", "2027", "2028"], index=1, key="ord_anio")
    op_ord = c2.selectbox("OP / Operación", operaciones_opts, key="ord_op")
    sem_ord = _norm_sem(c3.text_input("SEM (solo N°)", value="1", key="ord_sem")) or "0"
    fecha_ord = c4.date_input("Fecha pedido", value=date.today(), key="ord_fecha")

    st.subheader("CREAR ORDEN DE PEDIDO")
    txt_pega = st.text_area("insertar datos", height=110, placeholder="Arroz superior\tbolsa\t10\nCamote morado\tkg\t120", key="txt_pega_ord")
    if st.button("Subir", type="primary"):
        nuevas = _parsear_copia_pega_orden(txt_pega)
        st.session_state.borrador_orden_items = _normalizar_filas_borrador(st.session_state.borrador_orden_items) + nuevas
        st.session_state["_ord_editor_nonce"] += 1
        st.rerun()

    st.subheader("AGREGAR ÍTEM MANUALMENTE")
    m1, m2, m3, m4 = st.columns([3, 1.2, 1.2, 1.2], vertical_alignment="bottom")
    ins_m = m1.text_input("INSUMO", key="ord_ins_m")
    und_m = m2.text_input("UNIDAD", value="kg", key="ord_und_m")
    cnt_m = m3.number_input("CANTIDAD", min_value=0.0, value=1.0, step=0.5, key="ord_cnt_m")
    with m4:
        if st.button("AÑADIR", use_container_width=True) and ins_m.strip():
            base_actual = _normalizar_filas_borrador(st.session_state.borrador_orden_items)
            base_actual.append({"INSUMO": ins_m.strip().upper(), "UNIDAD": (und_m.strip() or "und").upper(), "CANTIDAD": float(cnt_m), "PROVEEDOR": ""})
            st.session_state.borrador_orden_items = base_actual
            st.session_state["_ord_editor_nonce"] += 1
            st.rerun()

    @st.fragment
    def _render_bloque_orden():
        editor_key = f"editor_orden_secuencial_{st.session_state['_ord_editor_nonce']}"
        base_rows = _normalizar_filas_borrador(st.session_state.borrador_orden_items)
        df_ord_base = pd.DataFrame([{"SEL": False, **r} for r in base_rows], columns=["SEL", "INSUMO", "UNIDAD", "CANTIDAD", "PROVEEDOR"])
        df_ord_actual = st.data_editor(
            df_ord_base, num_rows="dynamic", use_container_width=True, hide_index=True, height=460,
            column_config={
                "SEL": st.column_config.CheckboxColumn("Sel.", default=False, width="small"),
                "INSUMO": st.column_config.TextColumn("INSUMO", width="large"),
                "UNIDAD": st.column_config.TextColumn("UNIDAD", width="small"),
                "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", step=0.5, width="small"),
                "PROVEEDOR": st.column_config.SelectboxColumn("PROVEEDOR", options=[""] + proveedores_opts, width="medium"),
            },
            key=editor_key,
        )
        filas_edit, sel_indices = _fusionar_estado_editor_orden(base_rows, df_ord_actual, editor_key)
        st.subheader("PROVEEDORES")
        p1, p2, p3 = st.columns([1.8, 2.2, 1.4], vertical_alignment="bottom")
        if p1.button("Asignar proveedor automáticamente", use_container_width=True, key="btn_auto_prov_ord"):
            hist = _mapa_historico_proveedores_insumo(op_preferida=str(op_ord))
            for fila in filas_edit:
                if fila.get("INSUMO") in hist:
                    fila["PROVEEDOR"] = hist[fila["INSUMO"]]
            st.session_state.borrador_orden_items = filas_edit
            st.session_state["_ord_editor_nonce"] += 1
            st.rerun(scope="fragment")
        prov_sel = p2.selectbox("Aplicar a (proveedor)", [""] + proveedores_opts, key="sel_prov_manual_ord")
        solo_vacios = p3.checkbox("Solo espacios en blanco", value=True, key="chk_solo_vacios_ord")
        ap_col1, ap_col2 = st.columns([1.8, 3.6], vertical_alignment="center")
        if ap_col1.button(f"Aplicar a selección ({len(sel_indices)})", type="primary", disabled=(not prov_sel or not sel_indices), key="btn_aplicar_sel_prov_ord", use_container_width=True):
            prov_limpio = _limpiar_prov(prov_sel)
            for idx in sel_indices:
                if 0 <= idx < len(filas_edit) and (not solo_vacios or not _limpiar_prov(filas_edit[idx].get("PROVEEDOR"))):
                    filas_edit[idx]["PROVEEDOR"] = prov_limpio
            st.session_state.borrador_orden_items = filas_edit
            st.session_state["_ord_editor_nonce"] += 1
            st.rerun(scope="fragment")
        ap_col2.caption(f"Seleccionados: **{len(sel_indices)}** fila(s).")

        filas_validas = [r for r in filas_edit if r.get("INSUMO")]
        b_col1, b_col2 = st.columns([1.4, 3.6], vertical_alignment="center")
        if b_col1.button("LIMPIAR BORRADOR", use_container_width=True):
            st.session_state.borrador_orden_items = []
            st.session_state["_ord_editor_nonce"] += 1
            st.rerun(scope="fragment")
        if b_col2.button("SIGUIENTE → ENVIAR A PRESUPUESTOS", type="primary", use_container_width=True, disabled=(not filas_validas)):
            filas_pres = [
                {
                    "AÑO": anio_ord, "OP": op_ord, "SEM": sem_ord, "FECHA_PEDIDO": str(fecha_ord), "ORDEN": "",
                    "PROVEEDOR": _limpiar_prov(r.get("PROVEEDOR")), "RUBRO": _clasificar_rubro_inteligente(r["INSUMO"], _limpiar_prov(r.get("PROVEEDOR")), rubros_opts),
                    "INSUMO": r["INSUMO"], "UNIDAD": r["UNIDAD"], "CANTIDAD": float(r["CANTIDAD"]),
                    "PRECIO": 0.0, "DESCUENTO": 0.0, "TOTAL": 0.0, "TOTAL_MANUAL": False, "COSTO SIN IGV": 0.0,
                    "NÚMERO DE FACTURA": "", "CANCELADO": False, "ESTADO PAGO": "🔴 Pendiente", "MÉTODO PAGO": "", "OBSERVACIONES": "",
                }
                for r in filas_validas
            ]
            filas_sinc = _sincronizar_ordenes_y_cuentas(filas_pres, anio_def=anio_ord)
            st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
            _guardar_borrador_activo_disco(filas_sinc)
            st.session_state["_pres_fecha_ref"] = str(fecha_ord)
            st.session_state["_pres_grid_nonce"] += 1
            st.session_state["_adj_bd_checked_sig"] = ""
            st.session_state.borrador_orden_items = []
            st.session_state["_ord_editor_nonce"] += 1
            st.session_state.modulo_activo = "Presupuestos"
            st.session_state.pendiente_modulo = "Presupuestos"
            st.rerun()

        d_col1, d_col2 = st.columns(2)
        d_col1.download_button("📥 Descargar Excel (.xlsx)", data=_generar_excel_orden_pedido(filas_validas, op_ord, sem_ord, str(fecha_ord)), file_name=f"Orden_Pedido_{op_ord}_Sem{sem_ord}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, disabled=(not filas_validas))
        pdf_ord_bytes = _generar_pdf_orden_pedido(filas_validas, op_ord, sem_ord, str(fecha_ord))
        if pdf_ord_bytes:
            d_col2.download_button("📄 Descargar PDF (.pdf)", data=pdf_ord_bytes, file_name=f"Orden_Pedido_{op_ord}_Sem{sem_ord}.pdf", mime="application/pdf", use_container_width=True, disabled=(not filas_validas))

    _render_bloque_orden()

# 2. PRESUPUESTOS
elif modulo == "Presupuestos":
    tab_edit, tab_guard = st.tabs(["Editar presupuesto activo", "Presupuestos guardados (OP y SEM)"])

    with tab_edit:
        filas_activas = st.session_state.presupuestos_guardados_bd.get("ACTIVO") or []
        if not filas_activas:
            st.info("No hay presupuesto activo. Crea uno en **Orden de pedido**.")
        else:
            fallback_fecha = st.session_state.get("_pres_fecha_ref", str(date.today()))

            def _num_seguro(val, default=0.0) -> float:
                return _parsear_monto_seguro(val, default)

            def _norm_fila_pres(r: dict) -> dict:
                prov_limpio = _limpiar_prov(r.get("PROVEEDOR"))
                ins = _limpiar_txt_ui(r.get("INSUMO"), "").upper()
                rub_actual = _limpiar_txt_ui(r.get("RUBRO"), "")
                if not rub_actual or rub_actual.lower() == "insumos menores":
                    rub_actual = _clasificar_rubro_inteligente(ins, prov_limpio, rubros_opts)
                cant = round(_num_seguro(r.get("CANTIDAD"), 0.0), 2)
                prec = round(_num_seguro(r.get("PRECIO"), 0.0), 2)
                desc = round(_num_seguro(r.get("DESCUENTO"), 0.0), 2)
                manual_total = bool(r.get("TOTAL_MANUAL", False))
                if manual_total and r.get("TOTAL") not in (None, ""):
                    tot = round(_num_seguro(r.get("TOTAL"), 0.0), 2)
                    if cant > 0:
                        prec = round((tot + desc) / cant, 2)
                else:
                    tot = round((cant * prec) - desc, 2)
                sin_igv = _calc_sin_igv(tot, rub_actual)
                cancelado = _parse_cancelado(r.get("ESTADO PAGO") or r.get("ESTADO") or ("Cancelado" if r.get("CANCELADO") else "Pendiente"), fallback=bool(r.get("CANCELADO", False)))
                return {
                    "ORDEN": _limpiar_txt_ui(r.get("ORDEN"), "").upper(),
                    "AÑO": _limpiar_txt_ui(r.get("AÑO"), "2027"),
                    "OP": _limpiar_txt_ui(r.get("OP"), "ACP").upper(),
                    "SEM": _norm_sem(r.get("SEM")) or "0",
                    "FECHA_PEDIDO": _limpiar_txt_ui(r.get("FECHA_PEDIDO"), fallback_fecha),
                    "PROVEEDOR": prov_limpio,
                    "RUBRO": rub_actual,
                    "INSUMO": ins,
                    "UNIDAD": _limpiar_txt_ui(r.get("UNIDAD"), "und"),
                    "CANTIDAD": cant,
                    "PRECIO": prec,
                    "DESCUENTO": desc,
                    "TOTAL": tot,
                    "TOTAL_MANUAL": manual_total,
                    "COSTO SIN IGV": sin_igv,
                    "NÚMERO DE FACTURA": _limpiar_txt_ui(r.get("NÚMERO DE FACTURA"), "").upper(),
                    "CANCELADO": cancelado,
                    "ESTADO PAGO": "🟢 Cancelado" if cancelado else "🔴 Pendiente",
                    "MÉTODO PAGO": _limpiar_txt_ui(r.get("MÉTODO PAGO"), ""),
                    "OBSERVACIONES": _limpiar_txt_ui(r.get("OBSERVACIONES"), ""),
                }

            filas_norm = [_norm_fila_pres(r) for r in filas_activas]

            ops_act = sorted({str(f.get("OP") or "").strip().upper() for f in filas_norm if str(f.get("OP") or "").strip()})
            sems_act = sorted({_norm_sem(f.get("SEM")) for f in filas_norm if _norm_sem(f.get("SEM")) != ""}, key=lambda x: (int(x) if x.isdigit() else 9999, x))
            anios_act = sorted({str(f.get("AÑO") or "").strip() for f in filas_norm if str(f.get("AÑO") or "").strip()})
            fechas_act = sorted({str(f.get("FECHA_PEDIDO") or "").strip() for f in filas_norm if str(f.get("FECHA_PEDIDO") or "").strip()})

            op_txt = ", ".join(ops_act) if ops_act else "—"
            sem_txt = ", ".join(f"SEM {s}" for s in sems_act) if sems_act else "—"
            anio_txt = ", ".join(anios_act) if anios_act else "—"
            fecha_txt = fechas_act[0] if len(fechas_act) == 1 else (f"{fechas_act[0]} .. {fechas_act[-1]}" if fechas_act else fallback_fecha)

            filas_utiles_ctx = [f for f in filas_norm if str(f.get("INSUMO") or "").strip() or _num_seguro(f.get("CANTIDAD"), 0.0) > 0]
            total_ctx = sum(_num_seguro(f.get("TOTAL"), 0.0) for f in filas_utiles_ctx)

            st.markdown(
                f"<div style='display:flex;flex-wrap:wrap;gap:8px;align-items:center;"
                f"background:#f8fafc;border:1px solid #cbd5e1;border-left:4px solid #1B6B3A;"
                f"border-radius:6px;padding:8px 12px;margin:6px 0 10px 0;font-size:13px;'>"
                f"<span><b>Editando:</b> {op_txt}</span>"
                f"<span>|</span><span><b>{sem_txt}</b></span>"
                f"<span>|</span><span><b>Año:</b> {anio_txt}</span>"
                f"<span>|</span><span><b>Fecha:</b> {fecha_txt}</span>"
                f"<span>|</span><span><b>Ítems:</b> {len(filas_utiles_ctx)}</span>"
                f"<span>|</span><span><b>Total:</b> {_fmt_soles(total_ctx)}</span>"
                f"</div>",
                unsafe_allow_html=True,
            )

            ordenes_sin_precio, vistos_ord_sp = [], set()
            for f in filas_utiles_ctx:
                ins_nom = str(f.get("INSUMO") or "").strip()
                if not ins_nom:
                    continue
                if _num_seguro(f.get("PRECIO"), 0.0) <= 0 or _num_seguro(f.get("TOTAL"), 0.0) <= 0:
                    cod_o = str(f.get("ORDEN") or "SIN ORDEN").strip().upper()
                    if cod_o not in vistos_ord_sp:
                        vistos_ord_sp.add(cod_o)
                        ordenes_sin_precio.append(cod_o)

            if ordenes_sin_precio:
                st.warning(
                    f"⚠️ Órdenes sin precio completo: **{', '.join(ordenes_sin_precio)}** "
                    f"({len(ordenes_sin_precio)} orden(es) con ítems en 0)."
                )

            ords_norm_sorted = tuple(sorted({f["ORDEN"] for f in filas_norm if f.get("ORDEN")}))
            sig_adj = "|".join(ords_norm_sorted)
            adjuntos_set = {str(x).strip().upper() for x in (st.session_state.get("ordenes_con_adjuntos") or []) if str(x).strip()}
            for k_ord, v_list in (st.session_state.get("adjuntos_por_orden") or {}).items():
                if v_list:
                    adjuntos_set.add(str(k_ord).strip().upper())
            if st.session_state.get("_adj_bd_checked_sig") != sig_adj:
                fn_list_ev = getattr(db, "listar_evidencias_orden_bd", None)
                if callable(fn_list_ev):
                    for cod_o in ords_norm_sorted:
                        try:
                            if fn_list_ev(cod_o):
                                adjuntos_set.add(cod_o)
                        except Exception:
                            pass
                st.session_state["ordenes_con_adjuntos"] = sorted(adjuntos_set)
                st.session_state["_adj_bd_checked_sig"] = sig_adj

            grid_key = f"fosso_grid_pres_activo_{st.session_state.get('_pres_grid_nonce', 0)}"
            if _fosso_grid is not None:
                res_grid = _fosso_grid(
                    rows=filas_norm, exonerados=list(RUBROS_EXONERADOS_IGV),
                    proveedores=proveedores_opts, rubros=rubros_opts, metodos=metodos_opts,
                    adjuntos_ordenes=sorted(adjuntos_set), render_id=st.session_state.get("_pres_grid_nonce", 0), key=grid_key,
                )
                if isinstance(res_grid, dict) and res_grid.get("__action") == "clear_attachments":
                    ord_clr = str(res_grid.get("orden") or "").strip().upper()
                    if ord_clr:
                        st.session_state["ordenes_con_adjuntos"] = [x for x in (st.session_state.get("ordenes_con_adjuntos") or []) if str(x).strip().upper() != ord_clr]
                        adj_map = dict(st.session_state.get("adjuntos_por_orden") or {})
                        adj_map.pop(ord_clr, None)
                        st.session_state["adjuntos_por_orden"] = adj_map
                        fn_del_ev = getattr(db, "eliminar_evidencias_orden_bd", None)
                        if callable(fn_del_ev):
                            try:
                                fn_del_ev(ord_clr)
                            except Exception:
                                pass
                        st.session_state["_pres_grid_nonce"] += 1
                        st.rerun()
                    filas_recalc = filas_norm
                elif isinstance(res_grid, list):
                    filas_recalc = []
                    for r in res_grid:
                        merged = dict(r)
                        c_flag = bool(merged["CANCELADO"]) if "CANCELADO" in merged else _parse_cancelado(merged.get("ESTADO PAGO"), fallback=False)
                        merged["CANCELADO"] = c_flag
                        merged["ESTADO PAGO"] = "🟢 Cancelado" if c_flag else "🔴 Pendiente"
                        filas_recalc.append(_norm_fila_pres(merged))
                    if filas_recalc != filas_norm:
                        st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_recalc
                        _guardar_borrador_activo_disco(filas_recalc)
                else:
                    filas_recalc = filas_norm
            else:
                cols_show = ["ORDEN", "PROVEEDOR", "RUBRO", "INSUMO", "UNIDAD", "CANTIDAD", "PRECIO", "DESCUENTO", "TOTAL", "COSTO SIN IGV", "NÚMERO DE FACTURA", "ESTADO PAGO", "MÉTODO PAGO", "OBSERVACIONES"]
                edit_fb = st.data_editor(pd.DataFrame(filas_norm)[cols_show], num_rows="dynamic", use_container_width=True, hide_index=True, height=460, key="editor_presupuestos_fallback")
                filas_recalc = [_norm_fila_pres(r) for r in edit_fb.to_dict("records")]

            filas_con_insumo = [f for f in filas_recalc if str(f.get("INSUMO") or "").strip() or _num_seguro(f.get("CANTIDAD"), 0.0) > 0]
            por_rubro: dict[str, float] = {}
            for f in filas_con_insumo:
                rb = str(f.get("RUBRO") or "Sin rubro").strip()
                por_rubro[rb] = round(por_rubro.get(rb, 0.0) + _num_seguro(f.get("TOTAL"), 0.0), 2)
            chips_rubro = " ".join(f"<span style='background:#eef6f0;color:#1b6b3a;border:1px solid #cfe3d5;border-radius:12px;padding:3px 10px;font-size:12px;'><b>{rb}:</b> {_fmt_soles(mt)}</span>" for rb, mt in sorted(por_rubro.items(), key=lambda x: -x[1]))
            st.markdown(f"<div style='display:flex;flex-wrap:wrap;gap:6px;margin:8px 0 12px 0;'>{chips_rubro}</div>", unsafe_allow_html=True)

            ordenes_disp = sorted({f["ORDEN"] for f in filas_con_insumo if f.get("ORDEN")})

            @st.fragment
            def _render_analizar_factura_ia():
                st.markdown("### 🤖 ANALIZAR FACTURA CON IA (FOTO O PDF)")
                abrir_ia = st.checkbox(
                    "Subir foto física o PDF de la factura y autocompletar precios, descuentos, totales y N° de factura",
                    value=bool(st.session_state.get("_ia_factura_abierta", False)),
                    key="chk_ia_factura_pres",
                )
                st.session_state["_ia_factura_abierta"] = abrir_ia
                if not abrir_ia:
                    return

                filas_curr = list(st.session_state.presupuestos_guardados_bd.get("ACTIVO") or [])
                arch_fac = st.file_uploader(
                    "Foto o PDF de factura / boleta",
                    type=["pdf", "png", "jpg", "jpeg", "webp"],
                    key="up_foto_factura_ia",
                )
                if arch_fac is None:
                    return

                raw_bytes = arch_fac.getvalue()
                es_pdf = arch_fac.name.lower().endswith(".pdf") or (arch_fac.type or "").lower() == "application/pdf"
                mime_type = "application/pdf" if es_pdf else (arch_fac.type or "image/jpeg")
                firma = f"{arch_fac.name}:{len(raw_bytes)}"

                c_prev, c_acc = st.columns([1.2, 1.8], vertical_alignment="top")
                with c_prev:
                    if es_pdf:
                        st.info(f"📄 PDF cargado: **{arch_fac.name}** ({len(raw_bytes) // 1024} KB)")
                    else:
                        st.image(raw_bytes, caption=arch_fac.name, use_container_width=True)
                with c_acc:
                    if st.button("Analizar factura", type="primary", key="btn_analizar_factura_ia", use_container_width=True):
                        with st.spinner("Analizando factura con IA..."):
                            res_ia = _analizar_factura_con_ia(raw_bytes, mime_type, filas_curr, proveedores_opts)
                        st.session_state["_ia_factura_firma"] = firma
                        if "error" in res_ia:
                            st.session_state["_ia_factura_error"] = res_ia["error"]
                            st.session_state["_ia_factura_resumen"] = None
                        else:
                            st.session_state["_ia_factura_error"] = ""
                            st.session_state["_ia_factura_resumen"] = res_ia

                    err_ia = st.session_state.get("_ia_factura_error", "")
                    res_ia = st.session_state.get("_ia_factura_resumen")
                    if err_ia:
                        st.error(err_ia)
                    elif isinstance(res_ia, dict) and st.session_state.get("_ia_factura_firma") == firma:
                        items_ia = res_ia.get("items") or []
                        st.info(
                            f"Proveedor: **{res_ia.get('proveedor') or '—'}** | "
                            f"N° Factura: **{res_ia.get('numero_factura') or '—'}** | "
                            f"Ítems leídos: **{len(items_ia)}**"
                        )
                        if items_ia:
                            st.dataframe(pd.DataFrame(items_ia), use_container_width=True, hide_index=True, height=200)
                        if st.button("Aplicar al presupuesto activo", type="primary", key="btn_aplicar_factura_ia", use_container_width=True):
                            filas_act, info_ap = _aplicar_factura_ia_a_filas(res_ia, filas_curr, proveedores_opts)
                            st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_act
                            _guardar_borrador_activo_disco(filas_act)
                            st.session_state["_pres_grid_nonce"] += 1
                            st.session_state["_ia_factura_resumen"] = None
                            st.success(
                                f"Aplicado: {info_ap.get('matches', 0)}/{info_ap.get('total_items_ia', 0)} ítems emparejados "
                                f"| Factura: **{info_ap.get('numero_factura') or '—'}**"
                            )
                            st.rerun()

            _render_analizar_factura_ia()

            @st.fragment
            def _render_adjuntar_comprobantes(ord_opts: list[str]):
                st.markdown("### ADJUNTAR COMPROBANTES")
                if not ord_opts:
                    return
                filas_curr = list(st.session_state.presupuestos_guardados_bd.get("ACTIVO") or [])
                ad1, ad2, ad3 = st.columns([1.4, 2.6, 1.8], vertical_alignment="bottom")
                ord_adj = ad1.selectbox("Orden", ord_opts, key="sel_ord_adj_pres")
                fac_def = next((str(f.get("NÚMERO DE FACTURA") or "").strip().upper() for f in filas_curr if str(f.get("ORDEN") or "").strip().upper() == str(ord_adj).strip().upper()), "")
                facs_extra = ad2.text_input("Asignar Facturas", value=fac_def, key=f"txt_facs_extra_pres_{ord_adj}")
                arch_adj = ad3.file_uploader("Adjuntar archivo", type=["pdf", "png", "jpg", "jpeg", "xlsx"], key=f"up_adj_pres_{ord_adj}_{st.session_state.get('_adj_up_nonce', 0)}")
                if st.button("Guardar cambios", type="primary", key="btn_guardar_adj_pres"):
                    ord_clean = str(ord_adj).strip().upper()
                    facs_limpias = [p.strip().upper() for p in re.split(r"[,;]+", str(facs_extra or "")) if p.strip()]
                    if facs_limpias:
                        texto_fac = ", ".join(dict.fromkeys(facs_limpias))
                        for f in filas_curr:
                            if str(f.get("ORDEN") or "").strip().upper() == ord_clean:
                                f["NÚMERO DE FACTURA"] = texto_fac
                    if arch_adj is not None:
                        adj_map = dict(st.session_state.get("adjuntos_por_orden") or {})
                        adj_map.setdefault(ord_clean, []).append({"name": arch_adj.name, "data": arch_adj.getvalue(), "type": arch_adj.type or "application/octet-stream"})
                        st.session_state["adjuntos_por_orden"] = adj_map
                        if ord_clean not in st.session_state["ordenes_con_adjuntos"]:
                            st.session_state["ordenes_con_adjuntos"].append(ord_clean)
                    st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_curr
                    _guardar_borrador_activo_disco(filas_curr)
                    st.session_state["_adj_up_nonce"] += 1
                    st.session_state["_pres_grid_nonce"] += 1
                    st.rerun()

            _render_adjuntar_comprobantes(ordenes_disp)

            ac1, ac2 = st.columns([2.2, 1.8])
            if ac1.button("Guardar presupuesto", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_con_insumo)
                st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
                _guardar_borrador_activo_disco(filas_sinc)
                grupos_s = {}
                for f in filas_sinc:
                    grupos_s.setdefault(f"{f['AÑO']}|{f['OP']}|{f['SEM']}", []).append(f)
                for k_s, grp_s in grupos_s.items():
                    st.session_state.presupuestos_guardados_bd[k_s] = grp_s
                    ps = k_s.split("|")
                    _desmarcar_eliminado_al_guardar(
                        f"{ps[0]}|{ps[1]} {ps[2]}",
                        anio=ps[0] if len(ps) > 0 else "",
                        op=ps[1] if len(ps) > 1 else "",
                        sem=ps[2] if len(ps) > 2 else "",
                    )
                _guardar_presupuestos_guardados_disco()
                st.success("Presupuesto guardado y respaldado permanentemente.")
            if ac2.button("CERRAR PRESUPUESTO →", type="primary", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_con_insumo)
                st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
                _guardar_borrador_activo_disco(filas_sinc)
                grupos_c = {}
                for f in filas_sinc:
                    grupos_c.setdefault((f["AÑO"], f["OP"], f["SEM"]), []).append(f)
                fn_save_c = getattr(db, "guardar_cerrado_bd", None)
                for (anio_c, op_c, sem_c), grp in grupos_c.items():
                    st.session_state.presupuestos_guardados_bd[f"{anio_c}|{op_c}|{sem_c}"] = grp
                    clave_cerrado = f"{anio_c}|{op_c} {sem_c}"
                    _desmarcar_eliminado_al_guardar(clave_cerrado, anio=anio_c, op=op_c, sem=sem_c)
                    paquete = {"clave": f"{op_c} {sem_c}", "anio": anio_c, "op": op_c, "sem": sem_c, "fecha_cierre": str(date.today()), "filas": grp}
                    _guardar_cerrado_disco(clave_cerrado, paquete)
                    if callable(fn_save_c):
                        fn_save_c(clave_cerrado, paquete)
                _guardar_presupuestos_guardados_disco()
                _limpiar_cache_bd()
                st.session_state.modulo_activo = "Cerrar presupuestos"
                st.session_state.pendiente_modulo = "Cerrar presupuestos"
                st.rerun()

            filas_ord_export = [f for f in filas_con_insumo if _limpiar_txt_ui(_obtener_insumo(f))]
            obs_ord_export = " | ".join(sorted({_limpiar_txt_ui(f.get("OBSERVACIONES")) for f in filas_ord_export if _limpiar_txt_ui(f.get("OBSERVACIONES"))})) or "—"
            op_exp = op_txt if op_txt != "—" else "ACP"
            sem_exp = sems_act[0] if sems_act else "0"
            fecha_exp = fechas_act[0] if fechas_act else fallback_fecha

            eo1, eo2 = st.columns(2)
            eo1.download_button(
                "📥 Descargar Orden de pedido (Excel)",
                data=_generar_excel_orden_pedido(filas_ord_export, op_exp, sem_exp, fecha_exp, observaciones=obs_ord_export),
                file_name=f"Orden_Pedido_{op_exp}_Sem{sem_exp}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=(not filas_ord_export),
                key="btn_dl_ord_pres_xlsx",
            )
            pdf_ord_pres = _generar_pdf_orden_pedido(filas_ord_export, op_exp, sem_exp, fecha_exp, observaciones=obs_ord_export)
            if pdf_ord_pres:
                eo2.download_button(
                    "📄 Descargar Orden de pedido (PDF)",
                    data=pdf_ord_pres,
                    file_name=f"Orden_Pedido_{op_exp}_Sem{sem_exp}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    disabled=(not filas_ord_export),
                    key="btn_dl_ord_pres_pdf",
                )

    with tab_guard:
        claves_g = sorted(k for k in st.session_state.presupuestos_guardados_bd.keys() if k != "ACTIVO")
        if not claves_g:
            st.info("Aún no hay grupos guardados en esta sesión.")
        else:
            parsed_grupos = []
            for k in claves_g:
                partes = k.split("|")
                anio_k = partes[0].strip() if len(partes) > 0 else ""
                op_k = partes[1].strip().upper() if len(partes) > 1 else ""
                sem_k = _norm_sem(partes[2]) if len(partes) > 2 else ""
                parsed_grupos.append((k, anio_k, op_k, sem_k))

            f1, f2, f3, f4 = st.columns([1, 1.4, 1, 2.2])
            anios_disp = ["Todos"] + sorted({x[1] for x in parsed_grupos if x[1]})
            sel_anio_g = f1.selectbox("Año", anios_disp, key="flt_guard_anio")

            base_op = [x for x in parsed_grupos if sel_anio_g == "Todos" or x[1] == sel_anio_g]
            ops_disp = ["Todas"] + sorted({x[2] for x in base_op if x[2]})
            sel_op_g = f2.selectbox("Operación (OP)", ops_disp, key="flt_guard_op")

            base_sem = [x for x in base_op if sel_op_g == "Todas" or x[2] == sel_op_g]
            sems_disp = ["Todas"] + sorted({x[3] for x in base_sem if x[3] != ""}, key=lambda s: (int(s) if s.isdigit() else 9999, s))
            sel_sem_g = f3.selectbox("Semana (SEM)", sems_disp, key="flt_guard_sem")

            filtradas = [x[0] for x in base_sem if sel_sem_g == "Todas" or x[3] == sel_sem_g] or claves_g
            sel_g = f4.selectbox("Grupo (AÑO|OP|SEM)", filtradas, key="sel_grupo_guardado_erp")

            d_col1, d_col2 = st.columns([4.4, 0.9], vertical_alignment="bottom")
            pres_a_borrar = d_col1.selectbox(
                "Borrar presupuesto guardado",
                options=claves_g,
                index=claves_g.index(sel_g) if sel_g in claves_g else 0,
                key="sel_borrar_pres_guard",
            )
            if d_col2.button("🗑️", help="Eliminar presupuesto seleccionado", use_container_width=True, key="btn_trash_pres_guard"):
                filas_eliminadas = list(st.session_state.presupuestos_guardados_bd.get(pres_a_borrar) or [])
                st.session_state.presupuestos_guardados_bd.pop(pres_a_borrar, None)
                _guardar_presupuestos_guardados_disco()
                st.session_state.pop(f"_guard_nonce_{pres_a_borrar}", None)
                partes_d = pres_a_borrar.split("|")
                anio_d = partes_d[0].strip() if len(partes_d) > 0 else ""
                op_d = partes_d[1].strip().upper() if len(partes_d) > 1 else ""
                sem_d = _norm_sem(partes_d[2]) if len(partes_d) > 2 else ""

                _marcar_eliminado_permanente([f"{anio_d}|{op_d} {sem_d}", pres_a_borrar], anio=anio_d, op=op_d, sem=sem_d)
                _eliminar_cxp_de_grupo(anio_d, op_d, sem_d, filas_eliminadas)

                if st.session_state.get("sel_grupo_guardado_erp") == pres_a_borrar:
                    st.session_state.pop("sel_grupo_guardado_erp", None)
                _limpiar_cache_bd()
                st.toast(f"Eliminado {pres_a_borrar} de forma permanente.", icon="🗑️")
                st.rerun()

            filas_grp = [dict(r) for r in (st.session_state.presupuestos_guardados_bd.get(sel_g) or [])]
            partes_sel = sel_g.split("|")
            anio_def = partes_sel[0].strip() if len(partes_sel) > 0 else "2027"
            op_def = partes_sel[1].strip().upper() if len(partes_sel) > 1 else "ACP"
            sem_def = _norm_sem(partes_sel[2]) if len(partes_sel) > 2 else "0"
            fecha_def = _limpiar_txt_ui((filas_grp[0] if filas_grp else {}).get("FECHA_PEDIDO"), str(date.today()))

            def _normalizar_y_calcular_guardado(records: list[dict]) -> list[dict]:
                out = []
                for r in records:
                    ins = _limpiar_txt_ui(r.get("INSUMO"), "").upper()
                    cant = round(_parsear_num_pegado(r.get("CANTIDAD")), 2)
                    if not ins and cant <= 0:
                        continue
                    rub = _limpiar_txt_ui(r.get("RUBRO"), "Insumos menores")
                    prec = round(_parsear_num_pegado(r.get("PRECIO")), 2)
                    desc = round(_parsear_num_pegado(r.get("DESCUENTO")), 2)
                    tot_prev = round(_parsear_num_pegado(r.get("TOTAL")), 2)
                    tot_calc = round(max(0.0, (cant * prec) - desc), 2)
                    es_manual = bool(r.get("TOTAL_MANUAL", False)) or (
                        tot_prev > 0 and abs(tot_prev - tot_calc) > 0.01 and prec != tot_prev
                    )
                    tot_final = tot_prev if es_manual else tot_calc
                    sin_igv = _calc_sin_igv(tot_final, rub)
                    canc = _parse_cancelado(r.get("ESTADO PAGO"), fallback=False)
                    out.append({
                        "ORDEN": _limpiar_txt_ui(r.get("ORDEN"), "").upper(),
                        "AÑO": anio_def,
                        "OP": op_def,
                        "SEM": sem_def,
                        "FECHA_PEDIDO": fecha_def,
                        "PROVEEDOR": _limpiar_prov(r.get("PROVEEDOR")),
                        "RUBRO": rub,
                        "INSUMO": ins,
                        "UNIDAD": _limpiar_txt_ui(r.get("UNIDAD"), "und"),
                        "CANTIDAD": cant,
                        "PRECIO": prec,
                        "DESCUENTO": desc,
                        "TOTAL": tot_final,
                        "TOTAL_MANUAL": es_manual,
                        "COSTO SIN IGV": sin_igv,
                        "NÚMERO DE FACTURA": _limpiar_txt_ui(r.get("NÚMERO DE FACTURA"), "").upper(),
                        "CANCELADO": canc,
                        "ESTADO PAGO": "🟢 Cancelado" if canc else "🔴 Pendiente",
                        "MÉTODO PAGO": _limpiar_txt_ui(r.get("MÉTODO PAGO"), ""),
                        "OBSERVACIONES": _limpiar_txt_ui(r.get("OBSERVACIONES"), ""),
                    })
                return out

            nonce_g = st.session_state.get(f"_guard_nonce_{sel_g}", 0)

            with st.expander("Rellenar precios", expanded=False):
                txt_pegado_precios = st.text_area(
                    "Pega aquí tus filas desde Excel",
                    height=115,
                    placeholder="Zanahoria\tund\t2\t15\t30\nAji limo\tkg\t1.5\t5.50\t8.25",
                    key=f"txt_pega_precios_guard_{sel_g}",
                )
                btn_subir_precios = st.button("Subir", type="primary", key=f"btn_rellenar_precios_{sel_g}")

            filas_df = []
            for f in filas_grp:
                rub = _limpiar_txt_ui(f.get("RUBRO"), "Insumos menores")
                cant = round(float(f.get("CANTIDAD") or 0.0), 2)
                prec = round(float(f.get("PRECIO") or 0.0), 2)
                desc = round(float(f.get("DESCUENTO") or 0.0), 2)
                tot_prev = round(float(f.get("TOTAL") or 0.0), 2)
                tot_calc = round(max(0.0, (cant * prec) - desc), 2)
                es_manual = bool(f.get("TOTAL_MANUAL", False)) or (
                    tot_prev > 0 and abs(tot_prev - tot_calc) > 0.01 and prec != tot_prev
                )
                tot = tot_prev if es_manual else tot_calc
                sin_igv = _calc_sin_igv(tot, rub)
                canc = _parse_cancelado(f.get("ESTADO PAGO"), fallback=bool(f.get("CANCELADO", False)))
                filas_df.append({
                    "ORDEN": _limpiar_txt_ui(f.get("ORDEN"), "").upper(),
                    "PROVEEDOR": _limpiar_prov(f.get("PROVEEDOR")),
                    "RUBRO": rub,
                    "INSUMO": _obtener_insumo(f),
                    "UNIDAD": _obtener_um(f),
                    "CANTIDAD": cant,
                    "PRECIO": prec,
                    "DESCUENTO": desc,
                    "TOTAL": tot,
                    "COSTO SIN IGV": sin_igv,
                    "NÚMERO DE FACTURA": _limpiar_txt_ui(f.get("NÚMERO DE FACTURA"), "").upper(),
                    "ESTADO PAGO": "🟢 Cancelado" if canc else "🔴 Pendiente",
                    "MÉTODO PAGO": _limpiar_txt_ui(f.get("MÉTODO PAGO"), ""),
                    "OBSERVACIONES": _limpiar_txt_ui(f.get("OBSERVACIONES"), ""),
                })

            df_edit_g = st.data_editor(
                pd.DataFrame(filas_df),
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                height=420,
                disabled=["TOTAL", "COSTO SIN IGV"],
                column_config={
                    "PROVEEDOR": st.column_config.SelectboxColumn("PROVEEDOR", options=[""] + proveedores_opts),
                    "RUBRO": st.column_config.SelectboxColumn("RUBRO", options=rubros_opts),
                    "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", step=0.5, format="%.2f"),
                    "PRECIO": st.column_config.NumberColumn("PRECIO", step=0.01, format="%.2f"),
                    "DESCUENTO": st.column_config.NumberColumn("DESCUENTO", step=0.01, format="%.2f"),
                    "TOTAL": st.column_config.NumberColumn("TOTAL", format="%.2f"),
                    "COSTO SIN IGV": st.column_config.NumberColumn("COSTO SIN IGV", format="%.2f"),
                    "ESTADO PAGO": st.column_config.SelectboxColumn("ESTADO PAGO", options=["🔴 Pendiente", "🟢 Cancelado"]),
                    "MÉTODO PAGO": st.column_config.SelectboxColumn("MÉTODO PAGO", options=[""] + metodos_opts),
                },
                key=f"editor_guard_{sel_g}_{nonce_g}",
            )

            if btn_subir_precios:
                filas_base = _normalizar_y_calcular_guardado(df_edit_g.to_dict("records"))
                filas_upd, res_p = _aplicar_pegado_precios_a_filas(txt_pegado_precios, filas_base, rubros_opts)
                st.session_state.presupuestos_guardados_bd[sel_g] = filas_upd
                _guardar_presupuestos_guardados_disco()
                st.session_state[f"_guard_nonce_{sel_g}"] = nonce_g + 1
                msg = f"Actualizados {res_p['matches']}/{res_p['total']} insumo(s) en {sel_g}."
                if res_p["sin_cruce"]:
                    st.warning(f"{msg} Sin coincidencia: {', '.join(res_p['sin_cruce'][:8])}")
                else:
                    st.success(msg)
                st.rerun()

            g1, g2 = st.columns([2.2, 1.8])
            if g1.button("Guardar cambios en grupo", use_container_width=True, key=f"btn_save_guard_{sel_g}"):
                nuevas_grp = _normalizar_y_calcular_guardado(df_edit_g.to_dict("records"))
                st.session_state.presupuestos_guardados_bd[sel_g] = nuevas_grp
                _guardar_presupuestos_guardados_disco()
                clave_cerrado = f"{anio_def}|{op_def} {sem_def}"
                _desmarcar_eliminado_al_guardar(clave_cerrado, anio=anio_def, op=op_def, sem=sem_def)
                paquete_g = {
                    "clave": f"{op_def} {sem_def}",
                    "anio": anio_def,
                    "op": op_def,
                    "sem": sem_def,
                    "fecha_cierre": str(date.today()),
                    "filas": nuevas_grp,
                }
                _guardar_cerrado_disco(clave_cerrado, paquete_g)
                fn_save_c = getattr(db, "guardar_cerrado_bd", None)
                if callable(fn_save_c):
                    fn_save_c(clave_cerrado, paquete_g)
                _limpiar_cache_bd()
                st.session_state[f"_guard_nonce_{sel_g}"] = nonce_g + 1
                st.success(f"Cambios guardados y respaldados permanentemente en **{sel_g}**.")
                st.rerun()

            if g2.button("CERRAR PRESUPUESTO →", type="primary", use_container_width=True, key=f"btn_close_guard_{sel_g}"):
                nuevas_grp = _normalizar_y_calcular_guardado(df_edit_g.to_dict("records"))
                st.session_state.presupuestos_guardados_bd[sel_g] = nuevas_grp
                _guardar_presupuestos_guardados_disco()
                clave_cerrado = f"{anio_def}|{op_def} {sem_def}"
                _desmarcar_eliminado_al_guardar(clave_cerrado, anio=anio_def, op=op_def, sem=sem_def)
                paquete_g = {
                    "clave": f"{op_def} {sem_def}",
                    "anio": anio_def,
                    "op": op_def,
                    "sem": sem_def,
                    "fecha_cierre": str(date.today()),
                    "filas": nuevas_grp,
                }
                _guardar_cerrado_disco(clave_cerrado, paquete_g)
                fn_save_c = getattr(db, "guardar_cerrado_bd", None)
                if callable(fn_save_c):
                    fn_save_c(clave_cerrado, paquete_g)
                _limpiar_cache_bd()
                st.session_state.modulo_activo = "Cerrar presupuestos"
                st.session_state.pendiente_modulo = "Cerrar presupuestos"
                st.rerun()

            filas_exp_guard = _normalizar_y_calcular_guardado(df_edit_g.to_dict("records"))
            eg1, eg2 = st.columns(2)
            eg1.download_button(
                "📥 Descargar presupuesto (Excel)",
                data=_generar_excel_reporte_presupuesto(filas_exp_guard, anio_def, sem_def, op_def),
                file_name=f"Presupuesto_{op_def}_Sem{sem_def}_{anio_def}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=(not filas_exp_guard),
                key=f"btn_dl_guard_xlsx_{sel_g}",
            )
            pdf_guard = _generar_pdf_reporte_presupuesto(filas_exp_guard, anio_def, sem_def, op_def)
            if pdf_guard:
                eg2.download_button(
                    "📄 Descargar presupuesto (PDF)",
                    data=pdf_guard,
                    file_name=f"Presupuesto_{op_def}_Sem{sem_def}_{anio_def}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    disabled=(not filas_exp_guard),
                    key=f"btn_dl_guard_pdf_{sel_g}",
                )

# 3. CUENTAS POR PAGAR
elif modulo == "Cuentas por pagar":
    @st.fragment
    def _render_modulo_cxp():
        filas_cxp_all = _construir_cxp_consolidado()
        if not filas_cxp_all:
            st.info("No hay cuentas por pagar en presupuestos guardados. Guarda un presupuesto en **Presupuestos**.")
            return

        provs_cxp = sorted({f["PROVEEDOR"] for f in filas_cxp_all if f.get("PROVEEDOR")})
        top_c1, top_c2, top_c3 = st.columns([2.4, 2.2, 1.4], vertical_alignment="bottom")
        prov_filtro = top_c1.selectbox(
            "Filtrar por PROVEEDOR",
            options=["Todos"] + provs_cxp,
            key="cxp_filtro_proveedor_unico",
        )
        filas_filtradas = (
            [f for f in filas_cxp_all if f["PROVEEDOR"] == prov_filtro]
            if prov_filtro != "Todos"
            else filas_cxp_all
        )

        if prov_filtro != "Todos":
            cta_val = top_c2.text_input(
                f"CUENTA / YAPE de {prov_filtro}",
                value=st.session_state.cxp_cuentas_yape_map.get(prov_filtro, ""),
                placeholder="Ej. BCP 570-1234567-0-12 / Yape 999888777",
                key=f"cxp_cta_yape_{prov_filtro}",
            )
            if cta_val != st.session_state.cxp_cuentas_yape_map.get(prov_filtro, ""):
                st.session_state.cxp_cuentas_yape_map[prov_filtro] = cta_val.strip()
                _guardar_cxp_meta_disco()
                for ff in filas_filtradas:
                    ff["CUENTA_YAPE"] = cta_val.strip()

        top_c3.download_button(
            "📥 Excel por proveedor",
            data=_generar_excel_cxp_por_proveedor(pd.DataFrame(filas_cxp_all)),
            file_name=f"CUENTAS_POR_PAGAR_{date.today().year}_FOSSO.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        nonce_cxp = st.session_state.get("_cxp_editor_nonce", 0)
        credito_slot = st.empty()
        _render_tabla_cxp_visual(filas_filtradas, metodos_opts, nonce_cxp)

        st.markdown("<style>textarea[aria-label='__CXP_GRID_SYNC__']{display:none !important;}</style>", unsafe_allow_html=True)
        raw_sync = st.text_area("__CXP_GRID_SYNC__", value="", key=f"cxp_sync_ta_{nonce_cxp}", label_visibility="collapsed")

        parsed_sync_ok = None
        if raw_sync.strip():
            try:
                tmp_sync = json.loads(raw_sync)
                if isinstance(tmp_sync, list) and len(tmp_sync) == len(filas_filtradas):
                    parsed_sync_ok = tmp_sync
            except Exception:
                parsed_sync_ok = None

        a_col1, a_col2, a_col3 = st.columns([1.8, 1.8, 2.4], vertical_alignment="bottom")
        if a_col1.button("💾 Guardar cambios y sincronizar", type="primary", use_container_width=True, key="btn_save_cxp_fosso"):
            if parsed_sync_ok is None:
                st.warning("Espera un instante tras editar la celda (o presiona Enter/Tab) y vuelve a pulsar Guardar.")
            else:
                pagos_map = dict(st.session_state.get("cxp_pagos_manuales_map") or {})
                cuentas_map = dict(st.session_state.get("cxp_cuentas_yape_map") or {})
                credito_map = dict(st.session_state.get("cxp_credito_prov_map") or {})
                provs_editados = set()

                for orig, ed in zip(filas_filtradas, parsed_sync_ok):
                    key_o = orig["KEY"]
                    prov_o = orig["PROVEEDOR"]
                    deuda_o = _parsear_monto_seguro(orig.get("MONTO_DEUDA"), 0.0)
                    pag_ed = max(0.0, _parsear_monto_seguro(ed.get("MONTO_PAGADO"), 0.0))
                    fp_ed = _limpiar_txt_ui(ed.get("FECHA_PAGO"), "")

                    est_ed = "Cancelado" if (deuda_o > 0 and pag_ed >= deuda_o) else "Pendiente"
                    fp_ed = (fp_ed or str(date.today())) if est_ed == "Cancelado" else ""

                    provs_editados.add(prov_o)
                    pagos_map[key_o] = {
                        "monto_pagado": round(pag_ed, 2),
                        "fecha_pago": fp_ed,
                        "estado_forzado": est_ed,
                    }
                    _propagar_estado_cxp_a_presupuestos(key_o, prov_o, est_ed, fp_ed)

                    cta_ed = _limpiar_txt_ui(ed.get("CUENTA_YAPE"), "")
                    if cta_ed:
                        cuentas_map[prov_o] = cta_ed

                for p_ed in provs_editados:
                    credito_map.pop(p_ed, None)

                st.session_state["cxp_pagos_manuales_map"] = pagos_map
                st.session_state["cxp_cuentas_yape_map"] = cuentas_map
                st.session_state["cxp_credito_prov_map"] = credito_map
                _guardar_cxp_meta_disco()
                st.session_state.pop(f"cxp_sync_ta_{nonce_cxp}", None)
                st.session_state["_cxp_editor_nonce"] = nonce_cxp + 1
                st.rerun(scope="fragment")

        if prov_filtro != "Todos":
            abono_global = a_col2.number_input("Abono rápido al proveedor (S/)", min_value=0.0, value=0.0, step=50.0, key="cxp_abono_rapido")
            if a_col3.button("Aplicar abono", use_container_width=True, disabled=(abono_global <= 0)):
                pagos_map = dict(st.session_state.get("cxp_pagos_manuales_map") or {})
                credito_map = dict(st.session_state.get("cxp_credito_prov_map") or {})
                credito_map.pop(prov_filtro, None)

                abono_val = round(max(0.0, _parsear_monto_seguro(abono_global, 0.0)), 2)
                mapa_sync_key = {
                    str(ed.get("KEY") or ""): ed
                    for ed in (parsed_sync_ok or [])
                    if isinstance(ed, dict)
                }

                for orig in filas_filtradas:
                    key_o = orig["KEY"]
                    prov_o = orig["PROVEEDOR"]
                    deuda_o = _parsear_monto_seguro(orig.get("MONTO_DEUDA"), 0.0)
                    ed_match = mapa_sync_key.get(key_o)

                    if ed_match is not None and ed_match.get("DIRTY"):
                        base_pag = max(0.0, _parsear_monto_seguro(ed_match.get("MONTO_PAGADO"), 0.0))
                        fp_base = _limpiar_txt_ui(ed_match.get("FECHA_PAGO"), orig.get("FECHA_PAGO", ""))
                    elif key_o in pagos_map and "monto_pagado" in (pagos_map.get(key_o) or {}):
                        base_pag = max(0.0, _parsear_monto_seguro(pagos_map[key_o].get("monto_pagado"), 0.0))
                        fp_base = _limpiar_txt_ui(pagos_map[key_o].get("fecha_pago"), orig.get("FECHA_PAGO", ""))
                    else:
                        base_pag = max(0.0, _parsear_monto_seguro(orig.get("MONTO_PAGADO"), 0.0))
                        fp_base = _limpiar_txt_ui(orig.get("FECHA_PAGO"), "")

                    nuevo_pagado = round(base_pag + abono_val, 2)
                    est_n = "Cancelado" if (deuda_o > 0 and nuevo_pagado >= deuda_o) else "Pendiente"
                    fp_n = (fp_base or str(date.today())) if est_n == "Cancelado" else ""

                    pagos_map[key_o] = {
                        "monto_pagado": nuevo_pagado,
                        "fecha_pago": fp_n,
                        "estado_forzado": est_n,
                    }
                    _propagar_estado_cxp_a_presupuestos(key_o, prov_o, est_n, fp_n)
                    break

                st.session_state["cxp_pagos_manuales_map"] = pagos_map
                st.session_state["cxp_credito_prov_map"] = credito_map
                _guardar_cxp_meta_disco()
                st.session_state.pop(f"cxp_sync_ta_{nonce_cxp}", None)
                st.session_state["_cxp_editor_nonce"] = nonce_cxp + 1
                st.rerun(scope="fragment")

        favor_filas_prov = sum(
            round(float(f.get("SALDO_A_FAVOR") or 0.0), 2)
            for f in (filas_filtradas if prov_filtro != "Todos" else filas_cxp_all)
        )
        credito_mapa_val = (
            round(_parsear_monto_seguro((st.session_state.get("cxp_credito_prov_map") or {}).get(prov_filtro), 0.0), 2)
            if prov_filtro != "Todos"
            else round(sum(_parsear_monto_seguro(v, 0.0) for v in (st.session_state.get("cxp_credito_prov_map") or {}).values()), 2)
        )
        saldo_favor_total = round(max(favor_filas_prov, credito_mapa_val), 2)

        if saldo_favor_total > 0:
            etiqueta_prov = prov_filtro if prov_filtro != "Todos" else "todos los proveedores"
            credito_slot.markdown(
                f"<div style='margin-top:6px;font-size:11.5px;color:#15803d;'>"
                f"🟢 Saldo a favor / crédito ({etiqueta_prov}): <b>{_fmt_soles(saldo_favor_total)}</b>"
                f"</div>",
                unsafe_allow_html=True,
            )
        else:
            credito_slot.empty()

        pend_por_prov: dict[str, float] = {}
        for f in filas_cxp_all:
            if f["SALDO_RESTANTE"] > 0:
                pend_por_prov[f["PROVEEDOR"]] = round(pend_por_prov.get(f["PROVEEDOR"], 0.0) + f["SALDO_RESTANTE"], 2)
        if pend_por_prov:
            total_pend_global = sum(pend_por_prov.values())
            detalle_p = ", ".join(f"{p} ({_fmt_soles(m)})" for p, m in sorted(pend_por_prov.items(), key=lambda x: -x[1]))
            st.markdown(
                f"<div style='margin-top:6px;font-size:11.5px;color:#c0392b;'>"
                f"Deudas pendientes: <b>{_fmt_soles(total_pend_global)}</b> — {detalle_p}"
                f"</div>",
                unsafe_allow_html=True,
            )

    _render_modulo_cxp()

# 4. CERRAR PRESUPUESTOS
elif modulo == "Cerrar presupuestos":
    cerrados = _cached_cerrados()
    if not cerrados:
        st.info("No hay presupuestos cerrados aún.")
    else:
        parsed_cerrados = []
        for k, paq in cerrados.items():
            partes_k = str(k).split("|")
            anio_k = _limpiar_txt_ui(paq.get("anio") or (partes_k[0] if len(partes_k) > 0 else ""), "")
            op_k = _limpiar_txt_ui(paq.get("op"), "").upper()
            sem_k = _norm_sem(paq.get("sem"))
            if (not op_k or sem_k == "") and len(partes_k) > 1:
                m_os = re.match(r"^(.+?)\s+(\d+)$", partes_k[1].strip())
                if m_os:
                    op_k = op_k or m_os.group(1).strip().upper()
                    sem_k = sem_k if sem_k != "" else _norm_sem(m_os.group(2))
                else:
                    op_k = op_k or partes_k[1].strip().upper()
            parsed_cerrados.append((k, anio_k, op_k, sem_k))

        fc1, fc2, fc3, fc4, fc5 = st.columns([0.9, 1.3, 0.9, 2.3, 0.45], vertical_alignment="bottom")
        anios_c = ["Todos"] + sorted({x[1] for x in parsed_cerrados if x[1]})
        sel_anio_c = fc1.selectbox("Año", anios_c, key="flt_cerr_anio")

        base_op_c = [x for x in parsed_cerrados if sel_anio_c == "Todos" or x[1] == sel_anio_c]
        ops_c = ["Todas"] + sorted({x[2] for x in base_op_c if x[2]})
        sel_op_c = fc2.selectbox("Operación (OP)", ops_c, key="flt_cerr_op")

        base_sem_c = [x for x in base_op_c if sel_op_c == "Todas" or x[2] == sel_op_c]
        sems_c = ["Todas"] + sorted(
            {x[3] for x in base_sem_c if x[3] != ""},
            key=lambda s: (int(s) if s.isdigit() else 9999, s),
        )
        sel_sem_c = fc3.selectbox("Semana (SEM)", sems_c, key="flt_cerr_sem")

        filtrados_c = sorted(
            [x[0] for x in base_sem_c if sel_sem_c == "Todas" or x[3] == sel_sem_c]
        ) or sorted(cerrados.keys())
        sel_c = fc4.selectbox("Semana cerrada", filtrados_c, key="sel_cerrado_erp")

        with fc5:
            st.markdown(
                "<style>div[data-testid='stPopover'] > button{padding:4px 6px !important;min-height:38px !important;}</style>",
                unsafe_allow_html=True,
            )
            with st.popover("🗑️", help="Eliminar semana cerrada"):
                sem_borrar = st.selectbox("Semana", sorted(cerrados.keys()), key="sel_borrar_cerrado_pop")
                if st.button("Eliminar", type="primary", use_container_width=True, key="btn_conf_borrar_cerrado"):
                    paq_b = cerrados.get(sem_borrar) or {}
                    filas_b = list(paq_b.get("filas") or [])
                    partes_b = str(sem_borrar).split("|")
                    anio_b = _limpiar_txt_ui(paq_b.get("anio") or (partes_b[0] if partes_b else ""), "")
                    op_b = _limpiar_txt_ui(paq_b.get("op"), "").upper()
                    sem_b = _norm_sem(paq_b.get("sem"))
                    if (not op_b or sem_b == "") and len(partes_b) > 1:
                        m_os = re.match(r"^(.+?)\s+(\d+)$", partes_b[1].strip())
                        if m_os:
                            op_b = op_b or m_os.group(1).strip().upper()
                            sem_b = sem_b if sem_b != "" else _norm_sem(m_os.group(2))
                        else:
                            op_b = op_b or partes_b[1].strip().upper()

                    _marcar_eliminado_permanente([sem_borrar, sel_c], anio=anio_b, op=op_b, sem=sem_b)
                    _eliminar_cxp_de_grupo(anio_b, op_b, sem_b, filas_b)
                    st.session_state.pop("sel_cerrado_erp", None)
                    _limpiar_cache_bd()
                    st.toast(f"Eliminada {sem_borrar} de forma permanente.", icon="🗑️")
                    st.rerun()

        paq = cerrados[sel_c]
        filas_c = paq.get("filas") or []
        anio_rep = str(paq.get("anio") or "2027")
        sem_rep = _norm_sem(paq.get("sem") or "0") or "0"
        op_rep = str(paq.get("op") or "ACP").strip().upper()

        _render_tabla_cerrados_visual(filas_c)

        nombre_archivo = re.sub(r"[^A-Za-z0-9_-]+", "_", f"Reporte_{anio_rep}_{op_rep}_Sem{sem_rep}")
        c1, c2 = st.columns(2)
        c1.download_button(
            "📥 Descargar Excel (.xlsx)",
            data=_generar_excel_reporte_presupuesto(filas_c, anio_rep, sem_rep, op_rep),
            file_name=f"{nombre_archivo}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        pdf_b = _generar_pdf_reporte_presupuesto(filas_c, anio_rep, sem_rep, op_rep)
        if pdf_b:
            c2.download_button(
                "📄 Descargar PDF (.pdf)",
                data=pdf_b,
                file_name=f"{nombre_archivo}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )

# 5. CONTROL DE PRECIOS
elif modulo == "Control de precios":
    cerrados = _cached_cerrados()

    registros = []
    for clave_c, paq in (cerrados or {}).items():
        partes_k = str(clave_c).split("|")
        anio_def = _limpiar_txt_ui(paq.get("anio") or (partes_k[0] if partes_k else ""), str(date.today().year))
        op_def = _limpiar_txt_ui(paq.get("op"), "").upper()
        sem_def = _norm_sem(paq.get("sem")) or "0"
        for f in (paq.get("filas") or []):
            ins = _obtener_insumo(f)
            prec = _parsear_monto_seguro(f.get("PRECIO"), 0.0)
            if not ins or prec <= 0:
                continue
            um = _obtener_um(f).lower()
            op = _limpiar_txt_ui(f.get("OP") or op_def, "ACP").upper()
            sem_num_txt = _norm_sem(f.get("SEM") or sem_def) or "0"
            sem_num = int(sem_num_txt) if sem_num_txt.isdigit() else 9999
            prov = _limpiar_prov(f.get("PROVEEDOR")) or "SIN PROVEEDOR"
            rub = _limpiar_txt_ui(f.get("RUBRO"), "Insumos menores")
            registros.append({
                "AÑO": anio_def,
                "OP": op,
                "SEM": sem_num_txt,
                "SEM_NUM": sem_num,
                "SEMANA_LBL": f"{anio_def}-S{sem_num_txt.zfill(2)}",
                "INSUMO": ins,
                "UNIDAD": um,
                "RUBRO": rub,
                "PROVEEDOR": prov,
                "PRECIO": round(prec, 2),
            })

    if not registros:
        st.info("Cierra al menos una semana con precios en **Cerrar presupuestos** para comparar.")
    else:
        df_src = pd.DataFrame(registros)

        f1, f2, f3 = st.columns([1.2, 1.5, 2.3])
        anios_opts = ["Todos"] + sorted(df_src["AÑO"].unique().tolist())
        sel_anio_cp = f1.selectbox("Año", anios_opts, key="cp_anio_flt")
        df_f = df_src if sel_anio_cp == "Todos" else df_src[df_src["AÑO"] == sel_anio_cp]

        ops_opts = ["Todas"] + sorted(df_f["OP"].unique().tolist())
        sel_op_cp = f2.selectbox("Operación", ops_opts, key="cp_op_flt")
        if sel_op_cp != "Todas":
            df_f = df_f[df_f["OP"] == sel_op_cp]

        busq_cp = f3.text_input("Buscar insumo", placeholder="Ej. PAPA, ARROZ, POLLO...", key="cp_busq_flt").strip().upper()
        if busq_cp:
            df_f = df_f[df_f["INSUMO"].str.contains(re.escape(busq_cp), na=False)]

        if df_f.empty:
            st.warning("No hay insumos con esos filtros.")
        else:
            df_ord = df_f.sort_values(["INSUMO", "UNIDAD", "AÑO", "SEM_NUM", "PROVEEDOR"])
            resumen = []
            for (ins, um), grp in df_ord.groupby(["INSUMO", "UNIDAD"], sort=True):
                serie_sem = grp.groupby(["AÑO", "SEM_NUM", "SEMANA_LBL"], as_index=False)["PRECIO"].mean().sort_values(["AÑO", "SEM_NUM"])
                precios_sem = serie_sem["PRECIO"].tolist()
                p_act = round(float(precios_sem[-1]), 2)
                p_ant = round(float(precios_sem[-2]), 2) if len(precios_sem) >= 2 else p_act
                var_pct = round(((p_act - p_ant) / p_ant) * 100.0, 2) if (len(precios_sem) >= 2 and p_ant > 0) else 0.0
                var_soles = round(p_act - p_ant, 2) if len(precios_sem) >= 2 else 0.0

                p_min_prov = float(grp["PRECIO"].min())
                p_max_prov = float(grp["PRECIO"].max())
                spread_pct = round(((p_max_prov - p_min_prov) / p_min_prov) * 100.0, 2) if p_min_prov > 0 else 0.0

                provs_txt = ", ".join(sorted(grp["PROVEEDOR"].unique().tolist()))
                sems_txt = ", ".join(serie_sem["SEMANA_LBL"].tolist())
                estado_var = "Base" if len(precios_sem) < 2 else ("Subió" if var_pct > 0.5 else ("Bajó" if var_pct < -0.5 else "Estable"))
                resumen.append({
                    "INSUMO": ins,
                    "UNIDAD": um,
                    "RUBRO": grp["RUBRO"].iloc[-1],
                    "PROVEEDORES": provs_txt,
                    "SEMANAS": sems_txt,
                    "N_SEM": len(serie_sem),
                    "ESTADO_VAR": estado_var,
                    "P_ANTERIOR": p_ant,
                    "P_ACTUAL": p_act,
                    "VAR_S": var_soles,
                    "VAR_PCT": var_pct,
                    "SPREAD_PROV_PCT": spread_pct,
                })

            df_res = pd.DataFrame(resumen).sort_values(["VAR_PCT", "INSUMO"], ascending=[False, True]).reset_index(drop=True)

            con_hist = df_res[df_res["N_SEM"] >= 2]
            var_prom = float(con_hist["VAR_PCT"].mean()) if not con_hist.empty else 0.0
            alertas_alza = int((con_hist["VAR_PCT"] >= 10.0).sum()) if not con_hist.empty else 0
            spread_prom = float(df_res["SPREAD_PROV_PCT"].mean()) if not df_res.empty else 0.0

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Insumos (misma UM)", len(df_res))
            k2.metric("Variación prom. sem.", f"{var_prom:+.2f}%")
            k3.metric("Alzas ≥ 10%", alertas_alza)
            k4.metric("Brecha prov. prom.", f"{spread_prom:.1f}%")

            tbl_key = f"cp_tbl_sel_{sel_anio_cp}_{sel_op_cp}_{busq_cp}"
            sel_state = st.session_state.get(tbl_key)
            sel_rows = []
            if isinstance(sel_state, dict):
                sel_rows = (sel_state.get("selection") or {}).get("rows") or []
            elif hasattr(sel_state, "selection"):
                sel_rows = getattr(sel_state.selection, "rows", []) or []

            insumo_sel = None
            unidad_sel = None
            if sel_rows and 0 <= sel_rows[0] < len(df_res):
                insumo_sel = df_res.loc[sel_rows[0], "INSUMO"]
                unidad_sel = df_res.loc[sel_rows[0], "UNIDAD"]

            st.markdown(
                "<div style='background:#ffffff;border:1px solid #d8e2dc;border-left:4px solid #1B6B3A;"
                "border-radius:8px;padding:12px 14px 4px 14px;margin:6px 0 12px 0;box-shadow:0 1px 2px rgba(15,23,42,0.04);'>",
                unsafe_allow_html=True,
            )
            gh1, gh2 = st.columns([5.0, 1.4], vertical_alignment="center")
            if insumo_sel:
                gh1.markdown(
                    f"<div style='font-size:15px;font-weight:700;color:#0f172a;'>"
                    f"Comparativa por semana y proveedor — <span style='color:#1B6B3A;'>{insumo_sel} ({unidad_sel})</span></div>",
                    unsafe_allow_html=True,
                )
                if gh2.button("Limpiar gráfico", key="btn_limpiar_grafico_cp", use_container_width=True):
                    st.session_state.pop(tbl_key, None)
                    st.rerun()
            else:
                gh1.markdown("<div style='font-size:15px;font-weight:700;color:#0f172a;'>Variación %</div>", unsafe_allow_html=True)
                gh2.markdown("<div style='text-align:right;font-size:12px;color:#64748b;'>Clic en un insumo para detalle</div>", unsafe_allow_html=True)

            try:
                import altair as alt
                _alt_ok = True
            except Exception:
                _alt_ok = False

            if insumo_sel:
                df_det = df_f[(df_f["INSUMO"] == insumo_sel) & (df_f["UNIDAD"] == unidad_sel)].copy()
                df_det_g = df_det.groupby(["SEMANA_LBL", "PROVEEDOR"], as_index=False)["PRECIO"].mean().sort_values("SEMANA_LBL")
                if _alt_ok:
                    chart_det = (
                        alt.Chart(df_det_g)
                        .mark_line(point=alt.OverlayMarkDef(filled=True, size=70), strokeWidth=2.6)
                        .encode(
                            x=alt.X("SEMANA_LBL:N", title="Semana", axis=alt.Axis(labelAngle=0)),
                            y=alt.Y("PRECIO:Q", title=f"Precio (S/ por {unidad_sel})", scale=alt.Scale(zero=False)),
                            color=alt.Color("PROVEEDOR:N", title="Proveedor", scale=alt.Scale(scheme="tableau10")),
                            tooltip=[
                                alt.Tooltip("SEMANA_LBL:N", title="Semana"),
                                alt.Tooltip("PROVEEDOR:N", title="Proveedor"),
                                alt.Tooltip("PRECIO:Q", title="Precio (S/)", format=".2f"),
                            ],
                        )
                        .properties(height=290)
                        .configure_view(strokeWidth=0)
                    )
                    st.altair_chart(chart_det, use_container_width=True)
                else:
                    piv_prov = df_det_g.pivot_table(index="SEMANA_LBL", columns="PROVEEDOR", values="PRECIO", aggfunc="mean").sort_index()
                    st.line_chart(piv_prov, use_container_width=True, height=290)
            else:
                df_chart = df_res.head(18).copy()
                df_chart["ETIQUETA"] = df_chart["INSUMO"] + " (" + df_chart["UNIDAD"] + ")"
                if _alt_ok:
                    color_scale = alt.Scale(
                        domain=["Subió", "Bajó", "Estable", "Base"],
                        range=["#dc2626", "#16a34a", "#64748b", "#1B6B3A"],
                    )
                    bars = (
                        alt.Chart(df_chart)
                        .mark_bar(cornerRadiusEnd=4, height=20)
                        .encode(
                            y=alt.Y("ETIQUETA:N", sort=df_chart["ETIQUETA"].tolist(), title=None),
                            x=alt.X("VAR_PCT:Q", title="Variación vs. semana anterior (%)"),
                            color=alt.Color("ESTADO_VAR:N", scale=color_scale, legend=alt.Legend(title="Estado", orient="top")),
                            tooltip=[
                                alt.Tooltip("INSUMO:N", title="Insumo"),
                                alt.Tooltip("UNIDAD:N", title="UM"),
                                alt.Tooltip("PROVEEDORES:N", title="Proveedores"),
                                alt.Tooltip("P_ANTERIOR:Q", title="P. Anterior", format=".2f"),
                                alt.Tooltip("P_ACTUAL:Q", title="P. Actual", format=".2f"),
                                alt.Tooltip("VAR_PCT:Q", title="Var %", format="+.2f"),
                            ],
                        )
                    )
                    zero_rule = alt.Chart(pd.DataFrame({"x": [0]})).mark_rule(color="#94a3b8", strokeDash=[3, 3]).encode(x="x:Q")
                    alto_bar = max(230, min(460, 48 + len(df_chart) * 26))
                    st.altair_chart((bars + zero_rule).properties(height=alto_bar).configure_view(strokeWidth=0), use_container_width=True)
                else:
                    st.bar_chart(df_chart.set_index("ETIQUETA")[["VAR_PCT"]], use_container_width=True, height=290)

            st.markdown("</div>", unsafe_allow_html=True)

            st.dataframe(
                df_res,
                use_container_width=True,
                hide_index=True,
                height=340,
                on_select="rerun",
                selection_mode="single-row",
                key=tbl_key,
                column_config={
                    "P_ANTERIOR": st.column_config.NumberColumn("P. Anterior", format="S/ %.2f"),
                    "P_ACTUAL": st.column_config.NumberColumn("P. Actual", format="S/ %.2f"),
                    "VAR_S": st.column_config.NumberColumn("Var (S/)", format="%+.2f"),
                    "VAR_PCT": st.column_config.NumberColumn("Var (%)", format="%+.2f%%"),
                    "SPREAD_PROV_PCT": st.column_config.NumberColumn("Brecha prov. (%)", format="%.1f%%"),
                    "N_SEM": None,
                    "ESTADO_VAR": None,
                },
            )

# 6. CONSULTAR FACTURA/COMPRA
elif modulo == "Consultar Factura/Compra":
    modo_actual = st.session_state.get("consulta_fc_modo")
    b1, b2, _ = st.columns([1.6, 1.6, 2.8])
    if b1.button(
        "Consultar Orden",
        type="primary" if modo_actual == "orden" else "secondary",
        use_container_width=True,
        key="btn_modo_cons_orden",
    ):
        st.session_state.consulta_fc_modo = "orden"
        st.rerun()
    if b2.button(
        "Consultar Factura",
        type="primary" if modo_actual == "factura" else "secondary",
        use_container_width=True,
        key="btn_modo_cons_factura",
    ):
        st.session_state.consulta_fc_modo = "factura"
        st.rerun()

    modo_cons = st.session_state.consulta_fc_modo
    cerrados_cons = _cached_cerrados()

    def _recolectar_adjuntos_orden(cod_orden: str) -> list[dict]:
        cod_u = _limpiar_txt_ui(cod_orden, "").upper()
        if not cod_u:
            return []
        archivos = []
        adj_map = st.session_state.get("adjuntos_por_orden") or {}
        for it in (adj_map.get(cod_u) or []):
            if isinstance(it, dict) and it.get("data") is not None:
                archivos.append({
                    "name": _limpiar_txt_ui(it.get("name"), f"{cod_u}_adjunto"),
                    "data": it.get("data"),
                    "type": _limpiar_txt_ui(it.get("type"), "application/octet-stream"),
                })
        fn_ev = getattr(db, "listar_evidencias_orden_bd", None)
        if callable(fn_ev):
            try:
                ev_list = fn_ev(cod_u) or []
                for idx_e, ev in enumerate(ev_list, start=1):
                    if isinstance(ev, dict) and ev.get("data") is not None:
                        archivos.append({
                            "name": _limpiar_txt_ui(ev.get("name") or ev.get("nombre"), f"{cod_u}_evidencia_{idx_e}"),
                            "data": ev.get("data"),
                            "type": _limpiar_txt_ui(ev.get("type") or ev.get("mime_type"), "application/octet-stream"),
                        })
            except Exception:
                pass
        return archivos

    def _render_resultado_consulta(cod_orden: str, filas_ord: list[dict], semana_lbl: str, fac_encontrada: str = ""):
        provs_ord = sorted({_limpiar_prov(f.get("PROVEEDOR")) for f in filas_ord if _limpiar_prov(f.get("PROVEEDOR"))})
        total_ord = sum(_parsear_monto_seguro(f.get("TOTAL"), 0.0) for f in filas_ord)

        st.markdown(
            f"<div style='background:#f8fafc;border:1px solid #d0d7de;border-left:4px solid #1B6B3A;"
            f"border-radius:8px;padding:12px 14px;margin:10px 0;'>"
            f"<div style='font-size:12px;font-weight:700;color:#1B6B3A;text-transform:uppercase;letter-spacing:0.4px;'>"
            f"Orden de pedido: {cod_orden}</div>"
            f"<div style='font-size:12.5px;color:#334155;margin-top:4px;'>"
            f"<b>Semana cerrada:</b> {semana_lbl} &nbsp;|&nbsp; "
            f"<b>Proveedor(es):</b> {', '.join(provs_ord) or '—'} &nbsp;|&nbsp; "
            f"<b>Ítems:</b> {len(filas_ord)} &nbsp;|&nbsp; "
            f"<b>Total:</b> {_fmt_soles(total_ord)}"
            f"{f' &nbsp;|&nbsp; <b>Factura:</b> {fac_encontrada}' if fac_encontrada else ''}"
            f"</div></div>",
            unsafe_allow_html=True,
        )

        _render_tabla_cerrados_visual(filas_ord)

        adjuntos = _recolectar_adjuntos_orden(cod_orden)
        st.markdown("**Archivos adjuntos**")
        if not adjuntos:
            st.caption("No hay archivos adjuntos registrados para esta orden.")
        else:
            cols_adj = st.columns(min(3, len(adjuntos)))
            for idx_a, adj in enumerate(adjuntos):
                raw_d = adj["data"]
                data_bytes = raw_d if isinstance(raw_d, (bytes, bytearray)) else base64.b64decode(str(raw_d))
                cols_adj[idx_a % len(cols_adj)].download_button(
                    f"📎 {adj['name']}",
                    data=data_bytes,
                    file_name=adj["name"],
                    mime=adj["type"],
                    use_container_width=True,
                    key=f"dl_cons_adj_{cod_orden}_{idx_a}_{adj['name']}",
                )

    if modo_cons == "factura":
        num_fac_q = st.text_input(
            "Número de factura",
            placeholder="Ej. F001-001234",
            key="txt_cons_factura_q",
        ).strip().upper()
        if num_fac_q:
            hallazgos = []
            for clave_c, paq in (cerrados_cons or {}).items():
                filas_c = paq.get("filas") or []
                por_orden = {}
                for f in filas_c:
                    fac_f = _limpiar_txt_ui(f.get("NÚMERO DE FACTURA"), "").upper()
                    if num_fac_q in fac_f:
                        cod_o = _obtener_orden(f) or "SIN ORDEN"
                        por_orden.setdefault(cod_o, []).append(f)
                for cod_o in por_orden:
                    filas_orden_completa = [
                        f for f in filas_c if (_obtener_orden(f) or "SIN ORDEN") == cod_o
                    ]
                    sem_txt = _limpiar_txt_ui(paq.get("clave") or clave_c, str(clave_c))
                    hallazgos.append((cod_o, filas_orden_completa, sem_txt))

            if not hallazgos:
                st.warning(f"No se encontró la factura **{num_fac_q}** en las semanas cerradas.")
            else:
                ordenes_halladas = ", ".join(sorted({h[0] for h in hallazgos}))
                st.success(f"La factura **{num_fac_q}** pertenece a la orden de pedido **{ordenes_halladas}**.")
                for cod_o, filas_o, sem_t in hallazgos:
                    _render_resultado_consulta(cod_o, filas_o, sem_t, fac_encontrada=num_fac_q)

    elif modo_cons == "orden":
        cod_ord_q = st.text_input(
            "Orden de pedido",
            placeholder="Ej. ORD-2027-1",
            key="txt_cons_orden_q",
        ).strip().upper()
        if cod_ord_q:
            hallazgos_o = []
            for clave_c, paq in (cerrados_cons or {}).items():
                filas_c = paq.get("filas") or []
                coincidentes = [
                    f for f in filas_c
                    if cod_ord_q == _obtener_orden(f) or (cod_ord_q in _obtener_orden(f) and _obtener_orden(f))
                ]
                if coincidentes:
                    cod_real = _obtener_orden(coincidentes[0]) or cod_ord_q
                    sem_txt = _limpiar_txt_ui(paq.get("clave") or clave_c, str(clave_c))
                    hallazgos_o.append((cod_real, coincidentes, sem_txt))

            if not hallazgos_o:
                st.warning(f"No se encontró la orden de pedido **{cod_ord_q}** en las semanas cerradas.")
            else:
                for cod_o, filas_o, sem_t in hallazgos_o:
                    _render_resultado_consulta(cod_o, filas_o, sem_t)
