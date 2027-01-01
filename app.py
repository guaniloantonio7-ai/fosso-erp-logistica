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

MODULOS = [
    "Orden de pedido",
    "Presupuestos",
    "Cuentas por pagar",
    "Cerrar presupuestos",
    "Control de precios",
]

RUBROS_EXONERADOS_IGV = {"verduras", "frutas"}

DEFAULT_OPERACIONES = [
    "ACP",
    "UNIFRUTTI",
    "ALAYA",
    "DANPER CHEPEN",
    "DANPER MUCHIK",
    "DANPER GRAU",
    "STI",
    "CARRANZA",
    "AGROLMOS",
    "FOOD BANK",
]

DEFAULT_PROVEEDORES = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "HALEMA",
    "HALEMA TRUX",
    "HALEMA CIX",
    "MOLINO",
    "PROLACNOR",
    "FRIGONOR",
    "SHUGUR",
    "YUGOCORP",
    "SANTA ISABEL",
    "BODE",
    "JOSAB",
    "SALDAÑA",
    "OVOFRESH",
    "SUPERAVE",
    "HUEVOS",
    "KALIDAD",
    "RAVINES ARROZ",
    "CHARLY",
    "INDUSTRIAS REGINA CHU S.A.C",
    "FOOD BANK",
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
st.session_state.setdefault("_ord_editor_nonce", 0)
st.session_state.setdefault("_pres_grid_nonce", 0)
st.session_state.setdefault("_pres_fecha_ref", str(date.today()))
st.session_state.setdefault("_ia_factura_abierta", False)
st.session_state.setdefault("_ia_factura_resumen", None)
st.session_state.setdefault("_ia_factura_error", "")
st.session_state.setdefault("_ia_factura_firma", "")


@st.cache_data(ttl=300, show_spinner=False)
def _cached_cerrados() -> dict[str, dict]:
    fn = getattr(db, "cargar_cerrados_bd", None)
    return fn() if callable(fn) else {}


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
    if val is None:
        return ""
    if isinstance(val, float) and math.isnan(val):
        return ""
    txt = re.sub(r"\s+", " ", str(val).strip().upper())
    if txt in {"", "NONE", "NAN", "NULL", "SIN PROVEEDOR"}:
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
    return str(row.get("INSUMO") or row.get("Insumo") or row.get("insumo") or "").strip().upper()


def _obtener_um(row: dict) -> str:
    return str(row.get("UNIDAD") or row.get("UM") or row.get("unidad") or "und").strip()


def _obtener_cant(row: dict) -> float:
    return float(row.get("CANTIDAD") if row.get("CANTIDAD") is not None else (row.get("CANT") or 0.0))


def _obtener_orden(row: dict) -> str:
    return str(
        row.get("ORDEN")
        or row.get("ORDEN DE PEDIDO")
        or row.get("codigo_orden")
        or row.get("ORDEN_ORIGEN")
        or ""
    ).strip().upper()


def _lista_proveedores() -> list[str]:
    maestros = getattr(db, "PROVEEDORES_MAESTROS", DEFAULT_PROVEEDORES)
    fn_verd = getattr(db, "obtener_proveedores_verduras", None)
    verduras = fn_verd() if callable(fn_verd) else []
    en_bd = _cached_proveedores_bd()
    base = (
        list(DEFAULT_PROVEEDORES)
        + list(maestros or [])
        + list(verduras or [])
        + list(en_bd or [])
        + list(st.session_state.proveedores_extra)
    )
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
        limpio = str(r or "").strip()
        if limpio and limpio not in out:
            out.append(limpio)
    return out


def _lista_operaciones() -> list[str]:
    base_db = getattr(db, "CENTROS_COSTO", DEFAULT_OPERACIONES)
    base = list(base_db or DEFAULT_OPERACIONES) + list(st.session_state.operaciones_extra)
    out = []
    for op in base:
        limpio = str(op or "").strip().upper()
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

    if any(k in txt for k in [
        "cocona", "platano", "plátano", "banana", "manzana", "pera", "naranja",
        "mandarina", "papaya", "piña", "pina", "mango", "uva", "fresa", "sandia",
        "sandía", "melon", "melón", "palta", "maracuya", "maracuyá", "limon", "limón",
        "chirimoya", "granadilla", "kiwi", "durazno", "tuna", "arandano", "arándano",
    ]):
        return _match_opt("Frutas")

    if any(k in txt for k in [
        "arveja", "camote", "cebolla", "repollo", "culantro", "espinaca", "lechuga",
        "pepinillo", "pimiento", "rabanito", "tomate", "zanahoria", "apio", "poro",
        "zapallo", "choclo", "maiz morado", "maíz morado", "brocoli", "brócoli",
        "coliflor", "berenjena", "vainita", "ajo", "kion", "jengibre", "beterraga",
        "nabo", "acelga", "albahaca", "hierba buena", "hierbabuena", "rocoto", "aji", "ají",
        "papa ", "papa", "yuca", "olluco", "oca", "mashua",
    ]):
        return _match_opt("Verduras")

    if any(k in txt for k in [
        "pollo", "gallina", "res ", "carne", "cerdo", "chancho", "churrasco",
        "panceta", "mondongo", "molleja", "higado", "hígado", "pavita", "pavo",
        "cordero", "cabrito", "pescado", "tilapia", "bonito", "jurel", "caballa",
        "langostino", "camaron", "camarón", "atun filete",
    ]):
        return _match_opt("Carnes")

    if any(k in txt for k in [
        "hot dog", "salchicha", "jamon", "jamón", "chorizo", "tocino", "mortadela", "cabano",
    ]):
        return _match_opt("Embutidos")

    if any(k in txt for k in [
        "leche", "queso", "yogurt", "mantequilla", "crema de leche", "natilla",
    ]):
        return _match_opt("Lácteos")

    if any(k in txt for k in [
        "arroz", "azucar", "azúcar", "aceite", "fideo", "tallarin", "tallarín",
        "lenteja", "frejol", "frijol", "garbanzo", "alverja", "arveja partida",
        "sal ", "sal x", "aji nomoto", "ajinomoto", "conserva", "atun", "atún",
        "galleta", "avena", "quinua", "chocolate para taza", "gelatina", "harina",
        "maicena", "vinagre", "sillao", "mayonesa", "mostaza", "ketchup", "mani", "maní",
    ]):
        return _match_opt("Abarrotes")

    if any(k in txt for k in [
        "lejia", "lejía", "detergente", "lavavajilla", "desinfectante", "trapeador",
        "escoba", "esponja", "bolsa", "taper", "envase", "servilleta", "papel higienico",
    ]):
        if any(d in txt for d in ["taper", "envase", "bolsa", "servilleta", "vaso", "plato"]):
            return _match_opt("Descartables")
        return _match_opt("Limpieza")

    pred = _predecir_rubro(insumo, proveedor)
    return _match_opt(pred)


def _mapa_historico_proveedores_insumo(op_preferida: str = "") -> dict[str, str]:
    mapa_global: dict[str, str] = {}
    mapa_op: dict[str, str] = {}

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
            op_f = str(f.get("OP") or "").strip().upper()
            mapa_global[ins] = prov
            if op_preferida and op_f == op_preferida.strip().upper():
                mapa_op[ins] = prov

    cerrados = _cached_cerrados()
    for clave in sorted(cerrados.keys()):
        _registrar((cerrados.get(clave) or {}).get("filas"))

    guardados = st.session_state.get("presupuestos_guardados_bd") or {}
    for k, filas in guardados.items():
        if k != "ACTIVO":
            _registrar(filas)

    merged = dict(mapa_global)
    merged.update(mapa_op)
    return merged


def _mapa_facturas_presupuesto() -> dict[str, str]:
    mapa: dict[str, list[str]] = {}
    guardados = st.session_state.get("presupuestos_guardados_bd") or {}
    for filas in guardados.values():
        if not isinstance(filas, list):
            continue
        for f in filas:
            cod = str(f.get("ORDEN") or "").strip().upper()
            fac = str(f.get("NÚMERO DE FACTURA") or "").strip().upper()
            if cod and fac:
                for p in re.split(r"[,;]+", fac):
                    p = p.strip()
                    if p and p not in mapa.setdefault(cod, []):
                        mapa[cod].append(p)
    return {k: ", ".join(v) for k, v in mapa.items()}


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
        cant_txt = (partes[2] if len(partes) >= 3 else "1").replace(",", ".")
        try:
            cantidad = round(float(re.sub(r"[^0-9.-]", "", cant_txt) or 1), 2)
        except ValueError:
            cantidad = 1.0
        filas.append({"INSUMO": insumo, "UNIDAD": unidad or "und", "CANTIDAD": cantidad, "PROVEEDOR": ""})
    return filas


def _normalizar_filas_borrador(df_or_rows) -> list[dict]:
    if isinstance(df_or_rows, pd.DataFrame):
        records = df_or_rows.to_dict("records")
    else:
        records = list(df_or_rows or [])
    out = []
    for r in records:
        ins = str(r.get("INSUMO") or "").strip().upper()
        if ins in {"NONE", "NAN"}:
            ins = ""
        und = str(r.get("UNIDAD") or "und").strip() or "und"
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
    filas = [
        {
            "SEL": False,
            "INSUMO": r["INSUMO"],
            "UNIDAD": r["UNIDAD"],
            "CANTIDAD": r["CANTIDAD"],
            "PROVEEDOR": r["PROVEEDOR"],
        }
        for r in _normalizar_filas_borrador(base_rows)
    ]

    state = st.session_state.get(editor_key)
    if isinstance(state, dict):
        edited = state.get("edited_rows") or {}
        added = state.get("added_rows") or []
        deleted = {int(i) for i in (state.get("deleted_rows") or [])}

        for idx_k, cambios in edited.items():
            idx = int(idx_k)
            if 0 <= idx < len(filas) and isinstance(cambios, dict):
                filas[idx].update(cambios)

        for row_add in added:
            if isinstance(row_add, dict):
                filas.append({
                    "SEL": bool(row_add.get("SEL", False)),
                    "INSUMO": str(row_add.get("INSUMO") or "").strip().upper(),
                    "UNIDAD": str(row_add.get("UNIDAD") or "und").strip() or "und",
                    "CANTIDAD": float(row_add.get("CANTIDAD") or 0.0),
                    "PROVEEDOR": _limpiar_prov(row_add.get("PROVEEDOR")),
                })

        if deleted:
            filas = [r for i, r in enumerate(filas) if i not in deleted]
    elif isinstance(df_actual, pd.DataFrame) and not df_actual.empty:
        filas = []
        for r in df_actual.to_dict("records"):
            filas.append({
                "SEL": bool(r.get("SEL", False)),
                "INSUMO": str(r.get("INSUMO") or "").strip().upper(),
                "UNIDAD": str(r.get("UNIDAD") or "und").strip() or "und",
                "CANTIDAD": float(r.get("CANTIDAD") or 0.0),
                "PROVEEDOR": _limpiar_prov(r.get("PROVEEDOR")),
            })

    limpias: list[dict] = []
    sel_indices: list[int] = []
    for r in filas:
        ins = str(r.get("INSUMO") or "").strip().upper()
        if ins in {"NONE", "NAN"}:
            ins = ""
        und = str(r.get("UNIDAD") or "und").strip() or "und"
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


def _analizar_factura_con_ia(imagen_bytes: bytes, mime_type: str, filas_ref: list[dict], proveedores_ref: list[str]) -> dict:
    api_key = ""
    if hasattr(st, "secrets"):
        api_key = str(st.secrets.get("GEMINI_API_KEY") or "").strip()
        if not api_key and "general" in st.secrets:
            api_key = str(st.secrets["general"].get("GEMINI_API_KEY") or "").strip()
    if not api_key:
        api_key = str(os.getenv("GEMINI_API_KEY") or "").strip()
    if not api_key:
        return {"error": "Falta GEMINI_API_KEY en secrets o variables de entorno."}

    modelos_disponibles: list[str] = []
    try:
        url_list = f"https://generativelanguage.googleapis.com/v1beta/models?key={api_key}"
        with urllib.request.urlopen(url_list, timeout=20) as resp:
            data_list = json.loads(resp.read().decode("utf-8"))
        for m in data_list.get("models") or []:
            metodos = m.get("supportedGenerationMethods") or []
            nombre = str(m.get("name") or "")
            if "generateContent" in metodos and "gemini" in nombre.lower():
                modelos_disponibles.append(nombre.replace("models/", "", 1))
    except urllib.error.HTTPError as exc:
        return {
            "error": (
                f"No se pudo listar modelos con tu API Key (HTTP {exc.code}: {exc.reason}). "
                "Verifica que la clave sea válida y tenga habilitada Generative Language API."
            )
        }
    except Exception as exc:
        return {"error": f"Error al consultar modelos disponibles: {exc}"}

    if not modelos_disponibles:
        return {"error": "Tu API Key no tiene modelos Gemini con soporte de generateContent."}

    modelos_texto_vision = [
        m for m in modelos_disponibles
        if "gemini" in m.lower()
        and not any(bad in m.lower() for bad in ("image", "audio", "tts", "live", "embedding", "veo", "imagen"))
    ]

    modelos_estables = [
        m for m in modelos_texto_vision
        if "flash" in m.lower() and "preview" not in m.lower() and "exp" not in m.lower()
    ]
    modelos_ordenados = sorted(
        modelos_estables or modelos_texto_vision or modelos_disponibles,
        key=lambda n: (
            0 if n == "gemini-2.5-flash" else (
                1 if "2.5-flash" in n else (
                    2 if n == "gemini-2.0-flash" else (
                        3 if "flash" in n.lower() else 4
                    )
                )
            ),
            n,
        ),
    )

    resumen_filas = [
        {
            "idx": i,
            "orden": str(f.get("ORDEN") or ""),
            "insumo": str(f.get("INSUMO") or ""),
            "unidad": str(f.get("UNIDAD") or ""),
            "cantidad": float(f.get("CANTIDAD") or 0.0),
        }
        for i, f in enumerate(filas_ref[:40])
    ]

    prompt = (
        "Analiza esta foto de factura o boleta comercial peruana (incluye logo o membrete del proveedor). "
        "Ten en cuenta que en tickets/facturas el descuento suele aparecer en la línea siguiente con '-' al inicio "
        "o al final (ej. '9.50-', '-9,50', 'DESCUENTO 9.50'). "
        "Devuelve SOLO un JSON válido (sin markdown) con esta estructura exacta:\n"
        '{"proveedor": "STRING", "numero_factura": "STRING", "items": ['
        '{"insumo_factura": "STRING", "precio_unitario": 0.0, "descuento": 0.0, "total_linea": 0.0}'
        "]}\n"
        "Reglas: 'descuento' siempre como número positivo (>= 0). Si hay descuento en el ítem, "
        "'total_linea' debe ser el importe neto final tras restar ese descuento (ej. 54.50 - 9.50 = 45.00). "
        f"Proveedores conocidos: {json.dumps(proveedores_ref[:60], ensure_ascii=False)}\n"
        f"Insumos del presupuesto actual para referencia: {json.dumps(resumen_filas, ensure_ascii=False)}\n"
        "Si un campo no es visible, usa '' o 0.0. Usa punto decimal."
    )

    b64_img = base64.b64encode(imagen_bytes).decode("utf-8")
    payload = {
        "contents": [{
            "parts": [
                {"text": prompt},
                {"inline_data": {"mime_type": mime_type or "image/jpeg", "data": b64_img}},
            ]
        }],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
    }

    ultimo_error = ""
    hubo_429 = False
    for idx_m, modelo in enumerate(modelos_ordenados[:3]):
        if idx_m > 0 and hubo_429:
            time.sleep(2.5)
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{modelo}:generateContent?key={api_key}"
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=90) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            texto = data["candidates"][0]["content"]["parts"][0]["text"]
            texto_limpio = re.sub(r"^```json\s*|\s*```$", "", texto.strip(), flags=re.IGNORECASE)
            parsed = json.loads(texto_limpio)
            return parsed if isinstance(parsed, dict) else {"error": "Respuesta IA inválida."}
        except urllib.error.HTTPError as exc:
            detalle = ""
            try:
                cuerpo = exc.read().decode("utf-8", errors="ignore")
                err_json = json.loads(cuerpo)
                detalle = str((err_json.get("error") or {}).get("message") or "")
            except Exception:
                detalle = ""
            if exc.code == 429:
                hubo_429 = True
            ultimo_error = f"{modelo}: HTTP {exc.code} ({exc.reason})" + (f" - {detalle[:160]}" if detalle else "")
            continue
        except TimeoutError as exc:
            ultimo_error = f"{modelo}: tiempo de espera agotado ({exc})"
            break
        except urllib.error.URLError as exc:
            ultimo_error = f"{modelo}: {exc.reason or exc}"
            if "timed out" in str(exc).lower():
                break
            continue
        except Exception as exc:
            return {"error": f"No se pudo interpretar el JSON de la factura: {exc}"}

    if hubo_429:
        return {
            "error": (
                f"Límite de cuota/solicitudes en Gemini (429). Espera 1 minuto o revisa facturación/cuota "
                f"de tu API Key en Google AI Studio. Detalle: {ultimo_error}"
            )
        }
    return {"error": f"No se pudo analizar con ningún modelo ({ultimo_error})."}


def _aplicar_factura_ia_a_filas(resultado_ia: dict, filas: list[dict], proveedores_opts: list[str]) -> tuple[list[dict], dict]:
    actualizadas = [dict(f) for f in filas]
    items_ia = resultado_ia.get("items") or []
    num_fac = str(resultado_ia.get("numero_factura") or "").strip().upper()
    prov_raw = _limpiar_prov(resultado_ia.get("proveedor"))

    prov_match = ""
    if prov_raw:
        prov_match = prov_raw
        candidatos = difflib.get_close_matches(prov_raw, proveedores_opts, n=1, cutoff=0.65)
        if candidatos:
            prov_match = candidatos[0]

    nombres_filas = [str(f.get("INSUMO") or "").strip().upper() for f in actualizadas]
    usados = set()
    matches = 0
    ordenes_tocadas = set()

    for it in items_ia:
        nom_ia = str(it.get("insumo_factura") or "").strip().upper()
        if not nom_ia:
            continue

        best_idx = -1
        best_ratio = 0.0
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

            cant = float(fila.get("CANTIDAD") or 0.0)
            prec_ia = abs(float(it.get("precio_unitario") or 0.0))
            desc_ia = abs(float(it.get("descuento") or 0.0))
            tot_ia = float(it.get("total_linea") or 0.0)

            if tot_ia < 0:
                tot_ia = abs(tot_ia)

            bruto_calc = round(cant * prec_ia, 2) if (cant > 0 and prec_ia > 0) else 0.0
            if prec_ia <= 0 and tot_ia > 0 and cant > 0:
                prec_ia = round((tot_ia + desc_ia) / cant, 2)
                bruto_calc = round(cant * prec_ia, 2)

            if tot_ia <= 0 and bruto_calc > 0:
                tot_ia = round(max(0.0, bruto_calc - desc_ia), 2)
            elif desc_ia > 0 and bruto_calc > 0 and abs(tot_ia - bruto_calc) < 0.02:
                tot_ia = round(max(0.0, bruto_calc - desc_ia), 2)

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

    return actualizadas, {
        "proveedor": prov_match,
        "numero_factura": num_fac,
        "matches": matches,
        "total_items_ia": len(items_ia),
        "ordenes": sorted(ordenes_tocadas),
    }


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
            img.height = 42
            img.width = 130
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A3:E3")
    ws["A3"] = "ORDEN DE PEDIDO - FOSSO"
    ws["A3"].font = Font(name="Calibri", size=14, bold=True, color="000000")
    ws["A3"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 24

    meta = [
        ("OP", op),
        ("FECHA PEDIDO", fecha_pedido),
        ("SEM", sem),
        ("OBSERVACIONES", observaciones or "—"),
    ]
    for i, (k, v) in enumerate(meta, start=4):
        ws[f"A{i}"] = k
        ws[f"A{i}"].font = Font(name="Calibri", size=10, bold=True, color="1B6B3A")
        ws[f"A{i}"].border = border
        ws.merge_cells(f"B{i}:E{i}")
        ws[f"B{i}"] = v
        ws[f"B{i}"].font = Font(name="Calibri", size=10)
        for col in ("B", "C", "D", "E"):
            ws[f"{col}{i}"].border = border

    headers = ["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]
    hdr_row = 9
    ws.row_dimensions[hdr_row].height = 22
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=hdr_row, column=idx, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = green_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    last_row = hdr_row
    for r_i, f in enumerate(filas, start=hdr_row + 1):
        last_row = r_i
        vals = [
            _limpiar_prov(f.get("PROVEEDOR")),
            _obtener_insumo(f),
            _obtener_um(f),
            _obtener_cant(f),
            str(f.get("OBSERVACIONES") or ""),
        ]
        fill = zebra_fill if r_i % 2 == 0 else None
        for c_i, val in enumerate(vals, start=1):
            cell = ws.cell(row=r_i, column=c_i, value=val)
            cell.font = Font(name="Calibri", size=10)
            cell.border = border
            if fill:
                cell.fill = fill
            if c_i == 3:
                cell.alignment = Alignment(horizontal="center")
            elif c_i == 4:
                cell.alignment = Alignment(horizontal="right")

    ws.auto_filter.ref = f"A{hdr_row}:E{max(hdr_row, last_row)}"

    widths = [22, 44, 14, 14, 26]
    for i, w in enumerate(widths, start=1):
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
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=18, rightMargin=18, topMargin=18, bottomMargin=18)
    styles = getSampleStyleSheet()
    elems = []

    titulo_p = Paragraph("<b>ORDEN DE PEDIDO - FOSSO</b>", styles["Title"])
    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            logo_img = RLImage(LOGO_PATH, width=115, height=38, kind="proportional")
            hdr_tbl = Table([[logo_img, titulo_p]], colWidths=[140, 660])
            hdr_tbl.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
            ]))
            elems.append(hdr_tbl)
        except Exception:
            elems.append(titulo_p)
    else:
        elems.append(titulo_p)

    elems.append(
        Paragraph(
            f"<b>OP:</b> {op} &nbsp;|&nbsp; <b>FECHA PEDIDO:</b> {fecha_pedido} &nbsp;|&nbsp; "
            f"<b>SEM:</b> {sem} &nbsp;|&nbsp; <b>OBSERVACIONES:</b> {observaciones}",
            styles["Normal"],
        )
    )
    elems.append(Spacer(1, 10))

    data = [["PROVEEDOR", "INSUMO", "UNIDAD", "CANTIDAD", "OBSERVACIONES"]]
    for f in filas:
        data.append([
            _limpiar_prov(f.get("PROVEEDOR")),
            _obtener_insumo(f),
            _obtener_um(f),
            f"{_obtener_cant(f):.2f}",
            str(f.get("OBSERVACIONES") or ""),
        ])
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

    ws_res = wb.active
    ws_res.title = "RESUMEN"
    headers = [
        "ORDEN", "FECHA PEDIDO", "FECHA PAGO", "SEM", "OP", "PROVEEDOR",
        "MONTO", "ESTADO", "SALDO PENDIENTE", "FACTURAS",
    ]
    ws_res.append(headers)
    for col_i in range(1, len(headers) + 1):
        c = ws_res.cell(row=1, column=col_i)
        c.fill = hdr_fill
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.border = border

    def _escribir_hoja(ws, sub_df: pd.DataFrame):
        if ws is not ws_res:
            ws.append(headers)
            for col_i in range(1, len(headers) + 1):
                c = ws.cell(row=1, column=col_i)
                c.fill = hdr_fill
                c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                c.border = border
        for _, r in sub_df.iterrows():
            cancelado = str(r.get("estado_pago") or "").upper() == "CANCELADO"
            monto = float(r.get("monto_total") or 0.0)
            saldo = 0.0 if cancelado else round(monto, 2)
            row_vals = [
                str(r.get("codigo_orden") or ""),
                str(r.get("fecha_pedido") or ""),
                str(r.get("fecha_pago") or "") if cancelado else "",
                str(r.get("sem") or ""),
                str(r.get("op") or ""),
                str(r.get("proveedor") or ""),
                round(monto, 2),
                "CANCELADO" if cancelado else "PENDIENTE",
                saldo,
                str(r.get("facturas_texto") or ""),
            ]
            ws.append(row_vals)
            curr_r = ws.max_row
            for c_i in range(1, len(row_vals) + 1):
                cell = ws.cell(row=curr_r, column=c_i)
                cell.font = Font(name="Calibri", size=9.5)
                cell.border = border
                if c_i in (7, 9):
                    cell.number_format = '"S/ "#,##0.00'
                if c_i == 8:
                    cell.fill = ok_fill if cancelado else pend_fill

    if not df_cxp.empty:
        _escribir_hoja(ws_res, df_cxp)
        for prov in sorted({str(p).strip().upper() for p in df_cxp["proveedor"].dropna() if str(p).strip()}):
            safe_title = re.sub(r"[\\/*?:\[\]]", "_", prov)[:31] or "PROV"
            ws_p = wb.create_sheet(title=safe_title)
            _escribir_hoja(ws_p, df_cxp[df_cxp["proveedor"].astype(str).str.upper() == prov])

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _generar_excel_reporte_presupuesto(filas: list[dict], anio: str, sem: str, op: str) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ReportePresupuestos"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    green_fill = PatternFill("solid", fgColor="1B6B3A")
    red_fill = PatternFill("solid", fgColor="C0392B")
    blue_fill = PatternFill("solid", fgColor="00B0F0")

    if LOGO_PATH and os.path.exists(LOGO_PATH):
        try:
            img = XLImage(LOGO_PATH)
            img.height = 40
            img.width = 120
            ws.add_image(img, "A1")
        except Exception:
            pass

    ws.merge_cells("A4:Q4")
    ws["A4"] = "Reporte de presupuestos - FOSSO"
    ws["A4"].font = Font(name="Calibri", size=13, bold=True)
    ws["A4"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A5:Q5")
    ws["A5"] = f"AÑO: {anio} | SEM: {sem} | OP: {op} | PROVEEDOR: Todos | RUBRO: Todos"
    ws["A5"].font = Font(name="Calibri", size=9, italic=True, color="555555")

    headers = [
        ("AÑO", green_fill), ("SEM", green_fill), ("OP", green_fill), ("ORDEN", green_fill),
        ("PROVEEDOR", red_fill), ("RUBRO", red_fill), ("Insumo", red_fill),
        ("UM", red_fill), ("CANT", red_fill), ("PRECIO SIN IGV", red_fill),
        ("PRECIO", red_fill), ("DESCUENTO", red_fill), ("TOTAL", red_fill),
        ("NÚMERO DE FACTURA", red_fill), ("ESTADO PAGO", green_fill),
        ("MÉTODO PAGO", green_fill), ("EERR", green_fill),
    ]
    hdr_row = 7
    ws.row_dimensions[hdr_row].height = 22
    for i, (h, fill) in enumerate(headers, start=1):
        c = ws.cell(row=hdr_row, column=i, value=h)
        c.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    fn_eerr = getattr(db, "obtener_eerr", None)
    for idx, f in enumerate(filas, start=hdr_row + 1):
        rub = str(f.get("RUBRO") or "Insumos menores")
        cant = _obtener_cant(f)
        prec = float(f.get("PRECIO") or 0.0)
        desc = float(f.get("DESCUENTO") or 0.0)
        est = str(f.get("ESTADO PAGO") or ("Cancelado" if f.get("CANCELADO") else "Pendiente")).replace("🟢 ", "").replace("🔴 ", "")
        eerr = str(f.get("EERR") or (fn_eerr(rub) if callable(fn_eerr) else "Costo de ventas - Materia prima"))

        prec_sin_formula = f'=IF(OR(LOWER(F{idx})="verduras",LOWER(F{idx})="frutas"),K{idx},ROUND(K{idx}/1.18,2))'
        tot_formula = f"=ROUND((I{idx}*K{idx})-L{idx},2)"

        vals = [
            str(f.get("AÑO") or anio),
            str(f.get("SEM") or sem),
            str(f.get("OP") or op),
            _obtener_orden(f),
            str(f.get("PROVEEDOR") or ""),
            rub,
            _obtener_insumo(f),
            _obtener_um(f),
            cant,
            prec_sin_formula,
            prec,
            desc,
            tot_formula,
            str(f.get("NÚMERO DE FACTURA") or ""),
            est,
            str(f.get("MÉTODO PAGO") or ""),
            eerr,
        ]
        for c_i, val in enumerate(vals, start=1):
            cell = ws.cell(row=idx, column=c_i, value=val)
            cell.font = Font(name="Calibri", size=9)
            cell.border = border
            if c_i in (10, 11, 12, 13):
                cell.number_format = '"S/ "#,##0.00'
            if c_i == 13:
                cell.fill = blue_fill
                cell.font = Font(name="Calibri", size=9, bold=True)

    widths = [7, 6, 12, 15, 18, 14, 30, 8, 9, 14, 12, 12, 14, 18, 13, 16, 26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.auto_filter.ref = f"A{hdr_row}:Q{max(hdr_row, hdr_row + len(filas))}"

    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


def _generar_pdf_reporte_presupuesto(filas: list[dict], anio: str, sem: str, op: str) -> bytes | None:
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except Exception:
        return None

    bio = io.BytesIO()
    doc = SimpleDocTemplate(bio, pagesize=landscape(A4), leftMargin=18, rightMargin=18, topMargin=18, bottomMargin=18)
    styles = getSampleStyleSheet()
    elems = [
        Paragraph("<b>Reporte de presupuestos - FOSSO</b>", styles["Title"]),
        Paragraph(f"AÑO: {anio} | SEM: {sem} | OP: {op}", styles["Normal"]),
        Spacer(1, 10),
    ]
    data = [["ORDEN", "PROVEEDOR", "RUBRO", "INSUMO", "UM", "CANT", "PRECIO", "TOTAL", "FACTURA", "ESTADO"]]
    for f in filas:
        data.append([
            _obtener_orden(f),
            str(f.get("PROVEEDOR") or ""),
            str(f.get("RUBRO") or ""),
            _obtener_insumo(f)[:26],
            _obtener_um(f),
            f"{_obtener_cant(f):.2f}",
            f"{float(f.get('PRECIO') or 0.0):.2f}",
            f"{float(f.get('TOTAL') or 0.0):.2f}",
            str(f.get("NÚMERO DE FACTURA") or ""),
            str(f.get("ESTADO PAGO") or "Pendiente").replace("🟢 ", "").replace("🔴 ", ""),
        ])
    t = Table(data, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B6B3A")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 7.2),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F7F4")]),
    ]))
    elems.append(t)
    doc.build(elems)
    return bio.getvalue()


def _sincronizar_ordenes_y_cuentas(filas_pres: list[dict], anio_def: str = "2026") -> list[dict]:
    grupos: dict[tuple[str, str, str, str], list[dict]] = {}
    for f in filas_pres:
        op = str(f.get("OP") or "ACP").strip().upper()
        sem = _norm_sem(f.get("SEM")) or "0"
        prov = _limpiar_prov(f.get("PROVEEDOR"))
        anio = str(f.get("AÑO") or anio_def).strip()
        grupos.setdefault((anio, op, sem, prov), []).append(f)

    codigos_activos = set()
    filas_actualizadas = []
    ordenes_map = dict(st.session_state.ordenes_en_curso)

    fn_gen = getattr(db, "generar_siguiente_codigo_orden", None)
    fn_reg = getattr(db, "registrar_orden_pedido_erp", None)
    fn_limp = getattr(db, "limpiar_ordenes_vacias_bd", None)
    fn_sync_cxp = getattr(db, "sincronizar_cuentas_desde_filas_bd", None)

    for (anio, op, sem, prov), items in grupos.items():
        clave_grupo = f"{anio}|{op}|{sem}|{prov}"
        cod_orden = None
        for k, v in ordenes_map.items():
            if v.get("clave_grupo") == clave_grupo:
                cod_orden = k
                break
        if not cod_orden:
            cod_orden = fn_gen(anio) if callable(fn_gen) else f"ORD-{anio}-1"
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
        if callable(fn_reg):
            fn_reg(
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
            copia.pop("ORDEN_ORIGEN", None)
            filas_actualizadas.append(copia)

    st.session_state.ordenes_en_curso = ordenes_map
    if callable(fn_limp):
        fn_limp(codigos_activos)
    if callable(fn_sync_cxp):
        fn_sync_cxp(filas_actualizadas, anio_def=anio_def)
    _limpiar_cache_bd()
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


if not st.session_state.entro_erp:
    login_ui.render_auth_screen(LOGO_PATH, auth, db)
    st.stop()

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
            limpio = nuevo_rub.strip()
            if limpio and limpio not in st.session_state.rubros_extra:
                st.session_state.rubros_extra.append(limpio)
                st.toast(f"Rubro {limpio} agregado.", icon="🟢")

    with st.expander("Agregar Operacion"):
        nueva_op = st.text_input("Nombre operación (OP)", key="txt_nueva_op_global")
        if st.button("Guardar operación", use_container_width=True):
            limpio = nueva_op.strip().upper()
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
    anio_ord = c1.selectbox("Año", ["2026", "2027", "2028"], key="ord_anio")
    op_ord = c2.selectbox("OP / Operación", operaciones_opts, key="ord_op")
    sem_ord = _norm_sem(c3.text_input("SEM (solo N°)", value="50", key="ord_sem")) or "0"
    fecha_ord = c4.date_input("Fecha pedido", value=date.today(), key="ord_fecha")

    st.subheader("CREAR ORDEN DE PEDIDO")
    txt_pega = st.text_area(
        "insertar datos",
        height=110,
        placeholder="Arroz superior\tbolsa\t10\nCamote morado\tkg\t120",
        key="txt_pega_ord",
    )
    if st.button("Subir", type="primary"):
        nuevas = _parsear_copia_pega_orden(txt_pega)
        base_actual = _normalizar_filas_borrador(st.session_state.borrador_orden_items)
        st.session_state.borrador_orden_items = base_actual + nuevas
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
            base_actual.append({
                "INSUMO": ins_m.strip().upper(),
                "UNIDAD": (und_m.strip() or "und").upper(),
                "CANTIDAD": float(cnt_m),
                "PROVEEDOR": "",
            })
            st.session_state.borrador_orden_items = base_actual
            st.session_state["_ord_editor_nonce"] += 1
            st.rerun()

    @st.fragment
    def _render_bloque_orden():
        editor_key = f"editor_orden_secuencial_{st.session_state['_ord_editor_nonce']}"
        base_rows = _normalizar_filas_borrador(st.session_state.borrador_orden_items)
        df_ord_base = pd.DataFrame(
            [
                {
                    "SEL": False,
                    "INSUMO": r["INSUMO"],
                    "UNIDAD": r["UNIDAD"],
                    "CANTIDAD": r["CANTIDAD"],
                    "PROVEEDOR": r["PROVEEDOR"],
                }
                for r in base_rows
            ],
            columns=["SEL", "INSUMO", "UNIDAD", "CANTIDAD", "PROVEEDOR"],
        )

        df_ord_actual = st.data_editor(
            df_ord_base,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            height=460,
            column_config={
                "SEL": st.column_config.CheckboxColumn("Sel.", default=False, width="small"),
                "INSUMO": st.column_config.TextColumn("INSUMO", width="large"),
                "UNIDAD": st.column_config.TextColumn("UNIDAD", width="small"),
                "CANTIDAD": st.column_config.NumberColumn("CANTIDAD", step=0.5, width="small"),
                "PROVEEDOR": st.column_config.SelectboxColumn(
                    "PROVEEDOR",
                    options=[""] + proveedores_opts,
                    width="medium",
                ),
            },
            key=editor_key,
        )

        filas_edit, sel_indices = _fusionar_estado_editor_orden(base_rows, df_ord_actual, editor_key)

        st.subheader("PROVEEDORES")
        p1, p2, p3 = st.columns([1.8, 2.2, 1.4], vertical_alignment="bottom")

        if p1.button("Asignar proveedor automáticamente", use_container_width=True, key="btn_auto_prov_ord"):
            hist = _mapa_historico_proveedores_insumo(op_preferida=str(op_ord))
            asignados = 0
            nuevos = 0
            for fila in filas_edit:
                ins = fila.get("INSUMO", "")
                if not ins:
                    continue
                if ins in hist:
                    fila["PROVEEDOR"] = hist[ins]
                    asignados += 1
                elif not fila.get("PROVEEDOR"):
                    nuevos += 1
            st.session_state.borrador_orden_items = filas_edit
            st.session_state["_ord_editor_nonce"] += 1
            st.toast(f"Auto-asignados: {asignados} | Nuevos sin proveedor: {nuevos}", icon="🟢")
            st.rerun(scope="fragment")

        prov_sel = p2.selectbox("Aplicar a (proveedor)", [""] + proveedores_opts, key="sel_prov_manual_ord")
        solo_vacios = p3.checkbox("Solo espacios en blanco", value=True, key="chk_solo_vacios_ord")

        ap_col1, ap_col2 = st.columns([1.8, 3.6], vertical_alignment="center")
        if ap_col1.button(
            f"Aplicar a selección ({len(sel_indices)})",
            type="primary",
            disabled=(not prov_sel or not sel_indices),
            key="btn_aplicar_sel_prov_ord",
            use_container_width=True,
        ):
            prov_limpio = _limpiar_prov(prov_sel)
            aplicados = 0
            for idx in sel_indices:
                if 0 <= idx < len(filas_edit):
                    if not solo_vacios or not _limpiar_prov(filas_edit[idx].get("PROVEEDOR")):
                        filas_edit[idx]["PROVEEDOR"] = prov_limpio
                        aplicados += 1
            st.session_state.borrador_orden_items = filas_edit
            st.session_state["_ord_editor_nonce"] += 1
            st.toast(f"Proveedor {prov_limpio} aplicado a {aplicados} fila(s).", icon="🟢")
            st.rerun(scope="fragment")
        ap_col2.caption(f"Seleccionados: **{len(sel_indices)}** fila(s). Marca los checks y haz clic en *Aplicar a selección*.")

        filas_validas = [r for r in filas_edit if r.get("INSUMO")]
        resumen_bloques = {}
        for r in filas_validas:
            p = _limpiar_prov(r.get("PROVEEDOR")) or "SIN PROVEEDOR"
            resumen_bloques[p] = resumen_bloques.get(p, 0) + 1
        if resumen_bloques:
            st.caption(
                "BLOQUES DETECTADOS: "
                + ", ".join(f"{k}: {v} ÍTEM(S)" for k, v in resumen_bloques.items())
            )

        b_col1, b_col2 = st.columns([1.4, 3.6], vertical_alignment="center")
        if b_col1.button("LIMPIAR BORRADOR", use_container_width=True):
            st.session_state.borrador_orden_items = []
            st.session_state["_ord_editor_nonce"] += 1
            st.rerun(scope="fragment")

        if b_col2.button("SIGUIENTE → ENVIAR A PRESUPUESTOS", type="primary", use_container_width=True, disabled=(not filas_validas)):
            filas_pres = []
            for r in filas_validas:
                prov = _limpiar_prov(r.get("PROVEEDOR"))
                ins = r["INSUMO"]
                rub_pred = _clasificar_rubro_inteligente(ins, prov, rubros_opts)
                filas_pres.append({
                    "AÑO": anio_ord,
                    "OP": op_ord,
                    "SEM": sem_ord,
                    "FECHA_PEDIDO": str(fecha_ord),
                    "ORDEN": "",
                    "PROVEEDOR": prov,
                    "RUBRO": rub_pred,
                    "INSUMO": ins,
                    "UNIDAD": r["UNIDAD"],
                    "CANTIDAD": float(r["CANTIDAD"]),
                    "PRECIO": 0.0,
                    "DESCUENTO": 0.0,
                    "TOTAL": 0.0,
                    "TOTAL_MANUAL": False,
                    "COSTO SIN IGV": 0.0,
                    "NÚMERO DE FACTURA": "",
                    "CANCELADO": False,
                    "ESTADO PAGO": "🔴 Pendiente",
                    "MÉTODO PAGO": "",
                    "OBSERVACIONES": "",
                })
            filas_sinc = _sincronizar_ordenes_y_cuentas(filas_pres, anio_def=anio_ord)
            st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
            st.session_state["_pres_fecha_ref"] = str(fecha_ord)
            st.session_state["_pres_grid_nonce"] += 1
            st.session_state["_adj_bd_checked_sig"] = ""
            st.session_state.borrador_orden_items = []
            st.session_state["_ord_editor_nonce"] += 1
            st.session_state.modulo_activo = "Presupuestos"
            st.session_state.pendiente_modulo = "Presupuestos"
            st.rerun()

        d_col1, d_col2 = st.columns(2, vertical_alignment="center")
        xl_ord_bytes = _generar_excel_orden_pedido(filas_validas, op_ord, sem_ord, str(fecha_ord))
        d_col1.download_button(
            "📥 Descargar Excel (.xlsx)",
            data=xl_ord_bytes,
            file_name=f"Orden_Pedido_{op_ord}_Sem{sem_ord}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            disabled=(not filas_validas),
        )

        pdf_ord_bytes = _generar_pdf_orden_pedido(filas_validas, op_ord, sem_ord, str(fecha_ord))
        if pdf_ord_bytes:
            d_col2.download_button(
                "📄 Descargar PDF (.pdf)",
                data=pdf_ord_bytes,
                file_name=f"Orden_Pedido_{op_ord}_Sem{sem_ord}.pdf",
                mime="application/pdf",
                use_container_width=True,
                disabled=(not filas_validas),
            )
        else:
            d_col2.button("📄 PDF no disponible", use_container_width=True, disabled=True)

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
                if val is None or val == "":
                    return default
                if isinstance(val, (int, float)):
                    return 0.0 if math.isnan(val) else float(val)
                txt = str(val).replace("S/", "").replace(" ", "").strip()
                if "," in txt and "." in txt:
                    txt = txt.replace(".", "").replace(",", ".")
                elif "," in txt:
                    txt = txt.replace(",", ".")
                try:
                    n = float(txt)
                    return 0.0 if math.isnan(n) else n
                except ValueError:
                    return default

            def _norm_fila_pres(r: dict) -> dict:
                prov_raw = r.get("PROVEEDOR")
                prov_limpio = (
                    ""
                    if str(prov_raw or "").strip().upper() in {"", "NONE", "NAN", "NULL", "SIN PROVEEDOR"}
                    else _limpiar_prov(prov_raw)
                )
                ins = str(r.get("INSUMO") or "").strip().upper()
                rub_actual = str(r.get("RUBRO") or "").strip()
                if not rub_actual or rub_actual.lower() == "insumos menores":
                    rub_actual = _clasificar_rubro_inteligente(ins, prov_limpio, rubros_opts)

                cant = round(_num_seguro(r.get("CANTIDAD"), 0.0), 2)
                prec = round(_num_seguro(r.get("PRECIO"), 0.0), 2)
                desc = round(abs(_num_seguro(r.get("DESCUENTO"), 0.0)), 2)
                manual_total = bool(r.get("TOTAL_MANUAL", False))

                if manual_total and r.get("TOTAL") not in (None, ""):
                    tot = round(_num_seguro(r.get("TOTAL"), 0.0), 2)
                    if cant > 0:
                        prec = round((tot + desc) / cant, 2)
                else:
                    tot = round((cant * prec) - desc, 2)

                sin_igv = _calc_sin_igv(tot, rub_actual)
                est_raw = str(r.get("ESTADO PAGO") or r.get("ESTADO") or ("Cancelado" if r.get("CANCELADO") else "Pendiente"))
                cancelado = _parse_cancelado(est_raw, fallback=bool(r.get("CANCELADO", False)))

                return {
                    "ORDEN": str(r.get("ORDEN") or "").strip().upper(),
                    "AÑO": str(r.get("AÑO") or "2026").strip(),
                    "OP": str(r.get("OP") or "ACP").strip().upper(),
                    "SEM": _norm_sem(r.get("SEM")) or "0",
                    "FECHA_PEDIDO": str(r.get("FECHA_PEDIDO") or fallback_fecha),
                    "PROVEEDOR": prov_limpio,
                    "RUBRO": rub_actual,
                    "INSUMO": ins,
                    "UNIDAD": str(r.get("UNIDAD") or "und").strip() or "und",
                    "CANTIDAD": cant,
                    "PRECIO": prec,
                    "DESCUENTO": desc,
                    "TOTAL": tot,
                    "TOTAL_MANUAL": manual_total,
                    "COSTO SIN IGV": sin_igv,
                    "NÚMERO DE FACTURA": str(r.get("NÚMERO DE FACTURA") or "").strip().upper(),
                    "CANCELADO": cancelado,
                    "ESTADO PAGO": "🟢 Cancelado" if cancelado else "🔴 Pendiente",
                    "MÉTODO PAGO": str(r.get("MÉTODO PAGO") or "").strip(),
                    "OBSERVACIONES": str(r.get("OBSERVACIONES") or "").strip(),
                }

            filas_norm = [_norm_fila_pres(r) for r in filas_activas]

            ops_hdr = sorted({str(f.get("OP") or "").strip() for f in filas_norm if f.get("OP")})
            sems_hdr = sorted({str(f.get("SEM") or "").strip() for f in filas_norm if f.get("SEM")})
            anios_hdr = sorted({str(f.get("AÑO") or "").strip() for f in filas_norm if f.get("AÑO")})
            st.markdown(
                f"<div style='background:#f2f7f4;border-left:4px solid #1B6B3A;padding:8px 12px;border-radius:4px;margin-bottom:8px;'>"
                f"<b>Editando presupuesto:</b> OP <b>{', '.join(ops_hdr) or '—'}</b> · "
                f"Semana <b>{', '.join(sems_hdr) or '—'}</b> · Año <b>{', '.join(anios_hdr) or '2026'}</b></div>",
                unsafe_allow_html=True,
            )

            sin_precio_ord = sorted({
                str(f.get("ORDEN") or "")
                for f in filas_norm
                if _num_seguro(f.get("PRECIO"), 0.0) <= 0
            })
            if sin_precio_ord:
                st.warning(f"Aviso: **{len(sin_precio_ord)}** orden(es) sin precio aún → {', '.join(sin_precio_ord)}")
            else:
                st.success("Todas las órdenes tienen precio unitario asignado.")

            ords_norm_sorted = tuple(sorted({f["ORDEN"] for f in filas_norm if f.get("ORDEN")}))
            sig_adj = "|".join(ords_norm_sorted)
            adjuntos_set = {
                str(x).strip().upper()
                for x in (st.session_state.get("ordenes_con_adjuntos") or [])
                if str(x).strip()
            }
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
                    rows=filas_norm,
                    exonerados=list(RUBROS_EXONERADOS_IGV),
                    proveedores=proveedores_opts,
                    rubros=rubros_opts,
                    metodos=metodos_opts,
                    adjuntos_ordenes=sorted(adjuntos_set),
                    render_id=st.session_state.get("_pres_grid_nonce", 0),
                    key=grid_key,
                )
                if isinstance(res_grid, dict) and res_grid.get("__action") == "clear_attachments":
                    ord_clr = str(res_grid.get("orden") or "").strip().upper()
                    if ord_clr:
                        st.session_state["ordenes_con_adjuntos"] = [
                            x for x in (st.session_state.get("ordenes_con_adjuntos") or [])
                            if str(x).strip().upper() != ord_clr
                        ]
                        adj_map = dict(st.session_state.get("adjuntos_por_orden") or {})
                        adj_map.pop(ord_clr, None)
                        st.session_state["adjuntos_por_orden"] = adj_map
                        fn_del_ev = getattr(db, "eliminar_evidencias_orden_bd", None)
                        if callable(fn_del_ev):
                            try:
                                fn_del_ev(ord_clr)
                            except Exception:
                                pass
                        st.session_state["_adj_up_nonce"] = st.session_state.get("_adj_up_nonce", 0) + 1
                        st.session_state["_pres_grid_nonce"] = st.session_state.get("_pres_grid_nonce", 0) + 1
                        st.toast(f"Adjuntos eliminados de {ord_clr}.", icon="🗑️")
                        st.rerun()
                    filas_recalc = filas_norm
                elif isinstance(res_grid, dict) and res_grid.get("__action") == "add_row":
                    base_rows = res_grid.get("rows") if isinstance(res_grid.get("rows"), list) else filas_norm
                    filas_base = [_norm_fila_pres(r) for r in base_rows]
                    ref = filas_base[-1] if filas_base else {}
                    nueva_fila = _norm_fila_pres({
                        "ORDEN": ref.get("ORDEN") or "",
                        "AÑO": ref.get("AÑO") or "2026",
                        "OP": ref.get("OP") or "ACP",
                        "SEM": ref.get("SEM") or "0",
                        "FECHA_PEDIDO": ref.get("FECHA_PEDIDO") or fallback_fecha,
                        "PROVEEDOR": ref.get("PROVEEDOR") or "",
                        "RUBRO": ref.get("RUBRO") or "Abarrotes",
                        "INSUMO": "",
                        "UNIDAD": ref.get("UNIDAD") or "UND",
                        "CANTIDAD": 0.0,
                        "PRECIO": 0.0,
                        "DESCUENTO": 0.0,
                        "TOTAL": 0.0,
                        "TOTAL_MANUAL": False,
                        "COSTO SIN IGV": 0.0,
                        "NÚMERO DE FACTURA": ref.get("NÚMERO DE FACTURA") or "",
                        "CANCELADO": False,
                        "ESTADO PAGO": "🔴 Pendiente",
                        "MÉTODO PAGO": ref.get("MÉTODO PAGO") or "",
                        "OBSERVACIONES": "",
                    })
                    filas_base.append(nueva_fila)
                    st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_base
                    st.session_state["_pres_grid_nonce"] = st.session_state.get("_pres_grid_nonce", 0) + 1
                    st.rerun()
                elif isinstance(res_grid, list):
                    if len(res_grid) == 0 and len(filas_norm) > 0:
                        st.session_state.presupuestos_guardados_bd["ACTIVO"] = []
                        filas_recalc = []
                    else:
                        filas_recalc = []
                        for r in res_grid:
                            merged = dict(r)
                            if "CANCELADO" in merged:
                                c_flag = bool(merged["CANCELADO"])
                                merged["CANCELADO"] = c_flag
                                merged["ESTADO PAGO"] = "🟢 Cancelado" if c_flag else "🔴 Pendiente"
                            elif "ESTADO PAGO" in merged:
                                c_flag = _parse_cancelado(merged["ESTADO PAGO"], fallback=False)
                                merged["CANCELADO"] = c_flag
                                merged["ESTADO PAGO"] = "🟢 Cancelado" if c_flag else "🔴 Pendiente"
                            if "MÉTODO PAGO" in merged:
                                merged["MÉTODO PAGO"] = str(merged["MÉTODO PAGO"] or "").strip()
                            filas_recalc.append(_norm_fila_pres(merged))
                        if filas_recalc != filas_norm:
                            st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_recalc
                else:
                    filas_recalc = filas_norm
            else:
                if st.button("+ Agregar fila", key="btn_add_row_fallback"):
                    ref = filas_norm[-1] if filas_norm else {}
                    filas_norm.append(_norm_fila_pres({
                        "ORDEN": ref.get("ORDEN") or "",
                        "AÑO": ref.get("AÑO") or "2026",
                        "OP": ref.get("OP") or "ACP",
                        "SEM": ref.get("SEM") or "0",
                        "FECHA_PEDIDO": ref.get("FECHA_PEDIDO") or fallback_fecha,
                        "PROVEEDOR": ref.get("PROVEEDOR") or "",
                        "RUBRO": ref.get("RUBRO") or "Abarrotes",
                        "INSUMO": "",
                        "UNIDAD": ref.get("UNIDAD") or "UND",
                        "CANTIDAD": 0.0,
                        "PRECIO": 0.0,
                        "DESCUENTO": 0.0,
                        "TOTAL": 0.0,
                        "NÚMERO DE FACTURA": ref.get("NÚMERO DE FACTURA") or "",
                    }))
                    st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_norm
                    st.rerun()
                cols_show = [
                    "ORDEN", "PROVEEDOR", "RUBRO", "INSUMO", "UNIDAD",
                    "CANTIDAD", "PRECIO", "DESCUENTO", "TOTAL", "COSTO SIN IGV",
                    "NÚMERO DE FACTURA", "ESTADO PAGO", "MÉTODO PAGO", "OBSERVACIONES",
                ]
                df_base = pd.DataFrame(filas_norm)[cols_show]
                edit_fb = st.data_editor(
                    df_base,
                    num_rows="dynamic",
                    use_container_width=True,
                    hide_index=True,
                    height=460,
                    key="editor_presupuestos_fallback",
                )
                filas_recalc = [_norm_fila_pres(r) for r in edit_fb.to_dict("records")]

            por_rubro: dict[str, float] = {}
            for f in filas_recalc:
                rb = str(f.get("RUBRO") or "Sin rubro").strip()
                por_rubro[rb] = round(por_rubro.get(rb, 0.0) + _num_seguro(f.get("TOTAL"), 0.0), 2)

            chips_rubro = " ".join(
                f"<span style='background:#eef6f0;color:#1b6b3a;border:1px solid #cfe3d5;border-radius:12px;padding:3px 10px;font-size:12px;'>"
                f"<b>{rb}:</b> {_fmt_soles(mt)}</span>"
                for rb, mt in sorted(por_rubro.items(), key=lambda x: -x[1])
            )
            st.markdown(f"<div style='display:flex;flex-wrap:wrap;gap:6px;margin:8px 0 12px 0;'>{chips_rubro}</div>", unsafe_allow_html=True)

            if st.button("Analizar factura", key="btn_abrir_analizar_factura"):
                st.session_state["_ia_factura_abierta"] = not st.session_state["_ia_factura_abierta"]

            if st.session_state["_ia_factura_abierta"]:
                with st.container(border=True):
                    foto_fac = st.file_uploader(
                        "Sube la foto de la factura física",
                        type=["jpg", "jpeg", "png", "webp"],
                        key="up_foto_factura_ia",
                    )

                    if foto_fac is None:
                        st.session_state["_ia_factura_resumen"] = None
                        st.session_state["_ia_factura_error"] = ""
                        st.session_state["_ia_factura_firma"] = ""
                    else:
                        firma_actual = f"{foto_fac.name}:{foto_fac.size}"
                        if firma_actual != st.session_state.get("_ia_factura_firma"):
                            st.session_state["_ia_factura_resumen"] = None
                            st.session_state["_ia_factura_error"] = ""
                            st.session_state["_ia_factura_firma"] = firma_actual

                    if foto_fac is not None and st.button("Procesar imagen con IA", type="primary", key="btn_ejecutar_ia_factura"):
                        st.session_state["_ia_factura_error"] = ""
                        st.session_state["_ia_factura_resumen"] = None
                        with st.spinner("Analizando factura, proveedor e insumos..."):
                            res_ia = _analizar_factura_con_ia(
                                foto_fac.getvalue(),
                                foto_fac.type or "image/jpeg",
                                filas_recalc,
                                proveedores_opts,
                            )
                        if "error" in res_ia:
                            st.session_state["_ia_factura_error"] = res_ia["error"]
                        else:
                            filas_ia, info_ia = _aplicar_factura_ia_a_filas(res_ia, filas_recalc, proveedores_opts)
                            st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_ia
                            st.session_state["_ia_factura_resumen"] = info_ia
                            st.session_state["_pres_grid_nonce"] = st.session_state.get("_pres_grid_nonce", 0) + 1
                            st.rerun()

                    if st.session_state.get("_ia_factura_error"):
                        st.error(st.session_state["_ia_factura_error"])

                    info_prev = st.session_state.get("_ia_factura_resumen")
                    if info_prev and foto_fac is not None:
                        st.success(
                            f"Factura **{info_prev.get('numero_factura') or '—'}** · "
                            f"Proveedor: **{info_prev.get('proveedor') or '—'}** · "
                            f"Emparejados: **{info_prev.get('matches')}/{info_prev.get('total_items_ia')}**"
                        )

            ordenes_disp = sorted({f["ORDEN"] for f in filas_recalc if f.get("ORDEN")})

            @st.fragment
            def _render_adjuntar_comprobantes(ord_opts: list[str]):
                st.markdown("### ADJUNTAR COMPROBANTES")
                if not ord_opts:
                    return

                filas_curr = list(st.session_state.presupuestos_guardados_bd.get("ACTIVO") or [])

                def _on_change_ord_adj():
                    nueva_ord = str(st.session_state.get("sel_ord_adj_pres") or "").strip().upper()
                    fac_actual = next(
                        (str(f.get("NÚMERO DE FACTURA") or "").strip().upper() for f in filas_curr if str(f.get("ORDEN") or "").strip().upper() == nueva_ord),
                        "",
                    )
                    st.session_state["txt_facs_extra_pres"] = fac_actual
                    st.session_state["_adj_last_ord"] = nueva_ord

                if st.session_state.get("_adj_last_ord") not in ord_opts:
                    st.session_state["_adj_last_ord"] = ord_opts[0]
                    fac_init = next(
                        (str(f.get("NÚMERO DE FACTURA") or "").strip().upper() for f in filas_curr if str(f.get("ORDEN") or "").strip().upper() == ord_opts[0]),
                        "",
                    )
                    st.session_state.setdefault("txt_facs_extra_pres", fac_init)

                ad1, ad2, ad3 = st.columns([1.4, 2.6, 1.8], vertical_alignment="bottom")
                ord_adj = ad1.selectbox(
                    "Orden",
                    ord_opts,
                    key="sel_ord_adj_pres",
                    on_change=_on_change_ord_adj,
                )
                facs_extra = ad2.text_input(
                    "Asignar Facturas",
                    key="txt_facs_extra_pres",
                    placeholder="Ej: F001-120, F001-121",
                )
                up_key = f"up_adj_pres_{ord_adj}_{st.session_state.get('_adj_up_nonce', 0)}"
                arch_adj = ad3.file_uploader(
                    "Adjuntar archivo",
                    type=["pdf", "png", "jpg", "jpeg", "xlsx"],
                    key=up_key,
                )

                ord_clean = str(ord_adj).strip().upper()
                adj_guardados = (st.session_state.get("adjuntos_por_orden") or {}).get(ord_clean) or []
                if adj_guardados:
                    st.caption(f"📁 Archivos en {ord_clean}: " + ", ".join(a.get("name", "") for a in adj_guardados))

                g_col, _ = st.columns([1.4, 4.4])
                if g_col.button("Guardar cambios", type="primary", use_container_width=True, key="btn_guardar_adj_pres"):
                    prov_ord = next((f.get("PROVEEDOR", "") for f in filas_curr if str(f.get("ORDEN") or "").strip().upper() == ord_clean), "")
                    fn_sync_fac = getattr(db, "sincronizar_factura_bidireccional", None)
                    fn_ev = getattr(db, "guardar_evidencia_orden_bd", None)

                    facs_limpias = [
                        p.strip().upper()
                        for p in re.split(r"[,;]+", str(facs_extra or ""))
                        if p.strip()
                    ]

                    if facs_limpias:
                        todas_f = list(facs_limpias)
                        if callable(fn_sync_fac):
                            try:
                                res_f = fn_sync_fac(ord_clean, prov_ord, ", ".join(facs_limpias), origen="PRESUPUESTOS")
                                if isinstance(res_f, (list, tuple)) and res_f:
                                    todas_f = [str(x).strip().upper() for x in res_f if str(x).strip()]
                            except Exception:
                                pass
                        texto_fac = ", ".join(dict.fromkeys(todas_f))
                        for f in filas_curr:
                            if str(f.get("ORDEN") or "").strip().upper() == ord_clean:
                                f["NÚMERO DE FACTURA"] = texto_fac

                    if arch_adj is not None:
                        adj_map = dict(st.session_state.get("adjuntos_por_orden") or {})
                        lista_ord = list(adj_map.get(ord_clean) or [])
                        lista_ord.append({
                            "name": arch_adj.name,
                            "data": arch_adj.getvalue(),
                            "type": arch_adj.type or "application/octet-stream",
                        })
                        adj_map[ord_clean] = lista_ord
                        st.session_state["adjuntos_por_orden"] = adj_map

                        adj_list = list(st.session_state.get("ordenes_con_adjuntos") or [])
                        if ord_clean not in adj_list:
                            adj_list.append(ord_clean)
                        st.session_state["ordenes_con_adjuntos"] = adj_list

                        if callable(fn_ev):
                            try:
                                fn_ev(ord_clean, "ADJ_PRES", arch_adj.name, arch_adj.getvalue(), arch_adj.type or "application/octet-stream")
                            except Exception:
                                pass

                    st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_curr
                    st.session_state["_adj_up_nonce"] = st.session_state.get("_adj_up_nonce", 0) + 1
                    st.session_state["_pres_grid_nonce"] = st.session_state.get("_pres_grid_nonce", 0) + 1
                    _cached_cuentas.clear()
                    st.toast(f"Actualizada {ord_clean}.", icon="🟢")
                    st.rerun()

            _render_adjuntar_comprobantes(ordenes_disp)

            ac1, ac2 = st.columns([2.2, 1.8])
            if ac1.button("Guardar presupuesto", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_recalc)
                st.session_state.presupuestos_guardados_bd["ACTIVO"] = filas_sinc
                grupos_g = {}
                for f in filas_sinc:
                    grupos_g.setdefault(f"{f['AÑO']}|{f['OP']}|{f['SEM']}", []).append(f)
                for k_g, g_rows in grupos_g.items():
                    st.session_state.presupuestos_guardados_bd[k_g] = g_rows
                st.success("Presupuesto guardado y sincronizado con Cuentas por pagar.")
                st.rerun()

            if ac2.button("CERRAR PRESUPUESTO →", type="primary", use_container_width=True):
                filas_sinc = _sincronizar_ordenes_y_cuentas(filas_recalc)
                grupos_c = {}
                for f in filas_sinc:
                    grupos_c.setdefault((f["AÑO"], f["OP"], f["SEM"]), []).append(f)
                fn_list_ev = getattr(db, "listar_evidencias_orden_bd", None)
                fn_save_c = getattr(db, "guardar_cerrado_bd", None)
                for (anio_c, op_c, sem_c), grp in grupos_c.items():
                    clave_c = f"{anio_c}|{op_c} {sem_c}"
                    evs = []
                    if callable(fn_list_ev):
                        for cod_o in sorted({x["ORDEN"] for x in grp if x.get("ORDEN")}):
                            evs.extend(fn_list_ev(cod_o))
                    paquete = {
                        "clave": f"{op_c} {sem_c}",
                        "anio": anio_c,
                        "op": op_c,
                        "sem": sem_c,
                        "fecha_cierre": str(date.today()),
                        "evidencias_count": len(evs),
                        "filas": grp,
                    }
                    if callable(fn_save_c):
                        fn_save_c(clave_c, paquete)
                _limpiar_cache_bd()
                st.session_state.modulo_activo = "Cerrar presupuestos"
                st.session_state.pendiente_modulo = "Cerrar presupuestos"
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

# 3. CUENTAS POR PAGAR
elif modulo == "Cuentas por pagar":
    if "cxp_rows_cache" not in st.session_state or st.session_state.get("_cxp_force_reload", True):
        st.session_state["cxp_rows_cache"] = _cached_cuentas()
        st.session_state["_cxp_force_reload"] = False

    mapa_fac_pres = _mapa_facturas_presupuesto()
    cuentas = []
    for r in (st.session_state.get("cxp_rows_cache") or []):
        fila = dict(r)
        cod = str(fila.get("codigo_orden") or "").strip().upper()
        if not str(fila.get("facturas_texto") or "").strip() and cod in mapa_fac_pres:
            fila["facturas_texto"] = mapa_fac_pres[cod]
        est_norm = "CANCELADO" if str(fila.get("estado_pago") or "").strip().upper() == "CANCELADO" else "PENDIENTE"
        fila["estado_pago"] = est_norm
        if est_norm != "CANCELADO":
            fila["fecha_pago"] = ""
        cuentas.append(fila)
    st.session_state["cxp_rows_cache"] = cuentas

    df_c = pd.DataFrame(cuentas) if cuentas else pd.DataFrame(columns=[
        "id_cuenta", "codigo_orden", "origen", "anio", "op", "sem", "proveedor",
        "fecha_pedido", "fecha_pago", "estado_pago", "metodo_pago", "monto_total", "facturas_texto", "observaciones"
    ])

    for col_def, val_def in [
        ("fecha_pago", ""),
        ("estado_pago", "PENDIENTE"),
        ("metodo_pago", ""),
        ("facturas_texto", ""),
        ("monto_total", 0.0),
    ]:
        if col_def not in df_c.columns:
            df_c[col_def] = val_def

    df_c["monto_total"] = pd.to_numeric(df_c["monto_total"], errors="coerce").fillna(0.0)
    df_c["ESTADO_EXCEL"] = df_c["estado_pago"].astype(str).str.upper().apply(
        lambda s: "CANCELADO" if s == "CANCELADO" else "PENDIENTE"
    )
    df_c["SALDO_PENDIENTE"] = df_c.apply(
        lambda r: 0.0 if r["ESTADO_EXCEL"] == "CANCELADO" else round(float(r["monto_total"]), 2),
        axis=1,
    )

    proveedores_hojas = sorted({
        str(p).strip().upper()
        for p in df_c["proveedor"].dropna().tolist()
        if str(p).strip()
    })
    pestanas_prov = ["TODAS (RESUMEN)"] + proveedores_hojas

    col_f1, col_f2, col_f3, col_dl = st.columns([2.2, 1.2, 1.2, 1.6])
    hoja_sel = col_f1.selectbox("Proveedor (filtro estilo Excel)", pestanas_prov, key="cxp_hoja_prov")
    op_f = col_f2.selectbox(
        "Operación (OP)",
        ["Todos"] + sorted(df_c["op"].dropna().astype(str).unique().tolist()) if not df_c.empty else ["Todos"],
        key="cxp_op_filter",
    )
    est_f = col_f3.selectbox("Estado de pago", ["Todos", "PENDIENTE", "CANCELADO"], key="cxp_est_filter")
    with col_dl:
        st.markdown("<br>", unsafe_allow_html=True)
        st.download_button(
            "📥 Excel por proveedor",
            data=_generar_excel_cxp_por_proveedor(df_c),
            file_name=f"CUENTAS_POR_PAGAR_{date.today().year}_FOSSO.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    df_view = df_c.copy()
    if not df_view.empty:
        if hoja_sel != "TODAS (RESUMEN)":
            df_view = df_view[df_view["proveedor"].astype(str).str.upper() == hoja_sel]
        if op_f != "Todos":
            df_view = df_view[df_view["op"].astype(str) == op_f]
        if est_f != "Todos":
            df_view = df_view[df_view["ESTADO_EXCEL"] == est_f]

    total_monto = float(df_view["monto_total"].sum()) if not df_view.empty else 0.0
    saldo_pend = float(df_view["SALDO_PENDIENTE"].sum()) if not df_view.empty else 0.0
    total_canc = round(total_monto - saldo_pend, 2)

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Monto acumulado", _fmt_soles(total_monto))
    m2.metric("🟢 Cancelado", _fmt_soles(total_canc))
    m3.metric("🔴 Saldo pendiente", _fmt_soles(saldo_pend))
    m4.metric("Órdenes", len(df_view))

    if not df_c.empty and hoja_sel == "TODAS (RESUMEN)":
        resumen_prov = (
            df_c.groupby("proveedor", as_index=False)
            .agg(
                ORDENES=("codigo_orden", "count"),
                MONTO=("monto_total", "sum"),
                SALDO_PENDIENTE=("SALDO_PENDIENTE", "sum"),
            )
            .sort_values("SALDO_PENDIENTE", ascending=False)
        )
        resumen_prov["CANCELADO"] = (resumen_prov["MONTO"] - resumen_prov["SALDO_PENDIENTE"]).round(2)
        st.dataframe(resumen_prov, use_container_width=True, hide_index=True)

    @st.fragment
    def _render_grilla_cxp():
        if df_view.empty:
            st.info("No hay cuentas por pagar con este filtro.")
            return

        grid_df = df_view.reset_index(drop=True).copy()
        grid_df["Eliminar"] = False
        grid_df["ESTADO_EXCEL"] = grid_df["ESTADO_EXCEL"].apply(
            lambda s: "CANCELADO" if str(s).upper() == "CANCELADO" else "PENDIENTE"
        )
        grid_df["fecha_pago"] = grid_df.apply(
            lambda r: str(r.get("fecha_pago") or date.today()) if r["ESTADO_EXCEL"] == "CANCELADO" else "",
            axis=1,
        )

        cols_cxp = [
            "Eliminar", "codigo_orden", "fecha_pedido", "fecha_pago",
            "sem", "op", "monto_total", "ESTADO_EXCEL",
            "SALDO_PENDIENTE", "metodo_pago", "facturas_texto",
        ]

        editor_cxp_key = f"editor_cxp_simple_{hoja_sel}_{op_f}_{est_f}_{st.session_state['_cxp_editor_nonce']}"
        editado = st.data_editor(
            grid_df[cols_cxp],
            use_container_width=True,
            hide_index=True,
            height=420,
            num_rows="fixed",
            disabled=["codigo_orden", "fecha_pedido", "sem", "op", "monto_total", "SALDO_PENDIENTE"],
            column_config={
                "Eliminar": st.column_config.CheckboxColumn("Eliminar", default=False, width="small"),
                "codigo_orden": st.column_config.TextColumn("Orden de pedido"),
                "fecha_pedido": st.column_config.TextColumn("Fecha pedido"),
                "fecha_pago": st.column_config.TextColumn("Fecha pago"),
                "sem": st.column_config.TextColumn("Semana"),
                "op": st.column_config.TextColumn("Operación"),
                "monto_total": st.column_config.NumberColumn("Monto (S/)", format="%.2f"),
                "ESTADO_EXCEL": st.column_config.SelectboxColumn(
                    "Estado pago",
                    options=["PENDIENTE", "CANCELADO"],
                    required=True,
                ),
                "SALDO_PENDIENTE": st.column_config.NumberColumn("Saldo (S/)", format="%.2f"),
                "metodo_pago": st.column_config.SelectboxColumn(
                    "Método pago",
                    options=[""] + metodos_opts,
                ),
                "facturas_texto": st.column_config.TextColumn("Factura (presupuesto)"),
            },
            key=editor_cxp_key,
        )

        ids_a_eliminar = [
            grid_df.iloc[i]["id_cuenta"]
            for i in range(len(editado))
            if bool(editado.iloc[i].get("Eliminar", False))
        ]

        b1, b2, b3, b4 = st.columns([1.4, 1.3, 1.4, 1.9])
        fn_upd = getattr(db, "actualizar_cuenta_por_pagar_bd", None)
        fn_sync_fac = getattr(db, "sincronizar_factura_bidireccional", None)
        fn_del = (
            getattr(db, "eliminar_cuenta_por_pagar_bd", None)
            or getattr(db, "eliminar_cuentas_por_pagar_bd", None)
            or getattr(db, "borrar_cuenta_por_pagar_bd", None)
            or getattr(db, "eliminar_cxp_bd", None)
        )

        if b1.button("💾 Guardar cambios", type="primary", use_container_width=True):
            hoy_str = str(date.today())
            mapa_cache = {
                r["id_cuenta"]: dict(r)
                for r in (st.session_state.get("cxp_rows_cache") or [])
                if r.get("id_cuenta")
            }
            ordenes_tocadas = set()

            for i in range(len(editado)):
                id_cta = grid_df.iloc[i]["id_cuenta"]
                row_e = editado.iloc[i]
                est_txt = str(row_e["ESTADO_EXCEL"] or "PENDIENTE").strip().upper()
                es_canc = est_txt == "CANCELADO"
                f_pago = str(row_e["fecha_pago"] or "").strip()
                if es_canc and not f_pago:
                    f_pago = hoy_str
                if not es_canc:
                    f_pago = ""

                met_val = str(row_e["metodo_pago"] or "").strip()
                fac_val = str(row_e["facturas_texto"] or "").strip().upper()
                monto_val = float(grid_df.iloc[i]["monto_total"] or 0.0)
                saldo_val = 0.0 if es_canc else round(monto_val, 2)

                if id_cta in mapa_cache:
                    rec = mapa_cache[id_cta]
                    rec["estado_pago"] = "CANCELADO" if es_canc else "PENDIENTE"
                    rec["fecha_pago"] = f_pago
                    rec["metodo_pago"] = met_val
                    rec["facturas_texto"] = fac_val
                    rec["saldo_pendiente"] = saldo_val
                    if rec.get("codigo_orden"):
                        ordenes_tocadas.add(str(rec["codigo_orden"]).strip().upper())

                if callable(fn_upd):
                    try:
                        fn_upd(
                            id_cuenta=id_cta,
                            cancelado=es_canc,
                            metodo_pago=met_val,
                            facturas_texto=fac_val,
                            fecha_pago=f_pago,
                        )
                    except Exception:
                        pass

                if fac_val and callable(fn_sync_fac):
                    try:
                        fn_sync_fac(
                            str(grid_df.iloc[i]["codigo_orden"] or ""),
                            str(grid_df.iloc[i]["proveedor"] or ""),
                            fac_val,
                            origen="CXP",
                        )
                    except Exception:
                        pass

            pres_bd = st.session_state.get("presupuestos_guardados_bd") or {}
            for k_p, filas_p in list(pres_bd.items()):
                if not isinstance(filas_p, list):
                    continue
                for fp in filas_p:
                    if str(fp.get("ORDEN") or "").strip().upper() in ordenes_tocadas:
                        rec_ord = next(
                            (v for v in mapa_cache.values() if str(v.get("codigo_orden") or "").upper() == str(fp.get("ORDEN") or "").upper()),
                            None,
                        )
                        if rec_ord:
                            c_bool = rec_ord["estado_pago"] == "CANCELADO"
                            fp["CANCELADO"] = c_bool
                            fp["ESTADO PAGO"] = "🟢 Cancelado" if c_bool else "🔴 Pendiente"
                            if rec_ord.get("facturas_texto"):
                                fp["NÚMERO DE FACTURA"] = rec_ord["facturas_texto"]

            st.session_state["cxp_rows_cache"] = list(mapa_cache.values())
            st.session_state["_cxp_force_reload"] = False
            _cached_cuentas.clear()
            st.toast("Cambios guardados.", icon="🟢")
            st.rerun(scope="fragment")

        if b2.button(
            f"🗑️ Eliminar ({len(ids_a_eliminar)})",
            use_container_width=True,
            disabled=(len(ids_a_eliminar) == 0),
        ):
            set_del = {x for x in ids_a_eliminar if x}
            if callable(fn_del):
                try:
                    fn_del(list(set_del))
                except TypeError:
                    for id_cta in set_del:
                        try:
                            fn_del(id_cta)
                        except Exception:
                            pass
                except Exception:
                    pass

            cache_actual = [
                r for r in (st.session_state.get("cxp_rows_cache") or [])
                if r.get("id_cuenta") not in set_del
            ]
            st.session_state["cxp_rows_cache"] = cache_actual
            st.session_state["_cxp_force_reload"] = False
            st.session_state["_cxp_editor_nonce"] += 1
            _cached_cuentas.clear()
            st.toast(f"{len(set_del)} fila(s) eliminada(s).", icon="🗑️")
            st.rerun(scope="fragment")

        if b3.button("⚡ Aplicar en memoria", use_container_width=True):
            st.session_state["_cxp_force_reload"] = False
            st.rerun(scope="fragment")

        b4.caption(f"Seleccionadas para eliminar: **{len(ids_a_eliminar)}**")

    _render_grilla_cxp()

    st.divider()
    st.subheader("Registrar deuda / cuota manual")
    dm1, dm2, dm3, dm4 = st.columns(4)
    dm_op = dm1.selectbox("OP", operaciones_opts, key="dm_op")
    dm_sem = _norm_sem(dm2.text_input("SEM", value="50", key="dm_sem")) or "0"
    dm_prov = dm3.selectbox("Proveedor", proveedores_opts, key="dm_prov")
    dm_monto = dm4.number_input("Monto (S/)", min_value=0.0, step=10.0, key="dm_monto")
    dm5, dm6, dm7, dm8 = st.columns(4)
    dm_fecha = dm5.date_input("Fecha pedido", value=date.today(), key="dm_fecha")
    dm_met = dm6.selectbox("Método de pago", metodos_opts, key="dm_met")
    dm_fac = dm7.text_input("Factura", key="dm_fac")
    dm_canc = dm8.checkbox("Ya cancelado", key="dm_canc")
    if st.button("Agregar deuda manual"):
        fn_man = getattr(db, "registrar_deuda_manual_bd", None)
        ok = fn_man(
            anio=str(dm_fecha.year),
            op=dm_op,
            sem=dm_sem,
            proveedor=dm_prov,
            fecha_pedido=str(dm_fecha),
            monto_total=float(dm_monto),
            metodo_pago=dm_met,
            facturas_texto=dm_fac,
            cancelado=dm_canc,
        ) if callable(fn_man) else False
        if ok:
            st.session_state["_cxp_force_reload"] = True
            _limpiar_cache_bd()
            st.toast("Deuda manual registrada.", icon="🟢")
            st.rerun()

# 4. CERRAR PRESUPUESTOS
elif modulo == "Cerrar presupuestos":
    cerrados = _cached_cerrados()
    if not cerrados:
        st.info("No hay presupuestos cerrados aún.")
    else:
        claves = sorted(cerrados.keys())
        sel_c = st.selectbox("Semana cerrada", claves)
        paq = cerrados[sel_c]
        filas_c = paq.get("filas") or []
        anio_c = str(paq.get("anio") or "2026")
        op_c = str(paq.get("op") or "ACP")
        sem_c = str(paq.get("sem") or "0")

        evs_c = []
        fn_list_ev = getattr(db, "listar_evidencias_orden_bd", None)
        if callable(fn_list_ev):
            for cod_o in sorted({_obtener_orden(x) for x in filas_c if _obtener_orden(x)}):
                evs_c.extend(fn_list_ev(cod_o))

        faltantes = _evaluar_observaciones_cierre(filas_c, len(evs_c))
        if faltantes:
            st.warning("⚠️ Observaciones pendientes: " + " | ".join(faltantes), icon="⚠️")
        else:
            st.success("✅ Cierre completo (facturas, precios y evidencias verificadas).")

        df_c_view = pd.DataFrame(filas_c)
        if not df_c_view.empty:
            if "INSUMO" not in df_c_view.columns and "Insumo" in df_c_view.columns:
                df_c_view["INSUMO"] = df_c_view["Insumo"]
            if "ORDEN" not in df_c_view.columns:
                df_c_view["ORDEN"] = [_obtener_orden(r) for r in filas_c]
            df_c_view["AVISO"] = df_c_view.apply(
                lambda r: "⚠️ Falta factura/precio"
                if (not str(r.get("NÚMERO DE FACTURA") or "").strip() or float(r.get("PRECIO") or 0.0) <= 0)
                else "✅ OK",
                axis=1,
            )
            df_c_edit = st.data_editor(
                df_c_view,
                num_rows="dynamic",
                use_container_width=True,
                hide_index=True,
                key=f"editor_cierre_{sel_c}",
            )

            filas_export = df_c_edit.drop(columns=["AVISO"], errors="ignore").to_dict("records")
            col_s, col_xl, col_pdf = st.columns([2, 1.5, 1.5])
            if col_s.button("💾 Guardar cambios en cierre", type="primary", use_container_width=True):
                paq_upd = dict(paq)
                paq_upd["filas"] = filas_export
                fn_save = getattr(db, "guardar_cerrado_bd", None)
                if callable(fn_save) and fn_save(sel_c, paq_upd):
                    _limpiar_cache_bd()
                    st.success("Cierre actualizado en Supabase.")
                    st.rerun()

            xl_bytes = _generar_excel_reporte_presupuesto(filas_export, anio_c, sem_c, op_c)
            col_xl.download_button(
                "📥 Descargar Excel (.xlsx)",
                data=xl_bytes,
                file_name=f"Reporte_Presupuesto_{anio_c}_{op_c}_Sem{sem_c}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            pdf_bytes = _generar_pdf_reporte_presupuesto(filas_export, anio_c, sem_c, op_c)
            if pdf_bytes:
                col_pdf.download_button(
                    "📄 Descargar PDF (.pdf)",
                    data=pdf_bytes,
                    file_name=f"Reporte_Presupuesto_{anio_c}_{op_c}_Sem{sem_c}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                )

        st.subheader("Adjuntar documentos adicionales a una orden de este cierre")
        ords_c = sorted({_obtener_orden(x) for x in filas_c if _obtener_orden(x)})
        if ords_c:
            ca1, ca2 = st.columns([2, 3])
            ord_c_sel = ca1.selectbox("Orden", ords_c, key="cierre_ord_adj")
            arch_c = ca2.file_uploader("Subir evidencia", type=["pdf", "png", "jpg", "jpeg", "xlsx"], key="cierre_up_adj")
            fn_ev = getattr(db, "guardar_evidencia_orden_bd", None)
            if st.button("Anexar documento al cierre") and arch_c is not None and callable(fn_ev):
                fn_ev(ord_c_sel, "ANEXO_CIERRE", arch_c.name, arch_c.getvalue(), arch_c.type or "application/octet-stream")
                _limpiar_cache_bd()
                st.success("Documento anexado.")
                st.rerun()

# 5. CONTROL DE PRECIOS
elif modulo == "Control de precios":
    cerrados = _cached_cerrados()
    registros = []
    for clave, paq in cerrados.items():
        for f in paq.get("filas") or []:
            prec = float(f.get("PRECIO") or 0.0)
            ins = _obtener_insumo(f)
            if prec > 0 and ins:
                registros.append({
                    "SEM": _norm_sem(f.get("SEM") or paq.get("sem") or "") or "0",
                    "OP": str(f.get("OP") or paq.get("op") or "").strip().upper(),
                    "PROVEEDOR": _limpiar_prov(f.get("PROVEEDOR")),
                    "INSUMO": ins,
                    "PRECIO": prec,
                })

    if not registros:
        st.info("Cierra al menos una semana con precios unitarios para comparar precios.")
    else:
        df_pr = pd.DataFrame(registros)

        f1, f2, f3 = st.columns(3)
        ops_disp = ["Todas"] + sorted(df_pr["OP"].dropna().unique().tolist())
        sel_op = f1.selectbox("Operación (OP)", ops_disp, key="cp_op_simple")

        df_op = df_pr if sel_op == "Todas" else df_pr[df_pr["OP"] == sel_op]
        sems_disp = sorted(
            df_op["SEM"].dropna().unique().tolist(),
            key=lambda s: int(s) if str(s).isdigit() else 999999,
        )

        if len(sems_disp) < 2:
            st.info("Necesitas al menos 2 semanas cerradas para comparar variación.")
        else:
            idx_b = len(sems_disp) - 1
            idx_a = max(0, len(sems_disp) - 2)
            sem_a = f2.selectbox("Semana anterior (A)", sems_disp, index=idx_a, key="cp_sem_a")
            sem_b = f3.selectbox("Semana a comparar (B)", sems_disp, index=idx_b, key="cp_sem_b")

            prom_a = (
                df_op[df_op["SEM"] == sem_a]
                .groupby("INSUMO", as_index=False)["PRECIO"]
                .mean()
                .rename(columns={"PRECIO": f"Sem {sem_a}"})
            )
            prom_b = (
                df_op[df_op["SEM"] == sem_b]
                .groupby("INSUMO", as_index=False)["PRECIO"]
                .mean()
                .rename(columns={"PRECIO": f"Sem {sem_b}"})
            )

            comp = pd.merge(prom_a, prom_b, on="INSUMO", how="outer")
            col_a, col_b = f"Sem {sem_a}", f"Sem {sem_b}"
            comp[col_a] = comp[col_a].round(2)
            comp[col_b] = comp[col_b].round(2)
            comp["DIF (S/)"] = (comp[col_b] - comp[col_a]).round(2)
            comp["VAR (%)"] = ((comp[col_b] - comp[col_a]) / comp[col_a].replace(0, pd.NA) * 100).round(2)
            comp["ESTADO"] = comp["VAR (%)"].apply(
                lambda v: "🔴 Subió" if pd.notna(v) and v > 1 else ("🟢 Bajó" if pd.notna(v) and v < -1 else "🟡 Igual")
            )

            insumos_disp = sorted(comp["INSUMO"].dropna().unique().tolist())
            insumos_sel = st.multiselect(
                "Filtrar insumos (deja vacío para ver todos)",
                options=insumos_disp,
                default=[],
                key="cp_insumos_filtro",
            )
            comp_view = comp[comp["INSUMO"].isin(insumos_sel)] if insumos_sel else comp

            chart_df = comp_view.dropna(subset=[col_a, col_b]).set_index("INSUMO")[[col_a, col_b]]
            if not chart_df.empty:
                st.bar_chart(chart_df.head(25))

            st.dataframe(comp_view.sort_values("INSUMO"), use_container_width=True, hide_index=True)
