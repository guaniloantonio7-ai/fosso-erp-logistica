import re
from datetime import date, datetime
import streamlit as st
from supabase import create_client, Client

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX",
    "MAKRI CIX",
]

CENTROS_COSTO = [
    "UNIF",
    "ACP",
    "DANPER",
    "ALAYA",
    "UNT",
    "CHEPEN",
    "FOOD BANK",
    "AGROOLMOS",
]

METODOS_PAGO = [
    "Transferencia",
    "Transferencia BCP",
    "Transferencia BBVA",
    "Transferencia Interbank",
    "Transferencia Scotiabank",
    "Efectivo",
    "Yape / Plin",
    "Cheque",
    "Detracción BN",
]

ESTADOS_PAGO = [
    "Pendiente",
    "Cancelado",
]

RUBROS = [
    "Verduras, frutas y tubérculos",
    "Abarrotes y secos",
    "Carnes, aves y pescados",
    "Lácteos y huevos",
    "Condimentos y salsas",
    "Bebidas y jugos",
    "Panadería y pastelería",
    "Limpieza y desinfección",
    "Descartables y empaques",
    "EPP y seguridad",
    "Utensilios y menaje",
    "Mantenimiento y ferretería",
    "Combustible y transporte",
    "Suministros de oficina",
    "Insumos menores",
]

MAPA_EERR = {
    "Verduras, frutas y tubérculos": "COSTO DE VENTAS - ALIMENTOS",
    "Abarrotes y secos": "COSTO DE VENTAS - ALIMENTOS",
    "Carnes, aves y pescados": "COSTO DE VENTAS - ALIMENTOS",
    "Lácteos y huevos": "COSTO DE VENTAS - ALIMENTOS",
    "Condimentos y salsas": "COSTO DE VENTAS - ALIMENTOS",
    "Bebidas y jugos": "COSTO DE VENTAS - ALIMENTOS",
    "Panadería y pastelería": "COSTO DE VENTAS - ALIMENTOS",
    "Limpieza y desinfección": "GASTOS OPERATIVOS - LIMPIEZA",
    "Descartables y empaques": "COSTO DE VENTAS - EMPAQUES",
    "EPP y seguridad": "GASTOS OPERATIVOS - SSOMA",
    "Utensilios y menaje": "GASTOS OPERATIVOS - MENAJE",
    "Mantenimiento y ferretería": "GASTOS OPERATIVOS - MANTENIMIENTO",
    "Combustible y transporte": "GASTOS OPERATIVOS - LOGÍSTICA",
    "Suministros de oficina": "GASTOS ADMINISTRATIVOS",
    "Insumos menores": "COSTO DE VENTAS - INSUMOS MENORES",
}


def normalizar_proveedor(nombre: str) -> str:
    txt = str(nombre or "").strip()
    if txt.upper() == "MAKRO":
        return "MAKRO TRUX"
    return txt


def obtener_proveedores_maestros() -> list[str]:
    limpios: list[str] = []
    for p in ["MAKRO TRUX", "MAKRI CIX"] + list(PROVEEDORES_MAESTROS):
        n = normalizar_proveedor(p)
        if n and n not in limpios:
            limpios.append(n)
    return limpios


def normalizar_semana(valor) -> str:
    if valor is None:
        return ""
    txt = str(valor).strip()
    if not txt or txt.lower() == "nan":
        return ""
    match = re.search(r"\d+", txt)
    if match:
        return str(int(match.group(0)))
    return txt


def obtener_eerr(rubro: str) -> str:
    return MAPA_EERR.get(rubro, "COSTO DE VENTAS - INSUMOS MENORES")


@st.cache_resource(show_spinner=False)
def _get_supabase_client() -> Client:
    url = st.secrets["SUPABASE_URL"]
    key = st.secrets["SUPABASE_KEY"]
    return create_client(url, key)


def _formatear_fecha(val) -> str | None:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date().isoformat()
    if isinstance(val, date):
        return val.isoformat()
    txt = str(val).strip()
    return txt if txt else None


def obtener_catalogo() -> list[dict]:
    sb = _get_supabase_client()
    resp = sb.table("catalogo_insumos").select("*").order("insumo").execute()
    return resp.data or []


def cargar_catalogo_masivo(filas: list[dict]) -> None:
    if not filas:
        return
    sb = _get_supabase_client()
    registros = []
    for f in filas:
        ins = str(f.get("insumo") or "").strip()
        if not ins:
            continue
        und = str(f.get("unidad") or "und").strip() or "und"
        rub = str(f.get("rubro") or "Insumos menores").strip() or "Insumos menores"
        registros.append({
            "insumo": ins,
            "unidad": und,
            "rubro": rub,
        })
    if registros:
        sb.table("catalogo_insumos").upsert(registros, on_conflict="insumo").execute()


def obtener_proveedores_pedidos() -> list[str]:
    sb = _get_supabase_client()
    encontrados: list[str] = obtener_proveedores_maestros()
    for tabla in ("ordenes_pedido", "presupuestos"):
        try:
            resp = sb.table(tabla).select("proveedor").execute()
            for row in (resp.data or []):
                p = normalizar_proveedor(row.get("proveedor"))
                if p and p not in encontrados:
                    encontrados.append(p)
        except Exception:
            continue
    return encontrados


def guardar_orden_pedido(
    proveedor: str,
    tipo_pedido: str,
    centro_costo: str,
    fecha_pedido: date,
    semana_abastece: str,
    observaciones: str,
    items: list[dict],
) -> str:
    sb = _get_supabase_client()
    prov_limpio = normalizar_proveedor(proveedor)
    sem_limpia = normalizar_semana(semana_abastece)
    fecha_str = _formatear_fecha(fecha_pedido) or date.today().isoformat()
    codigo = f"OP-{sem_limpia or '0'}-{datetime.now().strftime('%Y%m%d%H%M%S')}"

    cabecera = {
        "codigo": codigo,
        "proveedor": prov_limpio,
        "tipo_pedido": tipo_pedido,
        "centro_costo": centro_costo,
        "fecha_pedido": fecha_str,
        "semana_abastece": sem_limpia,
        "observaciones": (observaciones or "").strip(),
    }
    res_cab = sb.table("ordenes_pedido").insert(cabecera).execute()
    orden_id = res_cab.data[0]["id"] if res_cab.data else None

    detalle_filas = []
    for it in items:
        nom = str(it.get("insumo") or "").strip()
        if not nom:
            continue
        detalle_filas.append({
            "orden_id": orden_id,
            "codigo_orden": codigo,
            "proveedor": prov_limpio,
            "centro_costo": centro_costo,
            "semana_abastece": sem_limpia,
            "insumo": nom,
            "unidad": str(it.get("unidad") or "und").strip() or "und",
            "cantidad": float(it.get("cantidad") or 0),
            "observaciones": str(it.get("observaciones") or "").strip(),
        })
    if detalle_filas:
        sb.table("ordenes_pedido_detalle").insert(detalle_filas).execute()

    return codigo


def guardar_presupuesto_filas(filas: list[dict]) -> None:
    if not filas:
        return
    sb = _get_supabase_client()
    registros = []
    for f in filas:
        cant = float(f.get("cantidad") or 0)
        prec = float(f.get("precio") or 0)
        desc = float(f.get("descuento") or 0)
        total = f.get("total")
        if total is None:
            total = round((cant * prec) - desc, 2)
        rubro = str(f.get("rubro") or "Insumos menores").strip()
        eerr = str(f.get("clasificacion_eerr") or obtener_eerr(rubro)).strip()

        registros.append({
            "semana_abastece": normalizar_semana(f.get("semana_abastece")),
            "fecha_pedido": _formatear_fecha(f.get("fecha_pedido")),
            "fecha_pago": _formatear_fecha(f.get("fecha_pago")),
            "estado_pago": str(f.get("estado_pago") or "Pendiente").strip(),
            "metodo_pago": str(f.get("metodo_pago") or "").strip(),
            "numero_factura": str(f.get("numero_factura") or "").strip(),
            "centro_costo": str(f.get("centro_costo") or "").strip(),
            "rubro": rubro,
            "clasificacion_eerr": eerr,
            "proveedor": normalizar_proveedor(f.get("proveedor")),
            "insumo": str(f.get("insumo") or "").strip(),
            "unidad": str(f.get("unidad") or "und").strip() or "und",
            "cantidad": cant,
            "precio": prec,
            "descuento": desc,
            "total": float(total),
            "archivo_factura_url": f.get("archivo_factura_url"),
            "documentos_respaldo": f.get("documentos_respaldo"),
        })

    sb.table("presupuestos").insert(registros).execute()


def actualizar_pago_presupuesto_bd(
    registro_id: int,
    estado_pago: str,
    metodo_pago: str,
    fecha_pago: date | None = None,
) -> None:
    sb = _get_supabase_client()
    payload = {
        "estado_pago": estado_pago,
        "metodo_pago": "" if estado_pago == "Pendiente" else (metodo_pago or ""),
        "fecha_pago": _formatear_fecha(fecha_pago) if estado_pago == "Cancelado" else None,
    }
    sb.table("presupuestos").update(payload).eq("id", registro_id).execute()


def consultar_presupuestos(
    semana: str = "Todas",
    proveedor: str = "Todos",
    centro_costo: str = "Todos",
    metodo_pago: str = "Todos",
    estado_pago: str = "Todos",
) -> list[dict]:
    sb = _get_supabase_client()
    query = sb.table("presupuestos").select("*")

    if semana and semana != "Todas":
        query = query.eq("semana_abastece", normalizar_semana(semana))
    if centro_costo and centro_costo != "Todos":
        query = query.eq("centro_costo", centro_costo)
    if estado_pago and estado_pago != "Todos":
        query = query.eq("estado_pago", estado_pago)
    if metodo_pago != "Todos":
        query = query.eq("metodo_pago", metodo_pago or "")

    if proveedor and proveedor != "Todos":
        prov_norm = normalizar_proveedor(proveedor)
        if prov_norm == "MAKRO TRUX":
            query = query.in_("proveedor", ["MAKRO TRUX", "MAKRO"])
        else:
            query = query.eq("proveedor", prov_norm)

    resp = query.order("id", desc=True).execute()
    filas = resp.data or []
    for r in filas:
        r["proveedor"] = normalizar_proveedor(r.get("proveedor"))
        r["semana_abastece"] = normalizar_semana(r.get("semana_abastece"))
    return filas


def obtener_semanas_presupuestos() -> list[str]:
    sb = _get_supabase_client()
    resp = sb.table("presupuestos").select("semana_abastece").execute()
    semanas: list[str] = []
    for row in (resp.data or []):
        s = normalizar_semana(row.get("semana_abastece"))
        if s and s not in semanas:
            semanas.append(s)
    semanas.sort(key=lambda x: (0, int(x)) if x.isdigit() else (1, x))
    return semanas


def eliminar_proveedor_bd(proveedor: str, eliminar_registros: bool = False) -> None:
    sb = _get_supabase_client()
    prov_norm = normalizar_proveedor(proveedor)
    objetivos = ["MAKRO TRUX", "MAKRO"] if prov_norm == "MAKRO TRUX" else [prov_norm]
    if eliminar_registros:
        for obj in objetivos:
            sb.table("ordenes_pedido_detalle").delete().eq("proveedor", obj).execute()
            sb.table("ordenes_pedido").delete().eq("proveedor", obj).execute()
            sb.table("presupuestos").delete().eq("proveedor", obj).execute()


def eliminar_presupuesto_por_id(registro_id: int) -> None:
    sb = _get_supabase_client()
    sb.table("presupuestos").delete().eq("id", registro_id).execute()


def eliminar_presupuestos_por_semana(semana: str, proveedor: str = "Todos") -> None:
    sb = _get_supabase_client()
    sem_norm = normalizar_semana(semana)
    query = sb.table("presupuestos").delete().eq("semana_abastece", sem_norm)
    if proveedor and proveedor != "Todos":
        prov_norm = normalizar_proveedor(proveedor)
        if prov_norm == "MAKRO TRUX":
            query = query.in_("proveedor", ["MAKRO TRUX", "MAKRO"])
        else:
            query = query.eq("proveedor", prov_norm)
    query.execute()
