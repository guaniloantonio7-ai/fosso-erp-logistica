import os
import re
from datetime import date
from typing import Any

import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

PROVEEDORES_MAESTROS = [
    "MAKRO TRUX",
    "MAKRO CIX",
    "SHUGUR",
    "YUGOCORP",
    "DISTRIBUIDORA NORTE",
    "LAIVE",
    "GLORIA",
    "ALICORP",
    "SAN FERNANDO",
    "SANTA ISABEL",
]

CENTROS_COSTO = [
    "ACP",
    "UNIFRUTTI",
    "DANPER",
    "ALAYA",
    "UNT",
    "CHEPEN",
    "FOODBANK",
    "CAHUA",
    "YAUPI",
    "AGROLMOS",
]

METODOS_PAGO = [
    "Transferencia BCP",
    "Transferencia BBVA",
    "Transferencia Interbank",
    "Transferencia Scotiabank",
    "Yape",
    "Plin",
    "Efectivo",
    "Detracción BN",
    "Tarjeta Crédito",
]

ESTADOS_PAGO = [
    "Pendiente",
    "Cancelado",
    "Parcial",
    "Observado",
]

# ÚNICOS 23 RUBROS OFICIALES
RUBROS_OFICIALES: list[str] = [
    "Abarrotes",
    "Arroz",
    "Azúcar",
    "Aceite",
    "Verduras",
    "Frutas",
    "Descartables",
    "Limpieza",
    "Insumos menores",
    "Fideos",
    "Gas",
    "EPPS",
    "Gastos logisticos",
    "Embutidos",
    "Panaderia",
    "Menestras",
    "Cárnicos aves",
    "Cárnicos Res",
    "Cárnicos Cerdo",
    "Pescado",
    "Huevos",
    "Kiosco",
    "Lacteos",
]

RUBROS_EERR_BASE: dict[str, str] = {
    "Abarrotes": "Costo de ventas - Materia prima",
    "Arroz": "Costo de ventas - Materia prima",
    "Azúcar": "Costo de ventas - Materia prima",
    "Aceite": "Costo de ventas - Materia prima",
    "Verduras": "Costo de ventas - Materia prima",
    "Frutas": "Costo de ventas - Materia prima",
    "Descartables": "Costo de ventas - Suministros",
    "Limpieza": "Costo de ventas - Suministros",
    "Insumos menores": "Costo de ventas - Materia prima",
    "Fideos": "Costo de ventas - Materia prima",
    "Gas": "Costo de ventas - Servicios / Combustible",
    "EPPS": "Gastos operativos - Seguridad",
    "Gastos logisticos": "Gastos operativos - Logística",
    "Embutidos": "Costo de ventas - Materia prima",
    "Panaderia": "Costo de ventas - Materia prima",
    "Menestras": "Costo de ventas - Materia prima",
    "Cárnicos aves": "Costo de ventas - Materia prima",
    "Cárnicos Res": "Costo de ventas - Materia prima",
    "Cárnicos Cerdo": "Costo de ventas - Materia prima",
    "Pescado": "Costo de ventas - Materia prima",
    "Huevos": "Costo de ventas - Materia prima",
    "Kiosco": "Costo de ventas - Materia prima",
    "Lacteos": "Costo de ventas - Materia prima",
}

REGLAS_RUBRO_KEYWORDS: list[tuple[str, tuple[str, ...]]] = [
    ("EPPS", ("guante", "toca", "cofia", "mascarilla", "mandil", "epp", "botas de seguridad", "casco")),
    ("Gastos logisticos", ("flete", "cochera", "estiba", "transporte", "pasaje", "peaje", "carga", "envio", "envío")),
    ("Gas", ("balon de gas", "balón de gas", "gas licuado", "glp", "gas 10kg", "gas 45kg")),
    ("Limpieza", ("lejia", "lejía", "cloro", "detergente", "lavavajilla", "esponja", "carmelita", "limpia todo", "limpiatodo", "limpia vidrios", "limpiavidrios", "desinfectante", "escoba", "trapeador", "ambientador", "jabon liquido", "jabón líquido")),
    ("Descartables", ("botella", "taper", "tupper", "envase", "bolsa", "ziploc", "film", "stretch", "servilleta", "vaso descartable", "plato descartable", "cubierto", "sorbete")),
    ("Arroz", ("arroz",)),
    ("Azúcar", ("azucar", "azúcar", "rubia", "blanca", "impalpable")),
    ("Aceite", ("aceite",)),
    ("Fideos", ("fideo", "tallarin", "tallarín", "espagueti", "spaghetti", "codito", "canuto", "tornillo", "cabello de angel", "lasagna", "lasaña")),
    ("Menestras", ("lenteja", "frejol", "frijol", "garbanzo", "arveja", "pallares", "trigo moron", "trigo morón", "quinua", "habas", "soya")),
    ("Panaderia", ("pan", "harina", "levadura", "bizcocho", "tostada", "queque", "molde", "panaderia", "panadería")),
    ("Embutidos", ("hot dog", "hotdog", "chorizo", "jamon", "jamón", "jamonada", "salchicha", "tocino", "mortadela", "cabano", "frankfurter")),
    ("Cárnicos aves", ("pollo", "gallina", "pavo", "alita", "pechuga", "pierna de pollo", "menudencia", "higado de pollo", "hígado de pollo")),
    ("Cárnicos Res", ("res", "carne de res", "bisteck", "lomo", "falda", "asado", "molida de res", "mondongo", "churrasco", "costilla de res")),
    ("Cárnicos Cerdo", ("cerdo", "chancho", "chuleta", "panceta", "bondiola", "costilla de cerdo", "lomo de cerdo", "pierna de cerdo")),
    ("Pescado", ("pescado", "tilapia", "marisco", "camaron", "camarón", "langostino", "pota", "calamar", "concha", "bonito", "jurel", "caballa", "salmon", "salmón", "trucha")),
    ("Huevos", ("huevo", "jaba")),
    ("Lacteos", ("leche", "queso", "mantequilla", "yogurt", "yogur", "crema de leche", "natilla", "manjar")),
    ("Insumos menores", ("ketchup", "mayonesa", "mostaza", "sustancia", "sazonador", "aji", "ají", "comino", "pimienta", "vinagre", "sillao", "caldo", "concentrado", "cerveza")),
    ("Kiosco", ("helado", "galleta", "gaseosa", "refresco", "caramelo", "chocolate", "wafer", "snack", "chicle", "jugo")),
    ("Frutas", ("platano", "plátano", "manzana", "naranja", "mandarina", "papaya", "piña", "pina", "uva", "fresa", "mango", "sandia", "sandía", "melon", "melón", "pera", "durazno", "limon", "limón", "palta")),
    ("Verduras", ("cebolla", "tomate", "papa", "zanahoria", "lechuga", "culantro", "perejil", "zapallo", "apio", "poro", "beterraga", "brocoli", "brócoli", "coliflor", "espinaca", "vainita", "choclo", "rocoto", "pepino", "nabo", "repollo")),
    ("Abarrotes", ("sal", "atun", "atún", "gelatina", "conserva", "maicena", "fecula", "fécula", "coco rallado", "esencia", "levadura seca", "polvo de hornear")),
]

CATALOGO_BASE = [
    {"insumo": "Arroz superior", "unidad": "saco 50kg", "rubro": "Arroz", "ultimo_precio": 165.0, "ultimo_proveedor": "MAKRO TRUX"},
    {"insumo": "Aceite vegetal", "unidad": "bidon 20L", "rubro": "Aceite", "ultimo_precio": 138.0, "ultimo_proveedor": "MAKRO TRUX"},
    {"insumo": "Azúcar rubia", "unidad": "saco 50kg", "rubro": "Azúcar", "ultimo_precio": 142.0, "ultimo_proveedor": "MAKRO TRUX"},
    {"insumo": "Papa blanca", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 2.4, "ultimo_proveedor": "SHUGUR"},
    {"insumo": "Cebolla roja", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 2.8, "ultimo_proveedor": "SHUGUR"},
    {"insumo": "Tomate italiano", "unidad": "kg", "rubro": "Verduras", "ultimo_precio": 3.2, "ultimo_proveedor": "SHUGUR"},
    {"insumo": "Pollo entero", "unidad": "kg", "rubro": "Cárnicos aves", "ultimo_precio": 9.8, "ultimo_proveedor": "SAN FERNANDO"},
    {"insumo": "Huevo rosado", "unidad": "jaba 30und", "rubro": "Huevos", "ultimo_precio": 15.5, "ultimo_proveedor": "YUGOCORP"},
    {"insumo": "Balón de gas 10kg", "unidad": "und", "rubro": "Gas", "ultimo_precio": 48.0, "ultimo_proveedor": "MAKRO TRUX"},
]


def _obtener_database_url() -> str:
    url = os.getenv("DATABASE_URL", "").strip()
    if url:
        return url
    try:
        if "postgres" in st.secrets and "url" in st.secrets["postgres"]:
            return str(st.secrets["postgres"]["url"]).strip()
        if "DATABASE_URL" in st.secrets:
            return str(st.secrets["DATABASE_URL"]).strip()
    except Exception:
        pass
    return ""


def get_conn():
    url = _obtener_database_url()
    if not url:
        raise RuntimeError("No se encontró DATABASE_URL en variables de entorno ni en st.secrets.")
    sslmode = "require" if "localhost" not in url and "127.0.0.1" not in url else "prefer"
    return psycopg2.connect(url, sslmode=sslmode, connect_timeout=5)


def normalizar_semana(valor: Any) -> str:
    if valor is None:
        return ""
    txt = str(valor).strip()
    if not txt or txt.lower() in {"nan", "none", "todas", "todos"}:
        return ""
    m = re.search(r"(\d{1,2})", txt)
    if not m:
        return ""
    return str(int(m.group(1)))


def _normalizar_anio(valor: Any, defecto: str = "2026") -> str:
    if valor is None:
        return defecto
    txt = str(valor).strip()
    m = re.search(r"(20\d{2})", txt)
    return m.group(1) if m else defecto


def _normalizar_nombre_operacion(nombre: Any) -> str:
    return re.sub(r"\s+", " ", str(nombre or "").strip().upper())


def _normalizar_texto_match(texto: Any) -> str:
    s = str(texto or "").lower().strip()
    s = (
        s.replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
    )
    return re.sub(r"\s+", " ", s)


def predecir_rubro_insumo(insumo: Any, proveedor: Any = "") -> tuple[str, str, float]:
    prov_norm = _normalizar_texto_match(proveedor)
    ins_norm = _normalizar_texto_match(insumo)

    if "santa isabel" in prov_norm:
        return ("Panaderia", "Proveedor SANTA ISABEL -> Panaderia", 0.96)

    for rubro, palabras in REGLAS_RUBRO_KEYWORDS:
        for kw in palabras:
            kw_norm = _normalizar_texto_match(kw)
            if kw_norm and (re.search(rf"\b{re.escape(kw_norm)}\b", ins_norm) or (kw_norm in ins_norm and len(kw_norm) >= 5)):
                return (rubro, f"Coincidencia '{kw}' -> {rubro}", 0.88)

    if any(k in ins_norm for k in ("gaseosa", "refresco", "bebida")) and "kiosco" in prov_norm:
        return ("Kiosco", "Bebida en proveedor Kiosco -> Kiosco", 0.82)

    return ("Insumos menores", "Predicción por defecto -> Insumos menores", 0.45)


def _asegurar_columnas_presupuestos(cur) -> None:
    cur.execute(
        """
        ALTER TABLE presupuestos
            ADD COLUMN IF NOT EXISTS anio VARCHAR(4) NOT NULL DEFAULT '2026',
            ADD COLUMN IF NOT EXISTS documentos_respaldo TEXT NOT NULL DEFAULT '',
            ADD COLUMN IF NOT EXISTS descuento NUMERIC(12,2) NOT NULL DEFAULT 0,
            ADD COLUMN IF NOT EXISTS total NUMERIC(12,2) NOT NULL DEFAULT 0,
            ADD COLUMN IF NOT EXISTS fecha_pago DATE NULL,
            ADD COLUMN IF NOT EXISTS metodo_pago VARCHAR(80) NOT NULL DEFAULT '',
            ADD COLUMN IF NOT EXISTS numero_factura VARCHAR(80) NOT NULL DEFAULT '';
        """
    )


def inicializar_bd() -> None:
    sql_tablas = """
    CREATE TABLE IF NOT EXISTS operaciones_maestro (
        nombre VARCHAR(80) PRIMARY KEY,
        activa BOOLEAN NOT NULL DEFAULT TRUE,
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS rubros_eerr (
        rubro VARCHAR(120) PRIMARY KEY,
        eerr VARCHAR(180) NOT NULL
    );

    CREATE TABLE IF NOT EXISTS proveedores_maestro (
        id SERIAL PRIMARY KEY,
        nombre VARCHAR(140) UNIQUE NOT NULL,
        es_verdura BOOLEAN NOT NULL DEFAULT FALSE,
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS catalogo_insumos (
        id SERIAL PRIMARY KEY,
        insumo VARCHAR(200) UNIQUE NOT NULL,
        unidad VARCHAR(40) NOT NULL DEFAULT 'und',
        rubro VARCHAR(120) NOT NULL DEFAULT 'Insumos menores',
        ultimo_precio NUMERIC(12,2) NOT NULL DEFAULT 0,
        ultimo_proveedor VARCHAR(140) NOT NULL DEFAULT '',
        actualizado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS ordenes_pedido (
        codigo VARCHAR(40) PRIMARY KEY,
        anio VARCHAR(4) NOT NULL DEFAULT '2026',
        proveedor VARCHAR(140) NOT NULL DEFAULT 'GENERAL',
        tipo_pedido VARCHAR(100) NOT NULL DEFAULT 'Insumos menores',
        centro_costo VARCHAR(60) NOT NULL DEFAULT 'ACP',
        fecha_pedido DATE NOT NULL DEFAULT CURRENT_DATE,
        semana_abastece VARCHAR(10) NOT NULL DEFAULT '0',
        observaciones TEXT NOT NULL DEFAULT '',
        estado VARCHAR(30) NOT NULL DEFAULT 'Pendiente',
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );

    CREATE TABLE IF NOT EXISTS ordenes_pedido_items (
        id SERIAL PRIMARY KEY,
        codigo_orden VARCHAR(40) NOT NULL REFERENCES ordenes_pedido(codigo) ON DELETE CASCADE,
        proveedor VARCHAR(140) NOT NULL DEFAULT '',
        insumo VARCHAR(200) NOT NULL,
        unidad VARCHAR(40) NOT NULL DEFAULT 'und',
        cantidad NUMERIC(12,2) NOT NULL DEFAULT 0,
        observaciones TEXT NOT NULL DEFAULT '',
        enviado_presupuesto BOOLEAN NOT NULL DEFAULT FALSE
    );

    CREATE TABLE IF NOT EXISTS presupuestos (
        id SERIAL PRIMARY KEY,
        anio VARCHAR(4) NOT NULL DEFAULT '2026',
        semana_abastece VARCHAR(10) NOT NULL DEFAULT '0',
        fecha_pedido DATE NOT NULL DEFAULT CURRENT_DATE,
        fecha_pago DATE NULL,
        estado_pago VARCHAR(30) NOT NULL DEFAULT 'Pendiente',
        metodo_pago VARCHAR(80) NOT NULL DEFAULT '',
        numero_factura VARCHAR(80) NOT NULL DEFAULT '',
        centro_costo VARCHAR(60) NOT NULL DEFAULT 'ACP',
        rubro VARCHAR(120) NOT NULL DEFAULT 'Insumos menores',
        proveedor VARCHAR(140) NOT NULL DEFAULT 'SIN PROVEEDOR',
        insumo VARCHAR(200) NOT NULL,
        unidad VARCHAR(40) NOT NULL DEFAULT 'und',
        cantidad NUMERIC(12,2) NOT NULL DEFAULT 0,
        precio NUMERIC(12,2) NOT NULL DEFAULT 0,
        descuento NUMERIC(12,2) NOT NULL DEFAULT 0,
        total NUMERIC(12,2) NOT NULL DEFAULT 0,
        documentos_respaldo TEXT NOT NULL DEFAULT '',
        creado_en TIMESTAMP NOT NULL DEFAULT NOW()
    );
    """

    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute(sql_tablas)
            _asegurar_columnas_presupuestos(cur)
            for op in CENTROS_COSTO:
                cur.execute(
                    """
                    INSERT INTO operaciones_maestro (nombre, activa)
                    VALUES (%s, TRUE)
                    ON CONFLICT (nombre) DO NOTHING
                    """,
                    (_normalizar_nombre_operacion(op),),
                )
            # Elimina cualquier rubro antiguo y deja solo los 23 oficiales
            cur.execute("DELETE FROM rubros_eerr WHERE rubro <> ALL(%s);", (RUBROS_OFICIALES,))
            for rub, eerr in RUBROS_EERR_BASE.items():
                cur.execute(
                    """
                    INSERT INTO rubros_eerr (rubro, eerr)
                    VALUES (%s, %s)
                    ON CONFLICT (rubro) DO UPDATE SET eerr = EXCLUDED.eerr
                    """,
                    (rub, eerr),
                )
            for prov in PROVEEDORES_MAESTROS:
                cur.execute(
                    """
                    INSERT INTO proveedores_maestro (nombre, es_verdura)
                    VALUES (%s, FALSE)
                    ON CONFLICT (nombre) DO NOTHING
                    """,
                    (prov,),
                )
            for item in CATALOGO_BASE:
                cur.execute(
                    """
                    INSERT INTO catalogo_insumos (insumo, unidad, rubro, ultimo_precio, ultimo_proveedor)
                    VALUES (%s, %s, %s, %s, %s)
                    ON CONFLICT (insumo) DO NOTHING
                    """,
                    (item["insumo"], item["unidad"], item["rubro"], item["ultimo_precio"], item["ultimo_proveedor"]),
                )
        conn.commit()


@st.cache_resource(show_spinner=False)
def _inicializar_bd_una_vez() -> bool:
    try:
        inicializar_bd()
        return True
    except Exception:
        return False


def _asegurar_inicializado() -> None:
    _inicializar_bd_una_vez()


def obtener_operaciones_actuales() -> list[str]:
    ops: list[str] = []
    eliminadas_sesion = set(st.session_state.get("operaciones_eliminadas_sesion") or [])

    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT nombre FROM operaciones_maestro WHERE activa = TRUE ORDER BY nombre")
                for (n,) in cur.fetchall():
                    limpio = _normalizar_nombre_operacion(n)
                    if limpio and limpio not in eliminadas_sesion and limpio not in ops:
                        ops.append(limpio)
    except Exception:
        for base in CENTROS_COSTO:
            limpio = _normalizar_nombre_operacion(base)
            if limpio and limpio not in eliminadas_sesion and limpio not in ops:
                ops.append(limpio)

    for extra in st.session_state.get("operaciones_creadas_sesion") or []:
        limpio = _normalizar_nombre_operacion(extra)
        if limpio and limpio not in eliminadas_sesion and limpio not in ops:
            ops.append(limpio)

    return ops or ["ACP"]


def registrar_nueva_operacion(nombre: str) -> str:
    limpio = _normalizar_nombre_operacion(nombre)
    if not limpio or limpio in {"NAN", "NONE", "TODAS", "TODOS"}:
        return ""
    eliminadas = st.session_state.setdefault("operaciones_eliminadas_sesion", [])
    if limpio in eliminadas:
        eliminadas.remove(limpio)
    creadas = st.session_state.setdefault("operaciones_creadas_sesion", [])
    if limpio not in creadas:
        creadas.append(limpio)
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO operaciones_maestro (nombre, activa)
                    VALUES (%s, TRUE)
                    ON CONFLICT (nombre) DO UPDATE SET activa = TRUE
                    """,
                    (limpio,),
                )
            conn.commit()
    except Exception:
        pass
    return limpio


def eliminar_operacion(nombre: str) -> bool:
    limpio = _normalizar_nombre_operacion(nombre)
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
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("UPDATE operaciones_maestro SET activa = FALSE WHERE nombre = %s", (limpio,))
            conn.commit()
    except Exception:
        pass
    return True


def obtener_eerr(rubro: str) -> str:
    r = str(rubro or "").strip()
    return RUBROS_EERR_BASE.get(r, "Costo de ventas - Materia prima")


def obtener_rubros_actuales() -> list[str]:
    return list(RUBROS_OFICIALES)


def registrar_nuevo_rubro(nombre: str, eerr: str = "Costo de ventas - Materia prima") -> str:
    limpio = str(nombre or "").strip()
    return limpio if limpio in RUBROS_EERR_BASE else "Insumos menores"


def registrar_proveedor_en_sesion(nombre: str, es_verdura: bool = False) -> str:
    limpio = str(nombre or "").strip().upper()
    if not limpio or limpio in {"NAN", "NONE"}:
        return ""
    if limpio == "MAKRO":
        limpio = "MAKRO TRUX"
    elif limpio == "MAKRI CIX":
        limpio = "MAKRO CIX"
    destino = "proveedores_verduras_sesion" if es_verdura else "proveedores_creados_sesion"
    lista = st.session_state.setdefault(destino, [])
    if limpio not in lista:
        lista.append(limpio)
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute(
                    """
                    INSERT INTO proveedores_maestro (nombre, es_verdura)
                    VALUES (%s, %s)
                    ON CONFLICT (nombre) DO UPDATE
                    SET es_verdura = proveedores_maestro.es_verdura OR EXCLUDED.es_verdura
                    """,
                    (limpio, bool(es_verdura)),
                )
            conn.commit()
    except Exception:
        pass
    return limpio


def obtener_proveedores_pedidos() -> list[str]:
    provs = list(PROVEEDORES_MAESTROS)
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT nombre FROM proveedores_maestro WHERE es_verdura = FALSE ORDER BY nombre")
                for (n,) in cur.fetchall():
                    if n and n not in provs:
                        provs.append(str(n))
    except Exception:
        pass
    for n in st.session_state.get("proveedores_creados_sesion") or []:
        if n and n not in provs:
            provs.append(n)
    return provs


def obtener_proveedores_verduras() -> list[str]:
    provs = []
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT nombre FROM proveedores_maestro WHERE es_verdura = TRUE ORDER BY nombre")
                for (n,) in cur.fetchall():
                    if n and n not in provs:
                        provs.append(str(n))
    except Exception:
        pass
    for n in st.session_state.get("proveedores_verduras_sesion") or []:
        if n and n not in provs:
            provs.append(n)
    return provs


def obtener_catalogo() -> list[dict[str, Any]]:
    catalogo = [dict(x) for x in CATALOGO_BASE]
    mapa = {x["insumo"].lower(): i for i, x in enumerate(catalogo)}
    try:
        _asegurar_inicializado()
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute("SELECT insumo, unidad, rubro, ultimo_precio, ultimo_proveedor FROM catalogo_insumos ORDER BY insumo")
                for row in cur.fetchall():
                    rub_raw = str(row["rubro"] or "").strip()
                    rub_val = rub_raw if rub_raw in RUBROS_EERR_BASE else predecir_rubro_insumo(row["insumo"], row["ultimo_proveedor"])[0]
                    entry = {
                        "insumo": str(row["insumo"]),
                        "unidad": str(row["unidad"] or "und"),
                        "rubro": rub_val,
                        "ultimo_precio": float(row["ultimo_precio"] or 0.0),
                        "ultimo_proveedor": str(row["ultimo_proveedor"] or ""),
                    }
                    k = entry["insumo"].lower()
                    if k in mapa:
                        catalogo[mapa[k]] = entry
                    else:
                        catalogo.append(entry)
    except Exception:
        pass
    return catalogo


def obtener_memoria_predictiva() -> dict[str, dict[str, Any]]:
    mem: dict[str, dict[str, Any]] = {}
    for item in obtener_catalogo():
        mem[item["insumo"]] = {
            "unidad": item["unidad"],
            "rubro": item["rubro"],
            "ultimo_precio": float(item["ultimo_precio"] or 0.0),
            "ultimo_proveedor": item["ultimo_proveedor"],
        }
    return mem


def guardar_orden_pedido(
    proveedor: str,
    tipo_pedido: str,
    centro_costo: str,
    fecha_pedido: date,
    semana_abastece: str,
    observaciones: str,
    items: list[dict[str, Any]],
    enlazar_presupuesto: bool = True,
    anio: str | None = None,
) -> str:
    _asegurar_inicializado()
    anio_val = _normalizar_anio(anio or (fecha_pedido.year if fecha_pedido else "2026"))
    sem_val = normalizar_semana(semana_abastece) or "0"
    op_val = _normalizar_nombre_operacion(centro_costo or "ACP") or "ACP"
    fecha_val = fecha_pedido or date.today()
    prov_gral = str(proveedor or "").strip() or "GENERAL"

    with get_conn() as conn:
        with conn.cursor() as cur:
            _asegurar_columnas_presupuestos(cur)
            cur.execute("SELECT COUNT(*) FROM ordenes_pedido WHERE anio = %s", (anio_val,))
            corr = int(cur.fetchone()[0] or 0) + 1
            codigo = f"OP-{anio_val}-S{sem_val}-{corr:04d}"

            cur.execute(
                """
                INSERT INTO ordenes_pedido (
                    codigo, anio, proveedor, tipo_pedido, centro_costo,
                    fecha_pedido, semana_abastece, observaciones, estado
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, 'Pendiente')
                """,
                (codigo, anio_val, prov_gral, str(tipo_pedido or "Insumos menores").strip() or "Insumos menores", op_val, fecha_val, sem_val, str(observaciones or "").strip()),
            )

            for it in items:
                ins = str(it.get("insumo") or "").strip()
                if not ins:
                    continue
                prov_i = str(it.get("proveedor") or prov_gral or "SIN PROVEEDOR").strip() or "SIN PROVEEDOR"
                und_i = str(it.get("unidad") or "und").strip() or "und"
                cant_i = float(it.get("cantidad") or 0.0)
                obs_i = str(it.get("observaciones") or "").strip()
                rub_pred = predecir_rubro_insumo(ins, prov_i)[0]

                cur.execute(
                    """
                    INSERT INTO ordenes_pedido_items (codigo_orden, proveedor, insumo, unidad, cantidad, observaciones, enviado_presupuesto)
                    VALUES (%s, %s, %s, %s, %s, %s, %s)
                    """,
                    (codigo, prov_i, ins, und_i, cant_i, obs_i, bool(enlazar_presupuesto)),
                )
                if enlazar_presupuesto:
                    cur.execute(
                        """
                        INSERT INTO presupuestos (
                            anio, semana_abastece, fecha_pedido, estado_pago, metodo_pago,
                            numero_factura, centro_costo, rubro, proveedor, insumo,
                            unidad, cantidad, precio, descuento, total, documentos_respaldo
                        )
                        VALUES (%s, %s, %s, 'Pendiente', '', '', %s, %s, %s, %s, %s, %s, 0, 0, 0, %s)
                        """,
                        (anio_val, sem_val, fecha_val, op_val, rub_pred, prov_i, ins, und_i, cant_i, f"Orden {codigo} | {obs_i}".strip(" |")),
                    )
        conn.commit()
    return codigo


def consultar_historial_ordenes(anio: str | None = None) -> list[dict[str, Any]]:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if anio and anio != "Todos":
                cur.execute("SELECT * FROM ordenes_pedido WHERE anio = %s ORDER BY creado_en DESC", (_normalizar_anio(anio),))
            else:
                cur.execute("SELECT * FROM ordenes_pedido ORDER BY creado_en DESC")
            return [dict(r) for r in cur.fetchall()]


def actualizar_historial_orden(codigo: str, estado: str, observaciones: str = "") -> None:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("UPDATE ordenes_pedido SET estado = %s, observaciones = %s WHERE codigo = %s", (estado, observaciones, codigo))
        conn.commit()


def obtener_pendientes_orden_para_presupuesto(anio: str | None = None) -> list[dict[str, Any]]:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor(cursor_factory=RealDictCursor) as cur:
            if anio and anio != "Todos":
                cur.execute(
                    """
                    SELECT i.*, o.anio, o.semana_abastece, o.centro_costo, o.fecha_pedido
                    FROM ordenes_pedido_items i
                    JOIN ordenes_pedido o ON o.codigo = i.codigo_orden
                    WHERE i.enviado_presupuesto = FALSE AND o.anio = %s
                    ORDER BY i.id ASC
                    """,
                    (_normalizar_anio(anio),),
                )
            else:
                cur.execute(
                    """
                    SELECT i.*, o.anio, o.semana_abastece, o.centro_costo, o.fecha_pedido
                    FROM ordenes_pedido_items i
                    JOIN ordenes_pedido o ON o.codigo = i.codigo_orden
                    WHERE i.enviado_presupuesto = FALSE
                    ORDER BY i.id ASC
                    """
                )
            return [dict(r) for r in cur.fetchall()]


def marcar_pendientes_presupuesto_completados(ids_items: list[int]) -> None:
    if not ids_items:
        return
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("UPDATE ordenes_pedido_items SET enviado_presupuesto = TRUE WHERE id = ANY(%s)", (list(ids_items),))
        conn.commit()


def guardar_presupuesto_filas(filas: list[dict[str, Any]], anio_def: str = "2026") -> int:
    if not filas:
        return 0
    _asegurar_inicializado()
    anio_fallback = _normalizar_anio(anio_def)
    insertadas = 0

    def _safe_str(v: Any, default: str = "") -> str:
        if v is None:
            return default
        s = str(v).strip()
        return default if s.lower() in {"nan", "none", "nat"} else s

    def _safe_float(v: Any, default: float = 0.0) -> float:
        if v is None or v == "":
            return default
        try:
            val = float(v)
            return default if val != val else val
        except Exception:
            return default

    sql_insert = """
        INSERT INTO presupuestos (
            anio, semana_abastece, fecha_pedido, fecha_pago, estado_pago,
            metodo_pago, numero_factura, centro_costo, rubro, proveedor,
            insumo, unidad, cantidad, precio, descuento, total, documentos_respaldo
        )
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
    """

    with get_conn() as conn:
        with conn.cursor() as cur:
            for f in filas:
                if not isinstance(f, dict):
                    continue
                ins = _safe_str(f.get("insumo") or f.get("INSUMO") or f.get("Insumo"), "")
                if not ins:
                    continue
                anio_val = _normalizar_anio(f.get("anio") or f.get("AÑO") or anio_fallback) or "2026"
                sem_val = normalizar_semana(f.get("semana_abastece") or f.get("SEM")) or "0"
                op_val = _normalizar_nombre_operacion(f.get("centro_costo") or f.get("OP") or "ACP") or "ACP"
                prov_val = _safe_str(f.get("proveedor") or f.get("PROVEEDOR"), "SIN PROVEEDOR") or "SIN PROVEEDOR"
                rub_raw = _safe_str(f.get("rubro") or f.get("RUBRO"), "")
                rub_val = rub_raw if rub_raw in RUBROS_EERR_BASE else predecir_rubro_insumo(ins, prov_val)[0]
                und_val = _safe_str(f.get("unidad") or f.get("UM") or f.get("UNIDAD"), "und") or "und"
                cant_val = max(0.0, _safe_float(f.get("cantidad") if "cantidad" in f else f.get("CANT"), 0.0))
                prec_val = max(0.0, _safe_float(f.get("precio") if "precio" in f else f.get("PRECIO"), 0.0))
                desc_val = max(0.0, _safe_float(f.get("descuento") if "descuento" in f else f.get("DESCUENTO"), 0.0))
                tot_raw = f.get("total") if "total" in f else f.get("TOTAL")
                tot_val = max(0.0, _safe_float(tot_raw, round((cant_val * prec_val) - desc_val, 2)))
                fac_val = _safe_str(f.get("numero_factura") or f.get("FACTURA") or f.get("NÚMERO DE FACTURA"), "")
                met_val = _safe_str(f.get("metodo_pago") or f.get("MÉTODO PAGO"), "")
                est_raw = _safe_str(f.get("estado_pago") or f.get("ESTADO PAGO"), "Pendiente")
                est_val = "Pendiente" if not met_val else (est_raw if est_raw in ESTADOS_PAGO else "Cancelado")
                fecha_ped = f.get("fecha_pedido") if isinstance(f.get("fecha_pedido"), date) else date.today()
                fecha_pag = f.get("fecha_pago") if (isinstance(f.get("fecha_pago"), date) and est_val == "Cancelado") else None
                obs_val = _safe_str(f.get("documentos_respaldo") or f.get("OBSERVACIONES"), "")

                cur.execute(
                    sql_insert,
                    (anio_val, sem_val, fecha_ped, fecha_pag, est_val, met_val, fac_val, op_val, rub_val, prov_val, ins, und_val, cant_val, prec_val, desc_val, tot_val, obs_val),
                )
                insertadas += 1
        conn.commit()
    return insertadas


def consultar_presupuestos(
    semana: str = "Todas",
    proveedor: str = "Todos",
    centro_costo: str = "Todos",
    metodo_pago: str = "Todos",
    estado_pago: str = "Todos",
    anio: str = "Todos",
) -> list[dict[str, Any]]:
    _asegurar_inicializado()
    filtros = []
    params: list[Any] = []
    if anio and anio != "Todos":
        filtros.append("COALESCE(anio, '2026') = %s")
        params.append(_normalizar_anio(anio))
    if semana and semana != "Todas":
        sem_n = normalizar_semana(semana)
        if sem_n:
            filtros.append("semana_abastece = %s")
            params.append(sem_n)
    if proveedor and proveedor != "Todos":
        filtros.append("UPPER(proveedor) = UPPER(%s)")
        params.append(str(proveedor).strip())
    if centro_costo and centro_costo != "Todos":
        filtros.append("UPPER(centro_costo) = UPPER(%s)")
        params.append(str(centro_costo).strip())
    if metodo_pago and metodo_pago != "Todos":
        filtros.append("metodo_pago = %s")
        params.append(str(metodo_pago).strip())
    if estado_pago and estado_pago != "Todos":
        filtros.append("estado_pago = %s")
        params.append(str(estado_pago).strip())

    where_sql = ("WHERE " + " AND ".join(filtros)) if filtros else ""
    sql = f"SELECT * FROM presupuestos {where_sql} ORDER BY id DESC LIMIT 1000"
    try:
        with get_conn() as conn:
            with conn.cursor(cursor_factory=RealDictCursor) as cur:
                cur.execute(sql, params)
                return [dict(r) for r in cur.fetchall()]
    except Exception:
        return []


def obtener_semanas_presupuestos(anio: str | None = None) -> list[str]:
    _asegurar_inicializado()
    try:
        with get_conn() as conn:
            with conn.cursor() as cur:
                cur.execute("SELECT DISTINCT semana_abastece FROM presupuestos ORDER BY semana_abastece DESC LIMIT 60")
                sems = []
                for (s,) in cur.fetchall():
                    n = normalizar_semana(s)
                    if n and n not in sems:
                        sems.append(n)
                return sems
    except Exception:
        return []


def eliminar_presupuesto_por_id(registro_id: int) -> None:
    _asegurar_inicializado()
    with get_conn() as conn:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM presupuestos WHERE id = %s", (int(registro_id),))
        conn.commit()
