import hashlib
import json
import os
import secrets
from typing import Optional

USUARIOS_LOCAL_PATH = os.path.join(os.path.dirname(__file__), "usuarios_erp.json")

# Base inicial de usuarios (puedes reemplazar/ampliar con los DNIs autorizados)
USUARIOS_SEMILLA = {
    "70000000": {
        "dni": "70000000",
        "nombres": "Antonio",
        "apellido_paterno": "Guanilo",
        "rol": "ADMIN",
        "activo": True,
        "password_inicial": "Fosso2026*",
    },
}


def _hash_password(password: str, salt: Optional[str] = None) -> tuple[str, str]:
    salt_hex = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt_hex.encode("utf-8"), 120_000).hex()
    return salt_hex, digest


def extraer_nombre_y_apellido(nombre_completo: str) -> str:
    partes = [p.strip() for p in str(nombre_completo or "").split() if p.strip()]
    if not partes:
        return "Usuario"
    if len(partes) == 1:
        return partes[0].capitalize()
    return f"{partes[0].capitalize()} {partes[1].capitalize()}"


def _cargar_usuarios_local() -> dict[str, dict]:
    if os.path.exists(USUARIOS_LOCAL_PATH):
        try:
            with open(USUARIOS_LOCAL_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict) and data:
                    return data
        except Exception:
            pass

    creados: dict[str, dict] = {}
    for dni, info in USUARIOS_SEMILLA.items():
        salt, pwd_hash = _hash_password(info["password_inicial"])
        creados[dni] = {
            "dni": dni,
            "nombres": info["nombres"],
            "apellido_paterno": info["apellido_paterno"],
            "rol": info.get("rol", "LOGISTICA"),
            "activo": bool(info.get("activo", True)),
            "salt": salt,
            "password_hash": pwd_hash,
        }
    _guardar_usuarios_local(creados)
    return creados


def _guardar_usuarios_local(usuarios: dict[str, dict]) -> None:
    try:
        with open(USUARIOS_LOCAL_PATH, "w", encoding="utf-8") as f:
            json.dump(usuarios, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def obtener_usuario_por_dni(dni: str, db_module=None) -> Optional[dict]:
    dni_limpio = "".join(ch for ch in str(dni or "") if ch.isdigit())
    if not dni_limpio:
        return None

    # 1) Intentar Supabase si db.py expone helpers de usuarios
    if db_module is not None:
        fn_get = getattr(db_module, "obtener_usuario_erp_bd", None)
        if callable(fn_get):
            try:
                rec = fn_get(dni_limpio)
                if isinstance(rec, dict) and rec.get("dni"):
                    return rec
            except Exception:
                pass

    # 2) Fallback local / semilla
    usuarios = _cargar_usuarios_local()
    return usuarios.get(dni_limpio)


def verificar_credenciales(dni: str, password: str, db_module=None) -> tuple[bool, str, Optional[dict]]:
    dni_limpio = "".join(ch for ch in str(dni or "") if ch.isdigit())
    if len(dni_limpio) < 8:
        return False, "Ingresa un DNI válido de 8 dígitos.", None
    if not password:
        return False, "Ingresa tu contraseña.", None

    user = obtener_usuario_por_dni(dni_limpio, db_module=db_module)
    if not user:
        return False, "DNI no autorizado en el sistema.", None
    if not user.get("activo", True):
        return False, "Este usuario se encuentra inactivo.", None

    salt = user.get("salt", "")
    expected = user.get("password_hash", "")
    _, calc = _hash_password(password, salt=salt)
    if not secrets.compare_digest(calc, expected):
        return False, "Contraseña incorrecta.", None

    display_name = f"{str(user.get('nombres', '')).strip()} {str(user.get('apellido_paterno', '')).strip()}".strip()
    user_out = dict(user)
    user_out["nombre_saludo"] = extraer_nombre_y_apellido(display_name)
    return True, "OK", user_out


def cambiar_password_usuario(dni: str, password_actual: str, password_nueva: str, db_module=None) -> tuple[bool, str]:
    ok, msg, user = verificar_credenciales(dni, password_actual, db_module=db_module)
    if not ok or not user:
        return False, msg

    if len(password_nueva or "") < 6:
        return False, "La nueva contraseña debe tener al menos 6 caracteres."
    if password_nueva == password_actual:
        return False, "La nueva contraseña debe ser diferente a la actual."

    dni_limpio = "".join(ch for ch in str(dni or "") if ch.isdigit())
    new_salt, new_hash = _hash_password(password_nueva)

    # 1) Actualizar en Supabase si existe helper
    if db_module is not None:
        fn_upd = getattr(db_module, "actualizar_password_usuario_erp_bd", None)
        if callable(fn_upd):
            try:
                if fn_upd(dni_limpio, new_salt, new_hash):
                    return True, "Contraseña actualizada correctamente."
            except Exception:
                pass

    # 2) Actualizar en archivo local
    usuarios = _cargar_usuarios_local()
    if dni_limpio in usuarios:
        usuarios[dni_limpio]["salt"] = new_salt
        usuarios[dni_limpio]["password_hash"] = new_hash
        _guardar_usuarios_local(usuarios)
        return True, "Contraseña actualizada correctamente."

    return False, "No se pudo actualizar la contraseña."
