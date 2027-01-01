import hashlib
import json
import os
import re

USUARIOS_FILE = os.path.join(os.path.dirname(__file__), "usuarios_erp.json")

# Lista autorizada inicial (solo estos DNI pueden ingresar; luego agregaremos más)
USUARIOS_AUTORIZADOS_INICIALES = {
    "74092145": {
        "dni": "74092145",
        "nombre_completo": "ANTONIO GIOVANNI GUANILO GONZALES",
        "nombre_saludo": "ANTONIO GIOVANNI GUANILO GONZALES",
        "rol": "ADMIN_LOGISTICA",
        "activo": True,
        "password_inicial": "A123FOSSO@",
    },
}


def _hash_password(password: str, salt: str) -> str:
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000)
    return dk.hex()


def _crear_registro_usuario(meta: dict, password_plano: str | None = None) -> dict:
    pwd = password_plano if password_plano is not None else meta["password_inicial"]
    salt = hashlib.sha256(f"fosso-salt-{meta['dni']}".encode("utf-8")).hexdigest()[:32]
    return {
        "dni": meta["dni"],
        "nombre_completo": meta["nombre_completo"],
        "nombre_saludo": meta.get("nombre_saludo") or meta["nombre_completo"],
        "rol": meta.get("rol", "USUARIO"),
        "activo": bool(meta.get("activo", True)),
        "salt": salt,
        "password_hash": _hash_password(pwd, salt),
    }


def _cargar_usuarios_disco() -> dict[str, dict]:
    usuarios: dict[str, dict] = {}
    for dni, meta in USUARIOS_AUTORIZADOS_INICIALES.items():
        usuarios[dni] = _crear_registro_usuario(meta)

    if os.path.exists(USUARIOS_FILE):
        try:
            with open(USUARIOS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                for dni_raw, rec in data.items():
                    dni = re.sub(r"\D", "", str(dni_raw or ""))
                    # Solo se permiten DNI autorizados en la lista inicial
                    if dni in USUARIOS_AUTORIZADOS_INICIALES and isinstance(rec, dict):
                        base = usuarios[dni].copy()
                        if rec.get("salt") and rec.get("password_hash"):
                            base["salt"] = rec["salt"]
                            base["password_hash"] = rec["password_hash"]
                        if rec.get("nombre_completo"):
                            base["nombre_completo"] = rec["nombre_completo"]
                            base["nombre_saludo"] = rec.get("nombre_saludo") or rec["nombre_completo"]
                        if "activo" in rec:
                            base["activo"] = bool(rec["activo"])
                        usuarios[dni] = base
        except Exception:
            pass
    return usuarios


def _guardar_usuarios_disco(usuarios: dict[str, dict]) -> None:
    try:
        with open(USUARIOS_FILE, "w", encoding="utf-8") as f:
            json.dump(usuarios, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def verificar_credenciales(dni: str, password: str, db_module=None):
    dni_limpio = re.sub(r"\D", "", str(dni or ""))
    pwd = str(password or "")

    if not dni_limpio or not pwd:
        return False, "Ingresa tu DNI y contraseña.", None

    usuarios = _cargar_usuarios_disco()
    usr = usuarios.get(dni_limpio)
    if not usr or not usr.get("activo", True):
        return False, "DNI no autorizado en el sistema FOSSO ERP.", None

    hash_calc = _hash_password(pwd, usr["salt"])
    if hash_calc != usr.get("password_hash"):
        return False, "Contraseña incorrecta.", None

    sesion_usr = {
        "dni": usr["dni"],
        "nombre_completo": usr["nombre_completo"],
        "nombre_saludo": usr.get("nombre_saludo") or usr["nombre_completo"],
        "rol": usr.get("rol", "USUARIO"),
    }
    return True, "Acceso autorizado.", sesion_usr


def cambiar_password_usuario(dni: str, password_actual: str, password_nueva: str, db_module=None):
    dni_limpio = re.sub(r"\D", "", str(dni or ""))
    pwd_act = str(password_actual or "")
    pwd_new = str(password_nueva or "")

    if not dni_limpio or not pwd_act or not pwd_new:
        return False, "Completa DNI, contraseña actual y nueva contraseña."

    if len(pwd_new) < 6:
        return False, "La nueva contraseña debe tener al menos 6 caracteres."

    usuarios = _cargar_usuarios_disco()
    usr = usuarios.get(dni_limpio)
    if not usr or not usr.get("activo", True):
        return False, "DNI no autorizado en el sistema FOSSO ERP."

    if _hash_password(pwd_act, usr["salt"]) != usr.get("password_hash"):
        return False, "La contraseña actual es incorrecta."

    meta = USUARIOS_AUTORIZADOS_INICIALES[dni_limpio]
    usuarios[dni_limpio] = _crear_registro_usuario(meta, password_plano=pwd_new)
    _guardar_usuarios_disco(usuarios)
    return True, "Contraseña actualizada correctamente."
