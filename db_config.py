# ----------------------------------------------------
# NOMBRE DEL ARCHIVO: db_config.py (CON MÚLTIPLES SEDES EDITABLES)
# ----------------------------------------------------

import fdb
import tkinter.messagebox as messagebox
import logging
import os
import json

# ================== LOGGING EN CARPETA SEGURA ==================

# Carpeta de datos de la app (SIEMPRE ESCRIBIBLE, incluso en .exe)
APPDATA = os.getenv("APPDATA") or os.path.expanduser("~")
APPDIR = os.path.join(APPDATA, "Tecnoequipark")
os.makedirs(APPDIR, exist_ok=True)

LOG_FILE = os.path.join(APPDIR, "sistema_vehicular.log")

logging.basicConfig(
    filename=LOG_FILE,
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logging.info("--- Nuevo inicio de aplicación ---")

# ================== ARCHIVO JSON DE SEDES ==================

# AHORA EL JSON SE GUARDA EN APPDIR (NO JUNTO AL .EXE)
SEDES_JSON_FILE = os.path.join(APPDIR, "sedes_config.json")

# Sedes por defecto si no existe el JSON
DEFAULT_SEDES_CONFIG = {
    "La Flora": {"host": "10.10.200.90", "port": 3050},
    "San Fernando": {"host": "192.168.1.90", "port": 3050},
    "local": {"host": "127.0.0.1", "port": 3050},
    "Victoria": {"host": "10.10.230.90", "port": 3050}
}

# Configuración Base (Común a todas las sedes)
DB_BASE_CONFIG = {
    'database': r'C:\Firebird\Data\EvoPARK.FDB',
    'user': 'SYSDBA',
    'password': '2ACCESS4',
    'charset': 'UTF8'
}

TABLA_VEHICULOS = 'TB$VEHICULOS'


def _cargar_sedes_desde_json():
    """
    Carga las sedes desde sedes_config.json (ubicado en APPDIR).
    Si no existe, lo crea con valores por defecto.
    """
    if not os.path.exists(SEDES_JSON_FILE):
        try:
            with open(SEDES_JSON_FILE, "w", encoding="utf-8") as f:
                json.dump(DEFAULT_SEDES_CONFIG, f, indent=4, ensure_ascii=False)
            logging.info("Archivo sedes_config.json creado con sedes por defecto.")
            return DEFAULT_SEDES_CONFIG.copy()
        except Exception as e:
            logging.error(f"No se pudo crear sedes_config.json: {e}")
            return DEFAULT_SEDES_CONFIG.copy()

    try:
        with open(SEDES_JSON_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            raise ValueError("El formato de sedes_config.json no es válido.")
        return data
    except Exception as e:
        logging.error(f"Error leyendo sedes_config.json: {e}. Se usarán las sedes por defecto.")
        return DEFAULT_SEDES_CONFIG.copy()


# =========== VARIABLES GLOBALES QUE USA TODO EL SISTEMA ===========

SEDES_CONFIG = _cargar_sedes_desde_json()

# OJO: esta lista se actualiza IN-PLACE para que otros módulos vean los cambios
SEDES_DISPONIBLES = list(SEDES_CONFIG.keys())


def _refrescar_sedes_disponibles():
    """Actualiza la lista global SEDES_DISPONIBLES in-place (sin cambiar la referencia)."""
    SEDES_DISPONIBLES.clear()
    SEDES_DISPONIBLES.extend(SEDES_CONFIG.keys())
    logging.info(f"SEDES_DISPONIBLES refrescado: {SEDES_DISPONIBLES}")


def _guardar_sedes_a_json():
    """Guarda SEDES_CONFIG en sedes_config.json y refresca SEDES_DISPONIBLES."""
    try:
        with open(SEDES_JSON_FILE, "w", encoding="utf-8") as f:
            json.dump(SEDES_CONFIG, f, indent=4, ensure_ascii=False)
        logging.info("SEDES_CONFIG guardado correctamente en sedes_config.json.")
    except Exception as e:
        logging.error(f"Error guardando sedes_config.json: {e}")
    finally:
        _refrescar_sedes_disponibles()


# ================== FUNCIONES PÚBLICAS PARA EL DASHBOARD/LOGIN ==================

def get_sedes_config():
    """Devuelve una copia del diccionario de sedes."""
    return dict(SEDES_CONFIG)


def add_or_update_sede(nombre: str, host: str, port: int, user: str = None, password: str = None):
    """
    Crea o actualiza una sede.
    - nombre: nombre visible de la sede (clave)
    - host: IP o hostname del servidor Firebird
    - port: puerto (int)
    - user / password: opcionales, si quieres tener credenciales por sede.
    """
    if not nombre:
        raise ValueError("El nombre de la sede no puede estar vacío.")
    if not host:
        raise ValueError("El host/IP no puede estar vacío.")

    try:
        port = int(port)
    except Exception:
        raise ValueError("El puerto debe ser un número entero.")

    if not user:
        user = DB_BASE_CONFIG["user"]
    if not password:
        password = DB_BASE_CONFIG["password"]

    SEDES_CONFIG[nombre] = {"host": host, "port": port, "user": user, "password": password}
    logging.info(f"Sede '{nombre}' creada/actualizada: {host}:{port}, user={user}")
    _guardar_sedes_a_json()


def delete_sede(nombre: str):
    """Elimina una sede por nombre y guarda cambios en JSON."""
    if nombre in SEDES_CONFIG:
        SEDES_CONFIG.pop(nombre)
        logging.info(f"Sede '{nombre}' eliminada.")
        _guardar_sedes_a_json()
    else:
        logging.warning(f"Intento de eliminar sede inexistente: {nombre}")


# ================== CONEXIÓN A FIREBIRD ==================

def conectar_firebird(nombre_sede):
    """
    Establece la conexión usando la configuración específica de la sede.
    Si no se encuentra la sede, devuelve None.
    """
    if nombre_sede not in SEDES_CONFIG:
        logging.error(f"Sede '{nombre_sede}' no encontrada.")
        messagebox.showerror("Error de conexión", f"La sede '{nombre_sede}' no existe.")
        return None

    sede_conf = SEDES_CONFIG[nombre_sede]

    DB_FINAL_CONFIG = DB_BASE_CONFIG.copy()
    DB_FINAL_CONFIG.update({
        "host": sede_conf.get("host", "127.0.0.1"),
        "port": sede_conf.get("port", 3050),
        "user": sede_conf.get("user", DB_BASE_CONFIG["user"]),
        "password": sede_conf.get("password", DB_BASE_CONFIG["password"]),
    })

    try:
        logging.info(f"Intentando conectar a {nombre_sede} ({DB_FINAL_CONFIG['host']}:{DB_FINAL_CONFIG['port']})")
        conn = fdb.connect(**DB_FINAL_CONFIG)
        logging.info("Conexión a Firebird establecida exitosamente.")
        return conn
    except fdb.Error as e:
        error_msg = (
            f"❌ ERROR: Falló la conexión a Firebird en {nombre_sede}.\n"
            f"Error detallado: {e}"
        )
        logging.error(error_msg)
        messagebox.showerror("Error de conexión", error_msg)
        return None
