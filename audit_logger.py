import os
import logging
from datetime import datetime
from audit_config import *

# ================== CREAR RUTA ==================
def get_log_path():
    now = datetime.now()
    year = str(now.year)
    month = now.strftime("%m_%B")
    dayfile = now.strftime("%Y-%m-%d_%H-%M.log")

    path = os.path.join(BASE_LOG_DIR, year, month)
    os.makedirs(path, exist_ok=True)

    return os.path.join(path, dayfile)

LOG_FILE = get_log_path()

logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    encoding="utf-8"
)

# ================== API DE AUDITORÍA ==================
def audit(evento, usuario=None, modulo=None, detalle=None):
    if not AUDITORIA_ACTIVA:
        return

    msg = f"EVENTO={evento}"
    if usuario: msg += f" | USER={usuario}"
    if modulo: msg += f" | MODULO={modulo}"
    if detalle: msg += f" | DETALLE={detalle}"

    logging.info(msg)
