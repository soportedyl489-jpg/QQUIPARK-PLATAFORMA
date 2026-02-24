import shutil
import os
from audit_config import *
from audit_logger import LOG_FILE

def enviar_a_onedrive():
    if not ENVIAR_A_ONEDRIVE:
        return

    os.makedirs(ONEDRIVE_BASE, exist_ok=True)
    destino = os.path.join(ONEDRIVE_BASE, os.path.basename(LOG_FILE))
    shutil.copy2(LOG_FILE, destino)
