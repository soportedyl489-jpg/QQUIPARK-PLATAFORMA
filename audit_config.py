import os
import socket

# ================= CONFIG GENERAL =================

LICENCIA_EMPRESA = "EQUIPARK_001"
HOSTNAME = socket.gethostname()

BASE_LOG_DIR = os.path.join(
    os.getenv("APPDATA"),
    "Equipark",
    "LOGS",
    LICENCIA_EMPRESA,
    HOSTNAME
)

# ================== ONE DRIVE ==================
ONEDRIVE_BASE = os.path.expanduser("~/OneDrive/EquiparkLogs")

# ================== FTP ==================
FTP_ENABLED = False
FTP_HOST = "ftp.tuservidor.com"
FTP_USER = "usuario"
FTP_PASS = "password"
FTP_BASE_DIR = "/equipark/logs"

# ================== FLAGS ==================
AUDITORIA_ACTIVA = True
ENVIAR_A_ONEDRIVE = True
ENVIAR_A_FTP = False
