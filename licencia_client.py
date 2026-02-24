# ----------------------------------------------------
# NOMBRE: licencia_client.py
# DESCRIPCIÓN: Cliente de licencias (JSON AppData + API JSON + UI)
# API: activate.php (lee JSON por php://input)
# ----------------------------------------------------

import os
import json
import uuid
import socket
import platform
import getpass
import tkinter as tk
from tkinter import messagebox

import requests


# ===============================
# CONFIGURACIÓN
# ===============================

LICENSE_API_URL = "https://dylservices.xyz/licencia/public/ui/api/activate.php"

APPDATA = os.getenv("APPDATA") or os.path.expanduser("~")
LICENSE_DIR = os.path.join(APPDATA, "Tecnoequipark")
os.makedirs(LICENSE_DIR, exist_ok=True)

LICENSE_JSON_FILE = os.path.join(LICENSE_DIR, "licencia.json")


# ===============================
# FINGERPRINT DEL EQUIPO
# ===============================

def get_machine_id():
    return hex(uuid.getnode())

def get_mac_address():
    mac = uuid.getnode()
    return ":".join(("%012X" % mac)[i:i+2] for i in range(0, 12, 2))

def get_public_ip():
    try:
        resp = requests.get("https://api.ipify.org", timeout=5)
        return resp.text.strip()
    except Exception:
        return "0.0.0.0"

def build_fingerprint():
    return {
        "hostname": socket.gethostname(),
        "machine_id": get_machine_id(),
        "mac_address": get_mac_address(),
        "username_pc": getpass.getuser(),
        "public_ip": get_public_ip(),
        "os_name": platform.system(),
        "os_version": platform.version(),
        "architecture": platform.machine(),
    }


# ===============================
# JSON LOCAL
# ===============================

def load_license_json():
    if not os.path.exists(LICENSE_JSON_FILE):
        return None
    try:
        with open(LICENSE_JSON_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None

def save_license_json(license_key: str, fingerprint: dict, status: str, server_payload: dict):
    data = {
        "license_key": license_key,
        "status": status,  # active / blocked / invalid
        "fingerprint": {
            "hostname": fingerprint.get("hostname"),
            "machine_id": fingerprint.get("machine_id"),
            "mac_address": fingerprint.get("mac_address"),
        },
        "server": server_payload,
    }
    with open(LICENSE_JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)


# ===============================
# SERVIDOR (JSON BODY)
# ===============================

def verify_license_with_server(license_key: str, fingerprint: dict):
    payload = {
        "license_key": license_key,
        "fingerprint": fingerprint
    }

    try:
        resp = requests.post(
            LICENSE_API_URL,
            json=payload,               # ✅ esto genera JSON en php://input
            timeout=12
        )

        # Si el PHP responde 400/403/404 con JSON, igual lo leemos
        try:
            data = resp.json()
        except Exception:
            return False, "BAD_RESPONSE", f"Respuesta no-JSON del servidor (HTTP {resp.status_code})", {}

        if resp.status_code == 200 and data.get("ok") is True:
            return True, "OK", "Licencia activa", data

        # Normalizar errores
        err = data.get("error") or data.get("message") or f"HTTP {resp.status_code}"
        return False, f"HTTP_{resp.status_code}", str(err), data

    except Exception as e:
        return False, "CONNECTION_ERROR", f"Error conectando al servidor: {e}", {}


# ===============================
# UI (Pedir licencia)
# ===============================

def _show_license_window(fingerprint: dict):
    result = {"ok": False, "license_key": "", "msg": ""}

    root = tk.Tk()
    root.title("Verificación de licencia")
    root.geometry("620x460")
    root.resizable(False, False)

    frame = tk.Frame(root, padx=10, pady=10)
    frame.pack(fill="both", expand=True)

    tk.Label(frame, text="Verificación de licencia", font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 8))

    info_text = (
        f"Usuario: {fingerprint['username_pc']}\n"
        f"Hostname: {fingerprint['hostname']}\n"
        f"Machine ID: {fingerprint['machine_id']}\n"
        f"IP Pública: {fingerprint['public_ip']}\n"
        f"MAC: {fingerprint['mac_address']}\n"
        f"Sistema: {fingerprint['os_name']}\n"
        f"Versión: {fingerprint['os_version']}\n"
        f"Arquitectura: {fingerprint['architecture']}\n"
    )

    tk.Label(frame, text="Información del equipo:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
    txt_info = tk.Text(frame, height=8, width=75, wrap="word", font=("Consolas", 9))
    txt_info.pack(fill="x", pady=(0, 10))
    txt_info.insert("1.0", info_text)
    txt_info.config(state="disabled")

    tk.Label(frame, text="Ingrese su clave de licencia:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
    entry_license = tk.Entry(frame, width=45, font=("Consolas", 12))
    entry_license.pack(anchor="w", pady=(0, 5))

    lbl_status = tk.Label(frame, text="", font=("Segoe UI", 9), fg="grey")
    lbl_status.pack(anchor="w", pady=(4, 8))

    btn_frame = tk.Frame(frame)
    btn_frame.pack(anchor="e", pady=(10, 0))

    def on_verify_click():
        license_key = entry_license.get().strip()
        if not license_key:
            messagebox.showwarning("Licencia requerida", "Debe ingresar una clave de licencia.")
            return

        lbl_status.config(text="Verificando con el servidor...", fg="blue")
        root.update_idletasks()

        ok, code, msg, server_data = verify_license_with_server(license_key, fingerprint)

        if ok:
            save_license_json(license_key, fingerprint, status="active", server_payload=server_data)
            result["ok"] = True
            result["license_key"] = license_key
            result["msg"] = "Licencia activada"
            root.destroy()
        else:
            messagebox.showerror("Licencia inválida", msg)
            lbl_status.config(text=f"Error {code}: {msg}", fg="red")

    def on_exit_click():
        result["ok"] = False
        result["msg"] = "Usuario canceló"
        root.destroy()

    tk.Button(btn_frame, text="Verificar licencia", command=on_verify_click, width=18).pack(side="left", padx=5)
    tk.Button(btn_frame, text="Salir", command=on_exit_click, width=10).pack(side="left", padx=5)

    root.mainloop()
    return result["ok"], result["msg"]


# ===============================
# FUNCIÓN PRINCIPAL
# ===============================

def ensure_license() -> bool:
    """
    - Si hay licencia activa local (misma huella) -> revalida silencioso
      - si ok: True
      - si 403/404: bloquea y False
      - si CONNECTION_ERROR: True (modo offline)
    - Si no hay: pide por ventana
    """
    fp = build_fingerprint()
    lic = load_license_json()

    if lic:
        lic_key = (lic.get("license_key") or "").strip()
        status = lic.get("status")
        fp_saved = lic.get("fingerprint") or {}

        same_pc = (
            fp_saved.get("hostname") == fp.get("hostname")
            and fp_saved.get("machine_id") == fp.get("machine_id")
            and fp_saved.get("mac_address") == fp.get("mac_address")
        )

        if lic_key and status == "active" and same_pc:
            ok, code, msg, server_data = verify_license_with_server(lic_key, fp)

            if ok:
                save_license_json(lic_key, fp, status="active", server_payload=server_data)
                return True

            if code == "CONNECTION_ERROR":
                # modo offline permitido
                return True

            # si servidor rechaza, bloquear local
            save_license_json(lic_key, fp, status="blocked", server_payload=server_data)
            messagebox.showerror("Licencia inválida", msg)
            return False

    ok, msg = _show_license_window(fp)
    if not ok:
        messagebox.showerror("Licencia requerida", msg or "Debe ingresar una licencia válida.")
        return False

    return True


if __name__ == "__main__":
    print("Licencia:", "OK" if ensure_license() else "NO")
