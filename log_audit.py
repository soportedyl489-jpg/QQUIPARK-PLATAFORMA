# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: log_audit.py
# DESCRIPCIÓN:
# Auditoría centralizada (slog):
# - Registra acciones del sistema (usuario, sede, módulo, acción, detalles)
# - Guarda en carpeta por año/mes/día y por LICENCIA+HOST
# - Genera "bundle" diario (zip) y lo puede enviar a:
#     * FTP (ftplib)
#     * OneDrive (Microsoft Graph API)
#
# IMPORTANTE:
# - Para OneDrive debes crear una App en Azure (tenant_id, client_id, client_secret)
# - Este módulo deja listo el "esqueleto" y un método funcional para FTP.
# - OneDrive: se deja implementación completa con client_credentials (App-only)
#   que sube a una carpeta; requiere permisos y configuración en Azure.
# --------------------------------------------------------------

from __future__ import annotations
import os
import json
import time
import socket
import queue
import zipfile
import hashlib
import logging
import threading
from dataclasses import dataclass, asdict
from datetime import datetime, date
from typing import Any, Dict, Optional

from ftplib import FTP, error_perm

try:
    import requests
except Exception:
    requests = None

# -------------------- Helpers --------------------

def _safe_mkdir(p: str) -> str:
    os.makedirs(p, exist_ok=True)
    return p

def _now_iso() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def _today_key() -> str:
    return date.today().strftime("%Y-%m-%d")

def _sha1(s: str) -> str:
    return hashlib.sha1(s.encode("utf-8", errors="ignore")).hexdigest()

# -------------------- Config --------------------

DEFAULT_AUDIT_CONFIG = {
    "enabled": True,
    "license_code": "SIN_LICENCIA",
    "ftp": {
        "enabled": False,
        "host": "",
        "port": 21,
        "user": "",
        "password": "",
        "base_dir": "/equipark_logs"
    },
    "onedrive": {
        "enabled": False,
        "tenant_id": "",
        "client_id": "",
        "client_secret": "",
        "drive": "me",              # "me" (usuario) o "drives/{drive-id}" si es Drive específico
        "base_folder": "EquiparkLogs"  # carpeta raíz en OneDrive/SharePoint
    }
}

def load_audit_config(appdir: str) -> Dict[str, Any]:
    path = os.path.join(appdir, "audit_config.json")
    if not os.path.exists(path):
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(DEFAULT_AUDIT_CONFIG, f, indent=4, ensure_ascii=False)
        except Exception:
            pass
        return dict(DEFAULT_AUDIT_CONFIG)

    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return dict(DEFAULT_AUDIT_CONFIG)
        # merge suave
        out = dict(DEFAULT_AUDIT_CONFIG)
        for k, v in data.items():
            if isinstance(v, dict) and isinstance(out.get(k), dict):
                out[k].update(v)
            else:
                out[k] = v
        return out
    except Exception:
        return dict(DEFAULT_AUDIT_CONFIG)

# -------------------- Event model --------------------

@dataclass
class AuditEvent:
    ts: str
    host: str
    license: str
    user_code: str
    user_name: str
    sede: str
    module: str
    action: str
    details: Dict[str, Any]

# -------------------- Audit logger --------------------

class AuditLogger:
    """
    Logger de auditoría con cola (no bloquea la UI):
    - log_event() encola
    - worker escribe a archivo JSONL por día
    - bundle diario zip
    - upload (FTP / OneDrive) opcional
    """
    def __init__(self, appdir: str, user_name: str = "", user_code: str = "", sede: str = ""):
        self.appdir = appdir
        self.cfg = load_audit_config(appdir)
        self.enabled = bool(self.cfg.get("enabled", True))

        self.license_code = (self.cfg.get("license_code") or "SIN_LICENCIA").strip()
        self.host = socket.gethostname()

        self.user_name = user_name
        self.user_code = user_code
        self.sede = sede

        self._q: "queue.Queue[AuditEvent]" = queue.Queue(maxsize=5000)
        self._stop = threading.Event()
        self._thr = threading.Thread(target=self._worker, daemon=True)

        self._current_day = _today_key()
        self._file_path = self._calc_file_path(self._current_day)

        _safe_mkdir(os.path.dirname(self._file_path))

        self._thr.start()

    def set_session(self, user_name: str, user_code: str, sede: str):
        self.user_name = user_name
        self.user_code = user_code
        self.sede = sede

    def _base_folder(self) -> str:
        # Carpeta base: APPDIR/audit_logs/<LICENCIA>__<HOST>/
        safe = f"{self.license_code}__{self.host}"
        safe = "".join([c if c.isalnum() or c in ("_", "-", ".") else "_" for c in safe])
        return _safe_mkdir(os.path.join(self.appdir, "audit_logs", safe))

    def _calc_file_path(self, day: str) -> str:
        # day "YYYY-MM-DD"
        y, m, d = day.split("-")
        return os.path.join(self._base_folder(), y, m, d, f"audit_{day}.jsonl")

    def log_event(self, module: str, action: str, details: Optional[Dict[str, Any]] = None):
        if not self.enabled:
            return
        details = details or {}
        ev = AuditEvent(
            ts=_now_iso(),
            host=self.host,
            license=self.license_code,
            user_code=self.user_code or "",
            user_name=self.user_name or "",
            sede=self.sede or "",
            module=module or "",
            action=action or "",
            details=details,
        )
        try:
            self._q.put_nowait(ev)
        except queue.Full:
            # si se llena, se descartan eventos viejos para no congelar
            try:
                _ = self._q.get_nowait()
                self._q.put_nowait(ev)
            except Exception:
                pass

    def close(self):
        if not self.enabled:
            return
        self._stop.set()
        try:
            self._thr.join(timeout=2.0)
        except Exception:
            pass

    def flush_and_bundle_today(self) -> Optional[str]:
        """
        Fuerza el bundle del día actual (zip) y devuelve la ruta.
        """
        if not self.enabled:
            return None
        # Pequeña espera para drenar cola
        time.sleep(0.1)
        day = _today_key()
        return self._make_bundle(day)

    # -------------------- Worker --------------------

    def _worker(self):
        while not self._stop.is_set():
            try:
                ev = self._q.get(timeout=0.4)
            except queue.Empty:
                # rollover diario
                try:
                    day = _today_key()
                    if day != self._current_day:
                        # al cambiar de día, bundle y upload del día anterior
                        prev = self._current_day
                        self._current_day = day
                        self._file_path = self._calc_file_path(day)
                        _safe_mkdir(os.path.dirname(self._file_path))
                        bundle = self._make_bundle(prev)
                        if bundle:
                            self._upload_bundle(bundle, prev)
                except Exception:
                    pass
                continue

            try:
                day = ev.ts.split(" ")[0]
                if day != self._current_day:
                    # rollover
                    prev = self._current_day
                    self._current_day = day
                    self._file_path = self._calc_file_path(day)
                    _safe_mkdir(os.path.dirname(self._file_path))
                    bundle = self._make_bundle(prev)
                    if bundle:
                        self._upload_bundle(bundle, prev)

                with open(self._file_path, "a", encoding="utf-8") as f:
                    f.write(json.dumps(asdict(ev), ensure_ascii=False) + "\n")

            except Exception:
                pass

    # -------------------- Bundling --------------------

    def _make_bundle(self, day: str) -> Optional[str]:
        file_path = self._calc_file_path(day)
        if not os.path.exists(file_path):
            return None

        base_dir = os.path.dirname(file_path)
        bundle_name = f"bundle_{day}_{_sha1(self.license_code + self.host)[:8]}.zip"
        bundle_path = os.path.join(base_dir, bundle_name)

        try:
            # incluir el jsonl y cualquier otro log del día si existe
            with zipfile.ZipFile(bundle_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
                z.write(file_path, arcname=os.path.basename(file_path))

                # opcional: incluir logs del sistema si están en APPDIR (por ejemplo dashboard_error.log)
                for extra in ("dashboard_error.log", "sistema_vehicular.log"):
                    p = os.path.join(self.appdir, extra)
                    if os.path.exists(p):
                        z.write(p, arcname=extra)

            return bundle_path
        except Exception:
            return None

    # -------------------- Uploaders --------------------

    def _upload_bundle(self, bundle_path: str, day: str):
        try:
            ftp_cfg = self.cfg.get("ftp", {}) or {}
            if ftp_cfg.get("enabled"):
                self._upload_ftp(bundle_path, day)
        except Exception:
            pass

        try:
            od_cfg = self.cfg.get("onedrive", {}) or {}
            if od_cfg.get("enabled"):
                self._upload_onedrive(bundle_path, day)
        except Exception:
            pass

    def _upload_ftp(self, bundle_path: str, day: str):
        cfg = self.cfg.get("ftp", {}) or {}
        host = cfg.get("host") or ""
        if not host:
            return

        port = int(cfg.get("port") or 21)
        user = cfg.get("user") or ""
        pwd = cfg.get("password") or ""
        base_dir = cfg.get("base_dir") or "/equipark_logs"

        # remote path: /base_dir/<LICENCIA>__<HOST>/YYYY/MM/DD/
        y, m, d = day.split("-")
        remote_dir = f"{base_dir}/{self.license_code}__{self.host}/{y}/{m}/{d}"

        with FTP() as ftp:
            ftp.connect(host, port, timeout=20)
            ftp.login(user, pwd)

            # mkdirs recursivo
            self._ftp_mkdirs(ftp, remote_dir)
            ftp.cwd(remote_dir)

            fname = os.path.basename(bundle_path)
            with open(bundle_path, "rb") as f:
                ftp.storbinary(f"STOR {fname}", f)

    def _ftp_mkdirs(self, ftp: FTP, path: str):
        parts = [p for p in path.split("/") if p]
        cur = ""
        for p in parts:
            cur = cur + "/" + p
            try:
                ftp.mkd(cur)
            except error_perm:
                pass

    # -------- OneDrive (Microsoft Graph) --------
    # Implementación funcional "app-only": requiere permisos en Azure y requests instalado.

    def _get_graph_token(self) -> Optional[str]:
        if requests is None:
            return None
        cfg = self.cfg.get("onedrive", {}) or {}
        tenant_id = cfg.get("tenant_id") or ""
        client_id = cfg.get("client_id") or ""
        client_secret = cfg.get("client_secret") or ""
        if not (tenant_id and client_id and client_secret):
            return None

        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "client_secret": client_secret,
            "grant_type": "client_credentials",
            "scope": "https://graph.microsoft.com/.default",
        }
        r = requests.post(url, data=data, timeout=25)
        if r.status_code >= 300:
            return None
        js = r.json()
        return js.get("access_token")

    def _upload_onedrive(self, bundle_path: str, day: str):
        """
        Sube el bundle al drive configurado:
          - drive="me" => /me/drive
          - drive="drives/{id}" => /drives/{id}
        Ruta remota:
          <base_folder>/<LICENCIA>__<HOST>/YYYY/MM/DD/<archivo.zip>
        """
        if requests is None:
            return

        token = self._get_graph_token()
        if not token:
            return

        cfg = self.cfg.get("onedrive", {}) or {}
        base_folder = cfg.get("base_folder") or "EquiparkLogs"
        drive = cfg.get("drive") or "me"
        y, m, d = day.split("-")
        remote_folder = f"{base_folder}/{self.license_code}__{self.host}/{y}/{m}/{d}"
        fname = os.path.basename(bundle_path)

        # Create folder path (Graph: create folder by steps)
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
        # Determine base endpoint
        if drive == "me":
            base = "https://graph.microsoft.com/v1.0/me/drive"
        elif drive.startswith("drives/"):
            base = f"https://graph.microsoft.com/v1.0/{drive}"
        else:
            # fallback
            base = "https://graph.microsoft.com/v1.0/me/drive"

        # Ensure folders (iteratively)
        parent_item = "root"
        for part in remote_folder.split("/"):
            part = part.strip()
            if not part:
                continue

            # check if exists by path
            # Avoid backslashes inside f-string expressions (can raise SyntaxError on some Python versions).
            safe_part = part.replace("'", "''")
            check_url = f"{base}/items/{parent_item}/children?$select=id,name&$filter=name eq '{safe_part}'"
            r = requests.get(check_url, headers={"Authorization": f"Bearer {token}"}, timeout=25)
            if r.status_code >= 300:
                return
            items = (r.json() or {}).get("value", [])
            if items:
                parent_item = items[0]["id"]
                continue

            # create folder
            create_url = f"{base}/items/{parent_item}/children"
            payload = {"name": part, "folder": {}, "@microsoft.graph.conflictBehavior": "rename"}
            r2 = requests.post(create_url, headers=headers, json=payload, timeout=25)
            if r2.status_code >= 300:
                return
            parent_item = r2.json().get("id")

        # Upload small file via simple upload (<4MB ok). For larger, use upload session.
        size = os.path.getsize(bundle_path)
        if size <= 4 * 1024 * 1024:
            up_url = f"{base}/items/{parent_item}:/{fname}:/content"
            with open(bundle_path, "rb") as f:
                r3 = requests.put(up_url, headers={"Authorization": f"Bearer {token}"}, data=f, timeout=60)
            if r3.status_code >= 300:
                return
        else:
            # resumable upload session
            sess_url = f"{base}/items/{parent_item}:/{fname}:/createUploadSession"
            payload = {"item": {"@microsoft.graph.conflictBehavior": "replace", "name": fname}}
            r = requests.post(sess_url, headers=headers, json=payload, timeout=25)
            if r.status_code >= 300:
                return
            upload_url = r.json().get("uploadUrl")
            if not upload_url:
                return

            chunk = 320 * 1024  # 320KB
            with open(bundle_path, "rb") as f:
                start = 0
                while True:
                    data = f.read(chunk)
                    if not data:
                        break
                    end = start + len(data) - 1
                    hdr = {
                        "Authorization": f"Bearer {token}",
                        "Content-Length": str(len(data)),
                        "Content-Range": f"bytes {start}-{end}/{size}",
                    }
                    rr = requests.put(upload_url, headers=hdr, data=data, timeout=60)
                    if rr.status_code not in (200, 201, 202):
                        return
                    start = end + 1
