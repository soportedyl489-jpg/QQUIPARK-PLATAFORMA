
"""app_config.py
Módulo de configuración sencillo para tu aplicación (logo, nombre, DB, etc.).
- Lee/guarda desde JSON (app_config.json)
- Provee helpers para integrarlo en Tk/CTk (título de ventana y logo en un Label)
- No requiere dependencias extra. PIL es opcional para mostrar el logo.
"""

from __future__ import annotations
import json
from dataclasses import dataclass, asdict, field
from pathlib import Path
from typing import Any, Dict, Optional

# Ruta por defecto del JSON de config (puedes moverlo si quieres)
DEFAULT_CONFIG_PATH = Path(__file__).with_name("app_config.json")

@dataclass
class DBConfig:
    tipo: str = "firebird"
    host: str = "127.0.0.1"
    puerto: int = 3050
    ruta: str = "C:/datos/mi_base.fdb"
    usuario: str = "SYSDBA"
    clave: str = "masterkey"

@dataclass
class PaginacionConfig:
    purgados_page_size: int = 500

@dataclass
class AppConfig:
    app_name: str = "Mi Dashboard de Parqueaderos"
    company_name: str = "Mi Empresa S.A.S."
    logo_path: str = "/mnt/data/assets/logo_placeholder.png"
    theme: str = "light"  # "light" | "dark"
    paginacion: PaginacionConfig = field(default_factory=PaginacionConfig)
    db: DBConfig = field(default_factory=DBConfig)
    otros: Dict[str, Any] = field(default_factory=lambda: {"idioma": "es-CO", "timezone": "America/Bogota"})

    # -------- Persistencia --------
    @staticmethod
    def load(path: Optional[Path] = None) -> "AppConfig":
        p = Path(path) if path else DEFAULT_CONFIG_PATH
        if not p.exists():
            # si no existe, crear con valores por defecto y guardar
            cfg = AppConfig()
            cfg.save(p)
            return cfg
        data = json.loads(p.read_text(encoding="utf-8"))
        # convertir subestructuras
        db = DBConfig(**data.get("db", {}))
        pag = PaginacionConfig(**data.get("paginacion", {}))
        return AppConfig(
            app_name=data.get("app_name", "Mi Dashboard de Parqueaderos"),
            company_name=data.get("company_name", "Mi Empresa S.A.S."),
            logo_path=data.get("logo_path", "/mnt/data/assets/logo_placeholder.png"),
            theme=data.get("theme", "light"),
            paginacion=pag,
            db=db,
            otros=data.get("otros", {"idioma": "es-CO", "timezone": "America/Bogota"}),
        )

    def save(self, path: Optional[Path] = None) -> None:
        p = Path(path) if path else DEFAULT_CONFIG_PATH
        # convertir dataclasses anidadas
        payload = asdict(self)
        p.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    # -------- Helpers de integración UI (opcionales) --------
    def apply_window_title(self, root) -> None:
        """Establece el título de ventana como 'app_name — company_name'."""
        try:
            root.title(f"{self.app_name} — {self.company_name}")
        except Exception:
            pass

    def apply_logo_to_label(self, label) -> None:
        """Pone el logo en un CTkLabel o Tkinter Label si está PIL disponible.
        Si no, no hace nada (no falla)."""
        try:
            from PIL import Image, ImageTk
        except Exception:
            return
        try:
            img_path = Path(self.logo_path)
            if not img_path.exists():
                return
            img = Image.open(img_path)
            # redimensionar suave si hace falta
            w, h = img.size
            max_w = 220
            if w > max_w:
                ratio = max_w / float(w)
                img = img.resize((int(w*ratio), int(h*ratio)))
            photo = ImageTk.PhotoImage(img)
            label.configure(image=photo)
            # evitar garbage-collection
            label._appcfg_img = photo  # type: ignore[attr-defined]
        except Exception:
            pass

# ---------- API simple ----------
def get_config(path: Optional[str|Path] = None) -> AppConfig:
    """Carga y retorna la configuración. Crea el JSON si no existe."""
    return AppConfig.load(Path(path) if path else DEFAULT_CONFIG_PATH)

def set_config(cfg: AppConfig, path: Optional[str|Path] = None) -> None:
    """Guarda la configuración en disco."""
    cfg.save(Path(path) if path else DEFAULT_CONFIG_PATH)

# ---------- CLI mínima ----------
if __name__ == "__main__":
    # Simple demostración de lectura/escritura
    cfg = get_config()
    print("CONFIG ACTUAL:")
    print(json.dumps(asdict(cfg), indent=2, ensure_ascii=False))
    # ejemplo: cambiar nombre
    # cfg.app_name = "Mi App Renombrada"
    # set_config(cfg)
    # print("Guardado.")
