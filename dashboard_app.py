# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: dashboard_app.py
# DESCRIPCIÓN:
# Dashboard Equipark (Vehículos + Purgados + Mensuales + Lotes + Sedes + Mensuales Vencidos)
# - Estilo tipo "Admin" (sidebar oscuro + submenús)
# - Firebird vía db_config.py
# - Home con KPIs + tablas
# - Incluye carga de icono personalizado
# - ✅ Fecha seleccionable de cualquier año (DateEntry) + fallback ComboBox
# - ✅ Gestión: Lista negra (mod_lista_negra) + Explorador BD (mod_bd_explorer)
# - ✅ Integración: Nuevo módulo de Cierre de Caja
# --------------------------------------------------------------

import os
import sys
import csv
import time
import threading
import re
import logging
import traceback
from datetime import date, datetime, timedelta

import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

from PIL import Image
import fdb

# ----------------- Asegurar imports locales -----------------
RUTA_PROYECTO = os.path.dirname(os.path.abspath(__file__))
if RUTA_PROYECTO not in sys.path:
    sys.path.insert(0, RUTA_PROYECTO)

from db_config import (
    conectar_firebird,
    TABLA_VEHICULOS,
    get_sedes_config,
    add_or_update_sede,
    delete_sede,
    APPDIR,
    SEDES_JSON_FILE,
    DB_BASE_CONFIG
)

# ----------------- MIXINS (opcionales) -----------------
try:
    from mod_comercios import ComerciosMixin
except Exception:
    ComerciosMixin = object

try:
    from mod_convenios_detallados import ConveniosDetalladosMixin
except Exception:
    ConveniosDetalladosMixin = object

try:
    from mod_reporte_descuentos import ReporteDescuentosMixin
except Exception:
    ReporteDescuentosMixin = object

try:
    from mod_miscelaneos import MiscelaneosMixin
except Exception:
    MiscelaneosMixin = object

try:
    from mod_impuestos import ImpuestosMixin
except Exception:
    ImpuestosMixin = object

try:
    from mod_horarios import HorariosMixin
except Exception:
    HorariosMixin = object

try:
    from mod_liquidaciones import LiquidacionesMixin
except Exception:
    LiquidacionesMixin = object

try:
    from mod_ingreso import IngresoVehiculoMixin
except Exception:
    IngresoVehiculoMixin = object


# ================== LOG DE ERRORES (dashboard) ==================
try:
    _LOG_DIR = APPDIR if 'APPDIR' in globals() else os.path.dirname(os.path.abspath(__file__))
except Exception:
    _LOG_DIR = os.path.dirname(os.path.abspath(__file__))

DASHBOARD_LOG_FILE = os.path.join(_LOG_DIR, "dashboard_error.log")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[logging.FileHandler(DASHBOARD_LOG_FILE, encoding="utf-8")]
)

def log_exception(context: str, exc: Exception):
    try:
        logging.error("%s | %s: %s", context, exc.__class__.__name__, exc)
        logging.error(traceback.format_exc())
    except Exception:
        pass

# Tablas opcionales (si existen en tu BD)
TABLA_MENSUALES = "TB$MENSUALES"
TABLA_LOTES = "TB$LOTES"
TABLA_FACTURAS = "TB$FACTURAS"

# tkcalendar (opcional) ✅ (RECOMENDADO)
try:
    from tkcalendar import DateEntry
except Exception:
    DateEntry = None

# ===================== ESTILO "ADMIN" =====================
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

APP_BG      = "#F4F6FA"
TOPBAR_BG   = "#FFFFFF"
CARD_BG     = "#FFFFFF"
BORDER      = "#E6EAF2"
TXT         = "#0F172A"
MUTED       = "#64748B"

PRIMARY     = "#2563EB"
PRIMARY_HOV = "#1D4ED8"
SUCCESS     = "#16A34A"
WARN        = "#F59E0B"
DANGER      = "#DC2626"
DANGER_HOV  = "#B91C1C"

# Sidebar estilo admin oscuro
SIDEBAR_BG  = "#111827"
SIDEBAR_TXT = "#E5E7EB"
SIDEBAR_MUT = "#9CA3AF"
SIDEBAR_HOV = "#1F2937"
SIDEBAR_ACT = "#0B1220"

def _err(title, exc):
    msg = f"{exc.__class__.__name__}: {exc}"
    try:
        sc = getattr(exc, "sqlcode", None)
        if sc is not None:
            msg += f"\nSQLCODE: {sc}"
    except Exception:
        pass
    try:
        log_exception(title, exc)
    except Exception:
        pass
    messagebox.showerror(title, msg)


# ✅ IMPORTANTE: SOLO CTk (sin mixins) para evitar MRO
class AppVehiculosDashboard(ctk.CTk):
    def __init__(self, user_name: str, user_code: str, current_sede: str):
        super().__init__()

        self.title("Equipark • Dashboard")
        self.geometry("1280x780")
        self.minsize(1180, 680)
        self.configure(fg_color=APP_BG)

        try:
            current_path = os.path.dirname(os.path.realpath(__file__))
            icon_path = os.path.join(current_path, "icono.ico")
            if os.path.exists(icon_path):
                self.iconbitmap(icon_path)
        except Exception:
            pass

        self.user_name = user_name
        self.user_code = user_code
        self.current_sede = current_sede
        self._assets_path = os.path.dirname(os.path.abspath(__file__))

        # Estado PURGADOS
        self._purg_page_size = 500
        self._purg_offset = 0
        self._purg_total = 0
        self._purg_loading = False
        self._purg_fi = None
        self._purg_ff = None

        # Estado purga masiva (anti-bloqueo)
        self._purga_en_curso = False
        self._purga_batch = 500
        self._purga_total = 0
        self._purga_done = 0
        self._purga_error = None

        # Auto-refresh dashboard
        self._dash_running = True
        self._dash_refresh_ms = 4000

        self._dash_job = None
        self._dash_gen = 0
        self._dash_date = date.today()

        # layout grid
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._apply_ttk_style()
        self._build_sidebar_with_submenus()
        self._build_header()
        self._build_home()

        self.after(800, self._dash_tick)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self):
        self._dash_running = False
        self._dash_gen += 1
        try:
            if self._dash_job is not None:
                self.after_cancel(self._dash_job)
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass

    def _apply_ttk_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "Treeview",
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground="#111827",
            rowheight=28,
            bordercolor=BORDER,
            borderwidth=1,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Treeview.Heading",
            background="#F1F5F9",
            foreground="#0F172A",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
        )
        style.map(
            "Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", "#0F172A")],
        )

    def _safe_call(self, fn, name="acción"):
        try:
            return fn()
        except Exception as e:
            _err(f"Error en {name}", e)

    def _icon_text(self, key: str) -> str:
        if not key:
            return ""
        k = str(key).strip()
        if any(ord(ch) > 127 for ch in k):
            return k

        m = {
            "car": "🚗",
            "vehiculos": "🚗",
            "exit": "↗",
            "salidas": "↗",
            "user": "👤",
            "usuarios": "👤",
            "trash": "🗑",
            "purgados": "🗑",
            "money": "$",
            "saldo": "$",
            "refresh": "⟳",
            "reload": "⟳",
            "bell": "🔔",
            "alert": "🔔",
            "search": "🔎",
            "settings": "⚙",
            "home": "⌂",
        }
        return m.get(k.lower(), k)

    def _build_date_options(self, years_back=5):
        end = date.today()
        start = end.replace(year=end.year - int(years_back))
        days = (end - start).days
        return [(end - timedelta(days=i)).strftime("%Y-%m-%d") for i in range(days + 1)]

    def _clear_content(self):
        self._dash_gen += 1
        if hasattr(self, "content") and self.content.winfo_exists():
            self.content.destroy()

        self.content = ctk.CTkFrame(self, fg_color=APP_BG, corner_radius=0)
        self.content.grid(row=0, column=1, sticky="nsew", pady=(72, 0))
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)

    def _open_module_in_dashboard(self, module_name: str):
        import importlib
        import inspect

        self._clear_content()

        host = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        host.grid(row=0, column=0, sticky="nsew", padx=18, pady=18)
        host.grid_rowconfigure(0, weight=1)
        host.grid_columnconfigure(0, weight=1)

        try:
            mod = importlib.import_module(module_name)
        except Exception as e:
            log_exception("Import módulo", e)
            messagebox.showerror("Módulo", f"No se pudo importar: {module_name}\n\nRevisa el log:\n{DASHBOARD_LOG_FILE}")
            return

        for fn_name in ("build", "open"):
            fn = getattr(mod, fn_name, None)
            if callable(fn):
                try:
                    widget = fn(parent=host, app=self)
                    if widget is not None and hasattr(widget, "pack"):
                        widget.pack(fill="both", expand=True)
                    return
                except TypeError:
                    try:
                        widget = fn(host)
                        if widget is not None and hasattr(widget, "pack"):
                            widget.pack(fill="both", expand=True)
                        return
                    except Exception as e:
                        log_exception(f"{module_name}.{fn_name}", e)
                        messagebox.showerror("Módulo", f"Error abriendo {module_name}.{fn_name}\n\nRevisa el log:\n{DASHBOARD_LOG_FILE}")
                        return
                except Exception as e:
                    log_exception(f"{module_name}.{fn_name}", e)
                    messagebox.showerror("Módulo", f"Error abriendo {module_name}.{fn_name}\n\nRevisa el log:\n{DASHBOARD_LOG_FILE}")
                    return

        candidates = []
        for name, cls in inspect.getmembers(mod, inspect.isclass):
            if cls.__module__ != mod.__name__:
                continue
            candidates.append((name, cls))

        def _score(item):
            n = item[0].lower()
            s = 0
            if "frame" in n or "form" in n or "frm" in n:
                s += 10
            if "app" in n or "window" in n:
                s += 2
            return -s

        candidates.sort(key=_score)

        for name, cls in candidates:
            for kw in (dict(parent=host, app=self), dict(master=host, app=self), dict(parent=host), dict(master=host)):
                try:
                    obj = cls(**kw)
                    if hasattr(obj, "pack"):
                        obj.pack(fill="both", expand=True)
                    return
                except TypeError:
                    continue
                except Exception as e:
                    log_exception(f"Clase {module_name}.{name}", e)
                    continue

        messagebox.showwarning(
            "Módulo no embebible",
            f"'{module_name}' no expone build()/open() ni una clase Frame embebible.\n\nRevisa el log: {DASHBOARD_LOG_FILE}"
        )

    def _tree_autofit_columns(self, tree: ttk.Treeview, min_w=70, max_w=520):
        try:
            total_w = tree.winfo_width()
            if total_w <= 10:
                return
            cols = list(tree["columns"])
            if not cols:
                return

            weights = {}
            for c in cols:
                uc = c.upper()
                if "FH" in uc or "FE" in uc or "DESDE" in uc or "HASTA" in uc:
                    weights[c] = 1.4
                elif "NOMBRE" in uc or "DIRECCION" in uc or "DESCRIP" in uc:
                    weights[c] = 2.2
                elif "PLACA" in uc:
                    weights[c] = 1.2
                else:
                    weights[c] = 1.0

            weight_sum = sum(weights.values())
            usable = max(total_w - 12, 100)

            for c in cols:
                w = int(usable * (weights[c] / weight_sum))
                w = max(min_w, min(max_w, w))
                tree.column(c, width=w, stretch=True)
        except Exception:
            pass

    def _bind_tree_autofit(self, tree: ttk.Treeview):
        def _on_resize(_evt=None):
            self._tree_autofit_columns(tree)
        tree.bind("<Configure>", _on_resize)

    def _calc_rows_that_fit(self, tree: ttk.Treeview, header_px=34, extra_px=18):
        try:
            h = tree.winfo_height()
            if h <= 10:
                return 12
            row_h = 28
            usable = max(h - header_px - extra_px, row_h)
            return max(6, int(usable / row_h))
        except Exception:
            return 12

    # ================== SIDEBAR con SUBMENÚS ==================
    def _build_sidebar_with_submenus(self):
        self.sidebar = ctk.CTkFrame(self, width=270, corner_radius=0, fg_color=SIDEBAR_BG)
        self.sidebar.grid(row=0, column=0, sticky="nsw")
        self.sidebar.grid_rowconfigure(90, weight=1)

        brand = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand.grid(row=0, column=0, padx=16, pady=(18, 10), sticky="ew")

        ctk.CTkLabel(brand, text="Equipark", text_color="white", font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ctk.CTkLabel(brand, text="Admin Dashboard", text_color=SIDEBAR_MUT, font=("Segoe UI", 11)).pack(anchor="w", pady=(2, 0))

        def main_btn(text, cmd, r, active=False):
            b = ctk.CTkButton(
                self.sidebar,
                text=text,
                command=lambda: self._safe_call(cmd, text),
                height=40,
                fg_color=(SIDEBAR_ACT if active else SIDEBAR_BG),
                hover_color=SIDEBAR_HOV,
                text_color=SIDEBAR_TXT,
                anchor="w",
                corner_radius=10,
                font=("Segoe UI", 12, "bold"),
            )
            b.grid(row=r, column=0, padx=12, pady=4, sticky="ew")
            return b

        def sub_btn(parent, text, cmd):
            b = ctk.CTkButton(
                parent,
                text="   " + text,
                command=lambda: self._safe_call(cmd, text),
                height=34,
                fg_color=SIDEBAR_BG,
                hover_color=SIDEBAR_HOV,
                text_color=SIDEBAR_MUT,
                anchor="w",
                corner_radius=10,
                font=("Segoe UI", 11),
            )
            b.pack(fill="x", pady=3)
            return b

        self.btn_home = main_btn("🏠   Dashboard", self._build_home, 1, active=True)

        self._menu_gestion_open = True
        self.btn_gestion = main_btn("📂   Gestión   ▾", self._toggle_gestion, 2)

        self.frm_gestion = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frm_gestion.grid(row=3, column=0, padx=12, pady=(0, 10), sticky="ew")
        sub_btn(self.frm_gestion, "Vehículos", self._open_mod_vehiculos)
        sub_btn(self.frm_gestion, "Purgados", self._open_mod_purgados)
        sub_btn(self.frm_gestion, "Mensuales", self._open_mod_mensuales)
        sub_btn(self.frm_gestion, "Lotes", self._open_mod_lotes)
        sub_btn(self.frm_gestion, "Mensuales vencidos", self._open_mod_mensuales_vencidos)
        sub_btn(self.frm_gestion, "Lista negra", self._open_mod_lista_negra)
        sub_btn(self.frm_gestion, "Explorador BD", self._open_mod_bd_explorer)

        self._menu_config_open = False
        self.btn_config = main_btn("⚙️   Configuración   ▸", self._toggle_config, 4)

        self.frm_config = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frm_config.grid(row=5, column=0, padx=12, pady=(0, 10), sticky="ew")
        self.frm_config.grid_remove()
        sub_btn(self.frm_config, "Sedes", self._open_mod_sedes)
        sub_btn(self.frm_config, "Usuarios", self._open_mod_usuarios)
        sub_btn(self.frm_config, "Comercios", self._open_mod_comercios)
        sub_btn(self.frm_config, "Convenios detallados", self._open_mod_convenios_detallados)
        sub_btn(self.frm_config, "Impuestos", self._open_mod_impuestos)
        sub_btn(self.frm_config, "Horarios", self._open_mod_horarios)
        sub_btn(self.frm_config, "Liberar usuario", lambda: self._open_module_in_dashboard("mod_liberar_usuario"))

        self._menu_ops_open = False
        self.btn_ops = main_btn("📊   Reportes   ▸", self._toggle_ops, 6)

        self.frm_ops = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frm_ops.grid(row=7, column=0, padx=12, pady=(0, 10), sticky="ew")
        self.frm_ops.grid_remove()
        sub_btn(self.frm_ops, "Reporte descuentos", self._open_mod_reporte_descuentos)
        sub_btn(self.frm_ops, "Misceláneos", self._open_mod_miscelaneos)
        sub_btn(self.frm_ops, "Consolidado diario", self._open_mod_consolidado_diario)
        sub_btn(self.frm_ops, "Liquidaciones", self._open_mod_liquidaciones)
        sub_btn(self.frm_ops, "Ingreso", self._open_mod_ingreso_vehiculo)
        
        # ✅ NUEVO: BOTÓN CIERRE DE CAJA
        sub_btn(self.frm_ops, "Cierre de Caja", self._open_mod_cierre_caja)

        ttk.Separator(self.sidebar, orient="horizontal").grid(row=91, column=0, sticky="ew", padx=14, pady=10)

        ctk.CTkButton(
            self.sidebar,
            text="🔁   Cambiar de usuario",
            command=self._volver_login,
            height=38,
            fg_color=SIDEBAR_HOV,
            hover_color=SIDEBAR_ACT,
            text_color=SIDEBAR_TXT,
            corner_radius=10,
            font=("Segoe UI", 11),
        ).grid(row=92, column=0, padx=12, pady=6, sticky="ew")

        ctk.CTkButton(
            self.sidebar,
            text="⎋   Cerrar sesión",
            command=self._salir,
            height=38,
            fg_color=DANGER,
            hover_color=DANGER_HOV,
            text_color="white",
            corner_radius=10,
            font=("Segoe UI", 11, "bold"),
        ).grid(row=93, column=0, padx=12, pady=(0, 16), sticky="ew")

    def _toggle_gestion(self):
        self._menu_gestion_open = not self._menu_gestion_open
        self.btn_gestion.configure(text=("Gestión ▾" if self._menu_gestion_open else "Gestión ▸"))
        if self._menu_gestion_open:
            self.frm_gestion.grid()
        else:
            self.frm_gestion.grid_remove()

    def _toggle_config(self):
        self._menu_config_open = not self._menu_config_open
        self.btn_config.configure(text=("Configuración ▾" if self._menu_config_open else "Configuración ▸"))
        if self._menu_config_open:
            self.frm_config.grid()
        else:
            self.frm_config.grid_remove()

    def _toggle_ops(self):
        self._menu_ops_open = not self._menu_ops_open
        self.btn_ops.configure(text=("Reportes ▾" if self._menu_ops_open else "Reportes ▸"))
        if self._menu_ops_open:
            self.frm_ops.grid()
        else:
            self.frm_ops.grid_remove()

    # ================== HEADER ==================
    def _build_header(self):
        self.header = ctk.CTkFrame(self, height=64, fg_color=TOPBAR_BG, corner_radius=0)
        self.header.grid(row=0, column=1, sticky="new")
        self.header.grid_columnconfigure(0, weight=1)

        left = ctk.CTkFrame(self.header, fg_color="transparent")
        left.grid(row=0, column=0, padx=18, pady=10, sticky="w")

        self.lbl_header_title = ctk.CTkLabel(
            left, text="Dashboard",
            text_color=TXT, font=("Segoe UI", 18, "bold")
        )
        self.lbl_header_title.pack(anchor="w")

        info = f"{self.user_name}   •   {self.user_code}   •   {self.current_sede}"
        self.lbl_header_sub = ctk.CTkLabel(
            left, text=info, text_color=MUTED, font=("Segoe UI", 11)
        )
        self.lbl_header_sub.pack(anchor="w", pady=(2, 0))

        right = ctk.CTkFrame(self.header, fg_color="transparent")
        right.grid(row=0, column=1, padx=18, pady=10, sticky="e")

        self.dash_date_var = ctk.StringVar(value=date.today().strftime("%Y-%m-%d"))

        if DateEntry is not None:
            self.date_dash = DateEntry(
                right,
                date_pattern="yyyy-mm-dd",
                width=12,
                background="white",
                foreground="black",
                borderwidth=1,
                year=date.today().year,
                month=date.today().month,
                day=date.today().day,
            )
            self.date_dash.pack(side="right", padx=(10, 0))
            self.date_dash.bind("<<DateEntrySelected>>", lambda e: self._dash_change_date())
        else:
            options = self._build_date_options(years_back=5)
            self.cmb_dash_date = ctk.CTkComboBox(
                right, values=options, variable=self.dash_date_var, width=140
            )
            self.cmb_dash_date.pack(side="right", padx=(10, 0))
            self.cmb_dash_date.configure(command=self._dash_change_date)

        ctk.CTkButton(
            right,
            text=f"{self._icon_text('refresh')}   Refrescar",
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOV,
            text_color="white",
            height=34,
            corner_radius=10,
            command=lambda: self._safe_call(self._dash_refresh_once, "Refrescar dashboard"),
        ).pack(side="right", padx=(10, 0))

        ctk.CTkButton(
            right,
            text=self._icon_text("bell"),
            width=34,
            height=34,
            fg_color="#E2E8F0",
            hover_color="#CBD5E1",
            text_color=TXT,
            corner_radius=10,
            command=lambda: None,
        ).pack(side="right", padx=(0, 8))

        self.search_var = ctk.StringVar(value="")
        search = ctk.CTkEntry(
            right,
            textvariable=self.search_var,
            placeholder_text="Buscar…",
            width=220,
            height=34,
            fg_color="white",
            border_color=BORDER,
            corner_radius=10,
        )
        search.pack(side="right", padx=(0, 8))

    def _dash_change_date(self, _val=None):
        try:
            if hasattr(self, "date_dash") and self.date_dash.winfo_exists():
                d = self.date_dash.get_date()
                self.dash_date_var.set(d.strftime("%Y-%m-%d"))
                self._dash_date = d
            else:
                s = (self.dash_date_var.get() or "").strip()
                self._dash_date = datetime.strptime(s, "%Y-%m-%d").date()
        except Exception:
            self._dash_date = date.today()
            self.dash_date_var.set(self._dash_date.strftime("%Y-%m-%d"))

        self._safe_call(self._dash_refresh_once, "Dashboard refrescar")

    # ================== DASHBOARD HOME ==================
    def _make_kpi_card(self, parent, title, icon_key, color, col_idx):
        frame = ctk.CTkFrame(parent, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        frame.grid(row=0, column=col_idx, sticky="ew", padx=(0, 10))
        if col_idx == 4:
            frame.grid(row=0, column=col_idx, sticky="ew", padx=0)

        icon_bg = ctk.CTkFrame(frame, width=42, height=42, corner_radius=21, fg_color=color)
        icon_bg.pack(anchor="w", padx=14, pady=(14, 0))
        icon_bg.pack_propagate(False)
        ctk.CTkLabel(icon_bg, text=self._icon_text(icon_key), text_color="white", font=("Segoe UI", 16)).place(
            relx=0.5, rely=0.5, anchor="center"
        )

        ctk.CTkLabel(frame, text=title, text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w", padx=14, pady=(8, 0))

        lbl_val = ctk.CTkLabel(frame, text="...", text_color=TXT, font=("Segoe UI", 18, "bold"))
        lbl_val.pack(anchor="w", padx=14, pady=(2, 14))
        return lbl_val

    def _build_home(self):
        self._clear_content()

        wrap = ctk.CTkFrame(self.content, fg_color="transparent")
        wrap.grid(row=0, column=0, padx=18, pady=18, sticky="nsew")
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(1, weight=1)

        kpi_row = ctk.CTkFrame(wrap, fg_color="transparent")
        kpi_row.grid(row=0, column=0, sticky="ew")
        for i in range(5):
            kpi_row.grid_columnconfigure(i, weight=1)

        self.lbl_kpi_activos = self._make_kpi_card(kpi_row, "Vehículos activos", "car", SUCCESS, 0)
        self.lbl_kpi_salidas = self._make_kpi_card(kpi_row, "Salidas (fecha)", "exit", PRIMARY, 1)
        self.lbl_kpi_mens    = self._make_kpi_card(kpi_row, "Mensuales", "user", WARN, 2)
        self.lbl_kpi_purg    = self._make_kpi_card(kpi_row, "Purgados", "trash", DANGER, 3)
        self.lbl_kpi_saldo   = self._make_kpi_card(kpi_row, "Saldo total", "money", "#0F172A", 4)

        row_mid = ctk.CTkFrame(wrap, fg_color="transparent")
        row_mid.grid(row=1, column=0, sticky="nsew", pady=(14, 0))
        row_mid.grid_columnconfigure(0, weight=2)
        row_mid.grid_columnconfigure(1, weight=1)
        row_mid.grid_rowconfigure(0, weight=1)

        ingresos_card = ctk.CTkFrame(row_mid, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        ingresos_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        ingresos_card.grid_columnconfigure(0, weight=1)
        ingresos_card.grid_rowconfigure(1, weight=1)

        headR = ctk.CTkFrame(ingresos_card, fg_color="transparent")
        headR.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        headR.grid_columnconfigure(0, weight=1)

        self.lbl_ing_title = ctk.CTkLabel(headR, text="Ingresos (fecha seleccionada)", text_color=TXT, font=("Segoe UI", 13, "bold"))
        self.lbl_ing_title.grid(row=0, column=0, sticky="w")
        self.lbl_ing_info = ctk.CTkLabel(headR, text="—", text_color=MUTED, font=("Segoe UI", 10))
        self.lbl_ing_info.grid(row=1, column=0, sticky="w", pady=(2, 0))

        colsR = ("TICKET", "PLACA", "TIPO", "FH_ENTRADA", "USUARIO", "ESTACION", "CODIGO")
        self.tree_ingresos_hoy = ttk.Treeview(ingresos_card, columns=colsR, show="headings")
        for c in colsR:
            self.tree_ingresos_hoy.heading(c, text=c)
            self.tree_ingresos_hoy.column(c, anchor="center", width=140)

        vsb = ttk.Scrollbar(ingresos_card, orient="vertical", command=self.tree_ingresos_hoy.yview)
        self.tree_ingresos_hoy.configure(yscrollcommand=vsb.set)

        self.tree_ingresos_hoy.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        vsb.grid(row=1, column=1, sticky="ns", pady=(0, 12))

        self._bind_tree_autofit(self.tree_ingresos_hoy)

        pend_card = ctk.CTkFrame(row_mid, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        pend_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        pend_card.grid_rowconfigure(2, weight=1)
        pend_card.grid_columnconfigure(0, weight=1)

        headP = ctk.CTkFrame(pend_card, fg_color="transparent")
        headP.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        headP.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(headP, text="Pendientes por mes", text_color=TXT, font=("Segoe UI", 13, "bold")).grid(row=0, column=0, sticky="w")
        self.lbl_pend_info = ctk.CTkLabel(headP, text="—", text_color=MUTED, font=("Segoe UI", 10))
        self.lbl_pend_info.grid(row=1, column=0, sticky="w", pady=(2, 0))

        colsL = ("MES", "DESDE", "HASTA", "CANTIDAD")
        self.tree_pendientes_mes = ttk.Treeview(pend_card, columns=colsL, show="headings", height=8)
        for c in colsL:
            self.tree_pendientes_mes.heading(c, text=c)
            self.tree_pendientes_mes.column(c, anchor=("w" if c == "MES" else "e"), width=120)

        self.tree_pendientes_mes.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self._bind_tree_autofit(self.tree_pendientes_mes)

        self._safe_call(self._dash_refresh_once, "Dashboard inicial")

    def _dash_tick(self):
        if not self._dash_running:
            return
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return

        self._safe_call(self._dash_refresh_once, "Dashboard tick")
        try:
            self._dash_job = self.after(self._dash_refresh_ms, self._dash_tick)
        except Exception:
            self._dash_job = None

    def _dash_refresh_once(self):
        gen = self._dash_gen
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return

        dash_day = self._dash_date

        try:
            if hasattr(self, "lbl_ing_title") and self.lbl_ing_title.winfo_exists():
                self.lbl_ing_title.configure(text=f"Ingresos ({dash_day.strftime('%Y-%m-%d')})")
        except Exception:
            return

        def worker():
            pendientes_rows = []
            pend_total = 0
            ingresos_rows = []
            saldo = None
            k_activos = k_salidas = k_mens = k_purg = None
            err = None

            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                try:
                    cur.execute(f"""
                        SELECT COUNT(*)
                        FROM {TABLA_VEHICULOS}
                        WHERE VEH_FH_SALIDA IS NULL
                          AND COALESCE(VEH_ROBADO,'N')='N'
                          AND COALESCE(VEH_PURGADO,'N')='N'
                    """)
                    k_activos = int(cur.fetchone()[0] or 0)
                except Exception:
                    k_activos = None

                try:
                    cur.execute(f"""
                        SELECT COUNT(*)
                        FROM {TABLA_VEHICULOS}
                        WHERE COALESCE(VEH_ROBADO,'N')='N'
                          AND CAST(VEH_FE_SALIDA AS DATE) = CAST(? AS DATE)
                    """, [dash_day.strftime("%Y-%m-%d")])
                    k_salidas = int(cur.fetchone()[0] or 0)
                except Exception:
                    k_salidas = None

                try:
                    cur.execute(f"SELECT COUNT(*) FROM {TABLA_VEHICULOS} WHERE COALESCE(VEH_PURGADO,'N')='S'")
                    k_purg = int(cur.fetchone()[0] or 0)
                except Exception:
                    k_purg = None

                try:
                    cur.execute(f"SELECT COUNT(*) FROM {TABLA_MENSUALES}")
                    k_mens = int(cur.fetchone()[0] or 0)
                except Exception:
                    k_mens = None

                try:
                    cur.execute(f"""
                        SELECT COALESCE(SUM(COALESCE(FAC_TOTAL,0)),0)
                        FROM {TABLA_FACTURAS}
                        WHERE COALESCE(FAC_ANULADA,'N') <> 'S'
                          AND CAST(FAC_FE_EMISION AS DATE) = CAST(? AS DATE)
                    """, [dash_day.strftime("%Y-%m-%d")])
                    saldo = float(cur.fetchone()[0] or 0)
                except Exception:
                    saldo = None

                try:
                    cur.execute(f"""
                        SELECT
                            EXTRACT(YEAR FROM VEH_FE_ENTRADA) || '-' ||
                            LPAD(CAST(EXTRACT(MONTH FROM VEH_FE_ENTRADA) AS VARCHAR(2)), 2, '0') AS MES,
                            MIN(CAST(VEH_FE_ENTRADA AS DATE)) AS DESDE,
                            MAX(CAST(VEH_FE_ENTRADA AS DATE)) AS HASTA,
                            COUNT(*) AS CANTIDAD
                        FROM {TABLA_VEHICULOS}
                        WHERE VEH_FH_SALIDA IS NULL
                          AND COALESCE(VEH_ROBADO,'N')='N'
                          AND COALESCE(VEH_PURGADO,'N')='N'
                        GROUP BY 1
                        ORDER BY 1 DESC
                    """)
                    pendientes_rows = cur.fetchall()
                    pend_total = sum([int(r[3] or 0) for r in pendientes_rows]) if pendientes_rows else 0
                except Exception:
                    pendientes_rows = []
                    pend_total = 0

                limit_hoy = 200
                try:
                    cur.execute(f"""
                        SELECT FIRST {limit_hoy}
                            VEH_ID,
                            COALESCE(VEH_PLACA,'') AS PLACA,
                            COALESCE(VEH_TIPO,'')  AS TIPO,
                            VEH_FH_ENTRADA,
                            COALESCE(VEH_USUARIO,'') AS USUARIO,
                            COALESCE(VEH_ESTACION,'') AS ESTACION,
                            COALESCE(VEH_CODIGO,'') AS CODIGO
                        FROM {TABLA_VEHICULOS}
                        WHERE COALESCE(VEH_ROBADO,'N')='N'
                          AND COALESCE(VEH_PURGADO,'N')='N'
                          AND CAST(VEH_FE_ENTRADA AS DATE) = CAST(? AS DATE)
                        ORDER BY VEH_FH_ENTRADA DESC
                    """, [dash_day.strftime("%Y-%m-%d")])
                    ingresos_rows = cur.fetchall()
                except Exception:
                    ingresos_rows = []

                cur.close()
                conn.close()

            except Exception as e:
                err = str(e)

            def done():
                if gen != self._dash_gen:
                    return
                try:
                    if not self.winfo_exists():
                        return
                except Exception:
                    return
                if not (hasattr(self, "lbl_kpi_activos") and self.lbl_kpi_activos.winfo_exists()):
                    return

                if err:
                    messagebox.showerror("BD", err)
                    return

                self.lbl_kpi_activos.configure(text=("—" if k_activos is None else str(k_activos)))
                self.lbl_kpi_salidas.configure(text=("—" if k_salidas is None else str(k_salidas)))
                self.lbl_kpi_purg.configure(text=("—" if k_purg is None else str(k_purg)))
                self.lbl_kpi_mens.configure(text=("—" if k_mens is None else str(k_mens)))
                self.lbl_kpi_saldo.configure(text=("—" if saldo is None else f"${saldo:,.0f}"))

                for it in self.tree_pendientes_mes.get_children():
                    self.tree_pendientes_mes.delete(it)

                meses = len(pendientes_rows or [])
                self.lbl_pend_info.configure(text=f"Pendientes (sin salida): {pend_total} • Meses: {meses}")

                for r in (pendientes_rows or []):
                    mes = "" if r[0] is None else str(r[0])
                    d1 = r[1].strftime("%Y-%m-%d") if isinstance(r[1], (datetime, date)) else ("" if r[1] is None else str(r[1]))
                    d2 = r[2].strftime("%Y-%m-%d") if isinstance(r[2], (datetime, date)) else ("" if r[2] is None else str(r[2]))
                    qty = "" if r[3] is None else str(r[3])
                    self.tree_pendientes_mes.insert("", "end", values=(mes, d1, d2, qty))

                for it in self.tree_ingresos_hoy.get_children():
                    self.tree_ingresos_hoy.delete(it)

                fit = self._calc_rows_that_fit(self.tree_ingresos_hoy)
                rows_to_show = (ingresos_rows or [])[:fit]

                self.lbl_ing_info.configure(text=f"Mostrando: {len(rows_to_show)} (de {len(ingresos_rows or [])})")

                for r in rows_to_show:
                    veh_id = "" if r[0] is None else str(r[0])
                    placa = "" if r[1] is None else str(r[1])
                    tipo = "" if r[2] is None else str(r[2])
                    fh_in = r[3].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[3], datetime) else ("" if r[3] is None else str(r[3]))
                    usu = "" if r[4] is None else str(r[4])
                    est = "" if r[5] is None else str(r[5])
                    cod = "" if r[6] is None else str(r[6])
                    self.tree_ingresos_hoy.insert("", "end", values=(veh_id, placa, tipo, fh_in, usu, est, cod))

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    # ---- SEDES (CRUD) ----
    def _open_mod_sedes(self):
        try:
            win = ctk.CTkToplevel(self)
            win.title("Sedes • Configuración")
            win.geometry("860x520")
            win.grab_set()
            win.configure(fg_color=APP_BG)

            card = ctk.CTkFrame(win, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            card.pack(fill="both", expand=True, padx=14, pady=14)
            card.grid_columnconfigure(0, weight=1)
            card.grid_rowconfigure(2, weight=1)

            ctk.CTkLabel(card, text="Administración de sedes", text_color=TXT, font=("Segoe UI", 16, "bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 4))
            ctk.CTkLabel(card, text=f"JSON: {SEDES_JSON_FILE}", text_color=MUTED, font=("Segoe UI", 11)).grid(row=1, column=0, sticky="w", padx=14, pady=(0, 10))

            cols = ("NOMBRE", "HOST", "PUERTO", "USER")
            tree = ttk.Treeview(card, columns=cols, show="headings")
            for c in cols:
                tree.heading(c, text=c)
                tree.column(c, anchor="center", width=180)
            tree.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 14))
            self._bind_tree_autofit(tree)

            footer = ctk.CTkFrame(card, fg_color="transparent")
            footer.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 14))
            footer.grid_columnconfigure(0, weight=1)

            def load():
                for it in tree.get_children():
                    tree.delete(it)
                data = get_sedes_config()
                for name, conf in data.items():
                    tree.insert("", "end", values=(name, conf.get("host", ""), conf.get("port", ""), conf.get("user", DB_BASE_CONFIG.get("user", "SYSDBA"))))

            def popup(mode="crear", values=None):
                w = ctk.CTkToplevel(win)
                w.title("Sede — " + ("Crear" if mode == "crear" else "Editar"))
                w.geometry("420x340")
                w.grab_set()
                w.configure(fg_color=APP_BG)

                body = ctk.CTkFrame(w, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
                body.pack(fill="both", expand=True, padx=12, pady=12)
                body.grid_columnconfigure(1, weight=1)

                fields = ["NOMBRE", "HOST", "PUERTO", "USER", "PASSWORD"]
                entries = {}

                for i, f in enumerate(fields):
                    ctk.CTkLabel(body, text=f, text_color=TXT, font=("Segoe UI", 11)).grid(row=i, column=0, sticky="w", padx=14, pady=10)
                    ent = ctk.CTkEntry(body)
                    ent.grid(row=i, column=1, sticky="ew", padx=14, pady=10)
                    entries[f] = ent

                if values:
                    entries["NOMBRE"].insert(0, values.get("NOMBRE", ""))
                    entries["HOST"].insert(0, values.get("HOST", ""))
                    entries["PUERTO"].insert(0, str(values.get("PUERTO", "")))
                    entries["USER"].insert(0, values.get("USER", ""))
                    entries["PASSWORD"].insert(0, values.get("PASSWORD", ""))
                    if mode == "editar":
                        entries["NOMBRE"].configure(state="disabled")

                def guardar():
                    try:
                        nombre = entries["NOMBRE"].get().strip()
                        host = entries["HOST"].get().strip()
                        port = entries["PUERTO"].get().strip()
                        user = entries["USER"].get().strip()
                        pwd = entries["PASSWORD"].get().strip()
                        add_or_update_sede(nombre=nombre, host=host, port=int(port), user=user or None, password=pwd or None)
                        load()
                        w.destroy()
                    except Exception as e:
                        _err("Guardar sede", e)

                btns = ctk.CTkFrame(body, fg_color="transparent")
                btns.grid(row=len(fields), column=0, columnspan=2, pady=14)
                ctk.CTkButton(btns, text="Guardar", fg_color=SUCCESS, hover_color="#15803D", text_color="white", command=guardar).pack(side="left", padx=6)
                ctk.CTkButton(btns, text="Cancelar", fg_color="#94A3B8", hover_color="#64748B", text_color="white", command=w.destroy).pack(side="left", padx=6)

            def crear():
                popup("crear", values=None)

            def editar():
                sel = tree.selection()
                if not sel:
                    messagebox.showinfo("Editar", "Seleccione una sede.")
                    return
                vals = tree.item(sel[0], "values")
                nombre = vals[0]
                data = get_sedes_config().get(nombre, {})
                popup("editar", values={
                    "NOMBRE": nombre,
                    "HOST": data.get("host", ""),
                    "PUERTO": data.get("port", 3050),
                    "USER": data.get("user", DB_BASE_CONFIG.get("user", "SYSDBA")),
                    "PASSWORD": data.get("password", DB_BASE_CONFIG.get("password", "")),
                })

            def eliminar():
                sel = tree.selection()
                if not sel:
                    messagebox.showinfo("Eliminar", "Seleccione una sede.")
                    return
                vals = tree.item(sel[0], "values")
                nombre = vals[0]
                if not messagebox.askyesno("Confirmar", f"¿Eliminar la sede '{nombre}'?"):
                    return
                try:
                    delete_sede(nombre)
                    load()
                except Exception as e:
                    _err("Eliminar sede", e)

            ctk.CTkButton(footer, text="Crear", fg_color=SUCCESS, hover_color="#15803D", text_color="white", width=120, command=crear).pack(side="left", padx=6)
            ctk.CTkButton(footer, text="Editar", fg_color="#7C3AED", hover_color="#6D28D9", text_color="white", width=120, command=editar).pack(side="left", padx=6)
            ctk.CTkButton(footer, text="Eliminar", fg_color=DANGER, hover_color=DANGER_HOV, text_color="white", width=120, command=eliminar).pack(side="left", padx=6)
            ctk.CTkButton(footer, text="Cerrar", fg_color="#334155", hover_color="#475569", text_color="white", width=120, command=win.destroy).pack(side="right", padx=6)

            load()
        except Exception as e:
            _err("Sedes", e)

    # ----------------------------
    # Wrappers para módulos
    # ----------------------------
    def _open_mod_usuarios(self): self._open_module_in_dashboard("mod_usuarios")
    def _open_mod_comercios(self): self._open_module_in_dashboard("mod_comercios")
    def _open_mod_convenios_detallados(self): self._open_module_in_dashboard("mod_convenios_detallados")
    def _open_mod_reporte_descuentos(self): self._open_module_in_dashboard("mod_reporte_descuentos")
    def _open_mod_miscelaneos(self): self._open_module_in_dashboard("mod_miscelaneos")
    def _open_mod_impuestos(self): self._open_module_in_dashboard("mod_impuestos")
    def _open_mod_horarios(self): self._open_module_in_dashboard("mod_horarios")
    def _open_mod_liquidaciones(self): self._open_module_in_dashboard("mod_liquidaciones")
    def _open_mod_ingreso_vehiculo(self): self._open_module_in_dashboard("mod_ingreso")
    def _open_mod_consolidado_diario(self): self._open_module_in_dashboard("mod_consolidado_diario")
    
    # ✅ WRAPPER CIERRE DE CAJA
    def _open_mod_cierre_caja(self): self._open_module_in_dashboard("mod_cierre_caja")

    def _open_mod_vehiculos(self):
        try: self._open_module_in_dashboard("mod_vehiculos")
        except Exception: pass

    def _open_mod_purgados(self):
        try: self._open_module_in_dashboard("mod_purgados")
        except Exception: pass

    def _open_mod_mensuales(self):
        try: self._open_module_in_dashboard("mod_mensuales")
        except Exception: pass

    def _open_mod_mensuales_vencidos(self):
        try: self._open_module_in_dashboard("mod_mensuales_vencidos")
        except Exception: pass

    def _open_mod_lotes(self):
        try: self._open_module_in_dashboard("mod_lotes")
        except Exception: pass

    def _open_mod_lista_negra(self):
        try: self._open_module_in_dashboard("mod_lista_negra")
        except Exception: pass

    def _open_mod_bd_explorer(self):
        try: self._open_module_in_dashboard("mod_bd_explorer")
        except Exception: pass

    # ===================== SESIÓN =====================
    def _volver_login(self):
        if messagebox.askyesno("Confirmar", "¿Desea cerrar sesión y volver al inicio?"):
            self._dash_running = False
            self._dash_gen += 1
            try:
                if self._dash_job is not None:
                    self.after_cancel(self._dash_job)
            except Exception:
                pass
            self.destroy()
            try:
                from login_app import LoginApp
                LoginApp().mainloop()
            except Exception as e:
                _err("Volver al login", e)

    def _salir(self):
        if messagebox.askokcancel("Salir", "¿Seguro que desea salir del sistema?"):
            self._dash_running = False
            self._dash_gen += 1
            try:
                if self._dash_job is not None:
                    self.after_cancel(self._dash_job)
            except Exception:
                pass
            self.destroy()


if __name__ == "__main__":
    AppVehiculosDashboard(user_name="Admin", user_code="ADM001", current_sede="local").mainloop()