# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: dashboard_app.py
# DESCRIPCIÓN:
# Dashboard Equipark (Vehículos + Purgados + Mensuales + Lotes + Sedes + Mensuales Vencidos)
# - Estilo tipo "Admin" (sidebar oscuro + submenús)
# - MISMA lógica BD (Firebird vía db_config.py)
# - SOLUCIÓN BLOQUEO PURGA MASIVA: ejecutemany por lotes + updates UI por lote
# - Purgados: botón "Devolver (No purgar)" para revertir PURGA en seleccionados
# - Dashboard HOME:
#     * IZQ: Pendientes por mes (sin salida)
#     * DER: Ingresos del día seleccionado (por defecto HOY)
#     * Tarjeta: Saldo (sum TB$FACTURAS.FAC_TOTAL) para el día seleccionado
#     * Auto refresh (ingresos hoy) + no bloquea UI# - NO se muestra selector de sede en dashboard (usa current_sede)
# --------------------------------------------------------------

import os
import sys
import csv
import time
import threading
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

# Tablas opcionales (si existen en tu BD)
TABLA_MENSUALES = "TB$MENSUALES"
TABLA_LOTES = "TB$LOTES"
TABLA_FACTURAS = "TB$FACTURAS"

# tkcalendar (opcional)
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




# ================== LOG DE ERRORES (dashboard) ==================
try:
    _LOG_DIR = APPDIR if 'APPDIR' in globals() else os.path.dirname(os.path.abspath(__file__))
except Exception:
    _LOG_DIR = os.path.dirname(os.path.abspath(__file__))

DASHBOARD_LOG_FILE = os.path.join(_LOG_DIR, "dashboard_error.log")

try:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        handlers=[logging.FileHandler(DASHBOARD_LOG_FILE, encoding="utf-8")],
    )
except Exception:
    pass

def log_exception(context: str, exc: Exception):
    try:
        logging.error("%s | %s: %s", context, exc.__class__.__name__, exc)
        logging.error(traceback.format_exc())
    except Exception:
        pass

# ---------------- util de errores ----------------
def _err(title, exc):
    msg = f"{exc.__class__.__name__}: {exc}"
    try:
        sc = getattr(exc, "sqlcode", None)
        if sc is not None:
            msg += f"\nSQLCODE: {sc}"
    except Exception:
        pass
    messagebox.showerror(title, msg)
    try:
        log_exception(title, exc)
    except Exception:
        pass


class AppVehiculosDashboard(ctk.CTk):

    # ========================== INIT ==========================
    def __init__(self, user_name: str, user_code: str, current_sede: str):
        super().__init__()

        self.title("Equipark • Dashboard")
        self.geometry("1280x780")
        self.minsize(1180, 680)
        self.configure(fg_color=APP_BG)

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
        self._purga_batch = 500  # recomendado 300-1000 (no 5000)
        self._purga_total = 0
        self._purga_done = 0
        self._purga_error = None

        # Auto-refresh dashboard
        self._dash_running = True
        self._dash_refresh_ms = 4000  # 4s

        # ✅ FIX: controlar after y “generaciones” del HOME
        self._dash_job = None   # id del after (cancelable)
        self._dash_gen = 0      # token para invalidar callbacks viejos

        # Fecha seleccionada dashboard
        self._dash_date = date.today()

        # layout grid
        self.grid_columnconfigure(0, weight=0)   # sidebar
        self.grid_columnconfigure(1, weight=1)   # content
        self.grid_rowconfigure(0, weight=1)

        self._apply_ttk_style()
        self._build_sidebar_with_submenus()
        self._build_header()
        self._build_home()

        # arranca auto-refresh
        self.after(800, self._dash_tick)

        # cerrar limpio
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ✅ FIX: cierre limpio cancelando after + invalidando callbacks en vuelo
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

    # ========================== TTK STYLE ==========================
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

    # ================== UI Helpers ==================
    def _safe_call(self, fn, name="acción"):
        try:
            return fn()
        except Exception as e:
            _err(f"Error en {name}", e)

    # ✅ FIX: cada cambio de módulo destruye widgets -> invalidar refresh viejo del HOME
    def _clear_content(self):
        self._dash_gen += 1  # invalida callbacks en vuelo del HOME

        if hasattr(self, "content") and self.content.winfo_exists():
            self.content.destroy()

        self.content = ctk.CTkFrame(self, fg_color=APP_BG, corner_radius=0)
        self.content.grid(row=0, column=1, sticky="nsew", pady=(72, 0))
        self.content.grid_columnconfigure(0, weight=1)
        self.content.grid_rowconfigure(0, weight=1)

    # ========= Helper: export a Treeview to Excel (.xlsx) =========

# ================== ABRIR MÓDULO DENTRO DEL DASHBOARD ==================
def _open_module_in_dashboard(self, module_name: str):
    """Carga un módulo dentro del panel derecho (self.content) SIN ventanas emergentes.
    Requiere que el módulo tenga una función:
        build(parent, app)
    """
    import importlib

    # preparar contenedor
    self._clear_content()

    host = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
    host.grid(row=0, column=0, sticky="nsew", padx=18, pady=18)
    host.grid_rowconfigure(0, weight=1)
    host.grid_columnconfigure(0, weight=1)

    try:
        mod = importlib.import_module(module_name)
    except Exception as e:
        try:
            log_exception(f"Import {module_name}", e)
        except Exception:
            pass
        messagebox.showerror("Módulo", f"No se pudo importar: {module_name}\n\nRevisa el log:\n{DASHBOARD_LOG_FILE}")
        return

    fn = getattr(mod, "build", None)
    if not callable(fn):
        messagebox.showwarning(
            "Módulo no compatible",
            f"El módulo '{module_name}.py' no tiene función build(parent, app).\n\n"
            "Para abrir dentro del dashboard, agrega en ese módulo:\n"
            "  def build(parent, app):\n"
            "      return MiFrame(parent, app)"
        )
        return

    try:
        widget = fn(parent=host, app=self)
        # si devuelve widget, empacarlo; si ya hizo grid interno, no pasa nada
        try:
            if widget is not None and hasattr(widget, "pack"):
                widget.pack(fill="both", expand=True)
        except Exception:
            pass
    except Exception as e:
        try:
            log_exception(f"{module_name}.build", e)
        except Exception:
            pass
        messagebox.showerror("Módulo", f"Error abriendo {module_name}.\n\nRevisa el log:\n{DASHBOARD_LOG_FILE}")

    def _export_tree_to_excel(self, tree, title="Datos", default_name="datos.xlsx"):
        try:
            if not tree.get_children():
                messagebox.showinfo("Exportar a Excel", "No hay datos para exportar.")
                return
            if Workbook is None:
                messagebox.showwarning(
                    "Falta dependencia",
                    "Para exportar a Excel necesitas instalar openpyxl.\n\nEjecuta:\n  pip install openpyxl"
                )
                return
            file = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                title="Guardar como",
                initialfile=default_name,
            )
            if not file:
                return
            wb = Workbook()
            ws = wb.active
            ws.title = title[:31] if title else "Datos"
            cols = list(tree["columns"])
            ws.append(cols)
            for iid in tree.get_children():
                ws.append(list(tree.item(iid, "values")))
            wb.save(file)
            messagebox.showinfo("Exportar a Excel", f"Archivo guardado:\n{file}")
        except Exception as e:
            _err("Exportar Excel", e)

    # ================== TREE: AUTOFIT (sin barra horizontal) ==================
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
        self.sidebar = ctk.CTkFrame(self, width=280, corner_radius=0, fg_color=SIDEBAR_BG)
        self.sidebar.grid(row=0, column=0, sticky="nsw")
        self.sidebar.grid_rowconfigure(99, weight=1)

        # Brand
        brand = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand.grid(row=0, column=0, padx=16, pady=(16, 10), sticky="ew")

        ctk.CTkLabel(
            brand, text="Equipark", text_color=SIDEBAR_TXT, font=("Segoe UI", 18, "bold")
        ).pack(anchor="w")

        ctk.CTkLabel(
            brand, text="Admin Dashboard", text_color=SIDEBAR_MUT, font=("Segoe UI", 11)
        ).pack(anchor="w", pady=(2, 0))

        # Logo
        logo_path = os.path.join(self._assets_path, "logo_empresa.png")
        if os.path.exists(logo_path):
            try:
                logo_img = ctk.CTkImage(
                    light_image=Image.open(logo_path),
                    dark_image=Image.open(logo_path),
                    size=(64, 64)
                )
                ctk.CTkLabel(brand, text="", image=logo_img, fg_color="transparent").pack(anchor="w", pady=(10, 0))
                self._logo_img = logo_img
            except Exception:
                pass

        # Helper: botón principal
        def main_btn(text, cmd, r):
            b = ctk.CTkButton(
                self.sidebar,
                text=text,
                command=lambda: self._safe_call(cmd, text),
                height=42,
                fg_color=SIDEBAR_BG,
                hover_color=SIDEBAR_HOV,
                text_color=SIDEBAR_TXT,
                anchor="w",
                corner_radius=10,
                font=("Segoe UI", 12, "bold"),
            )
            b.grid(row=r, column=0, padx=12, pady=4, sticky="ew")
            return b

        # Helper: item submenú
        def sub_btn(parent, text, cmd):
            b = ctk.CTkButton(
                parent,
                text="   • " + text,
                command=lambda: self._safe_call(cmd, text),
                height=36,
                fg_color=SIDEBAR_BG,
                hover_color=SIDEBAR_HOV,
                text_color=SIDEBAR_MUT,
                anchor="w",
                corner_radius=10,
                font=("Segoe UI", 11),
            )
            b.pack(fill="x", pady=3)
            return b

        # Dashboard
        main_btn("Dashboard", self._build_home, 1)

        # Gestión (submenú)
        self._menu_gestion_open = True
        self.btn_gestion = main_btn("Gestión ▾", self._toggle_gestion, 2)

        self.frm_gestion = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frm_gestion.grid(row=3, column=0, padx=12, pady=(0, 6), sticky="ew")
        sub_btn(self.frm_gestion, "Vehículos", self._open_mod_vehiculos)
        sub_btn(self.frm_gestion, "Purgados", self._open_mod_purgados)
        sub_btn(self.frm_gestion, "Mensuales", self._open_mod_mensuales)
        sub_btn(self.frm_gestion, "Mensuales vencidos", self._open_mod_mensuales_vencidos)
        sub_btn(self.frm_gestion, "Lotes", self._open_mod_lotes)

        # Configuración (submenú)
        self._menu_config_open = False
        self.btn_config = main_btn("Configuración ▸", self._toggle_config, 4)

        self.frm_config = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frm_config.grid(row=5, column=0, padx=12, pady=(0, 6), sticky="ew")
        self.frm_config.grid_remove()
        sub_btn(self.frm_config, "Sedes", self._open_mod_sedes)
        sub_btn(self.frm_config, "Liberar usuario", lambda: self._open_module_in_dashboard("mod_liberar_usuario"))

        # Footer
        ttk.Separator(self.sidebar, orient="horizontal").grid(row=98, column=0, sticky="ew", padx=14, pady=10)

        ctk.CTkButton(
            self.sidebar, text="Cambiar de usuario",
            command=self._volver_login,
            height=40,
            fg_color=SIDEBAR_HOV, hover_color=SIDEBAR_ACT,
            text_color=SIDEBAR_TXT, corner_radius=10,
            font=("Segoe UI", 12),
        ).grid(row=100, column=0, padx=12, pady=6, sticky="ew")

        ctk.CTkButton(
            self.sidebar, text="Salir",
            command=self._salir,
            height=40,
            fg_color=DANGER, hover_color=DANGER_HOV,
            text_color="white", corner_radius=10,
            font=("Segoe UI", 12, "bold"),
        ).grid(row=101, column=0, padx=12, pady=(0, 16), sticky="ew")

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

    # ================== HEADER ==================
    def _build_header(self):
        self.header = ctk.CTkFrame(self, height=72, fg_color=TOPBAR_BG, corner_radius=0)
        self.header.grid(row=0, column=1, sticky="new")
        self.header.grid_columnconfigure(0, weight=1)

        left = ctk.CTkFrame(self.header, fg_color="transparent")
        left.grid(row=0, column=0, padx=18, pady=12, sticky="w")

        ctk.CTkLabel(
            left, text="Dashboard", text_color=TXT,
            font=("Segoe UI", 18, "bold"),
        ).pack(anchor="w")

        info = f"{self.user_name} • {self.user_code} • {self.current_sede}"
        ctk.CTkLabel(
            left, text=info, text_color=MUTED,
            font=("Segoe UI", 11),
        ).pack(anchor="w", pady=(2, 0))

        right = ctk.CTkFrame(self.header, fg_color="transparent")
        right.grid(row=0, column=1, padx=18, pady=12, sticky="e")

        # Fecha dashboard (combo últimos días)
        self.dash_date_var = ctk.StringVar(value=date.today().strftime("%Y-%m-%d"))
        options = [(date.today() - timedelta(days=i)).strftime("%Y-%m-%d") for i in range(0, 15)]
        self.cmb_dash_date = ctk.CTkComboBox(
            right,
            values=options,
            variable=self.dash_date_var,
            width=140
        )
        self.cmb_dash_date.pack(side="right", padx=(8, 0))
        self.cmb_dash_date.configure(command=self._dash_change_date)

        ctk.CTkLabel(
            right, text="Fecha:", text_color=MUTED,
            font=("Segoe UI", 11),
        ).pack(side="right", padx=(0, 6))

        ctk.CTkLabel(
            right, text="●", text_color=SUCCESS,
            font=("Segoe UI", 18, "bold"),
        ).pack(side="right", padx=(0, 10))

    def _dash_change_date(self, _val=None):
        try:
            s = (self.dash_date_var.get() or "").strip()
            self._dash_date = datetime.strptime(s, "%Y-%m-%d").date()
        except Exception:
            self._dash_date = date.today()
            self.dash_date_var.set(self._dash_date.strftime("%Y-%m-%d"))

        # refresca una vez
        self._safe_call(self._dash_refresh_once, "Dashboard refrescar")

    # ================== DASHBOARD HOME ==================
    def _build_home(self):
        self._clear_content()

        wrap = ctk.CTkFrame(self.content, fg_color="transparent")
        wrap.grid(row=0, column=0, padx=18, pady=18, sticky="nsew")
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(2, weight=1)

        # KPI row
        kpi_row = ctk.CTkFrame(wrap, fg_color="transparent")
        kpi_row.grid(row=0, column=0, sticky="ew")
        for i in range(5):
            kpi_row.grid_columnconfigure(i, weight=1)

        def kpi(parent, col, title, value, color=PRIMARY):
            card = ctk.CTkFrame(parent, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            card.grid(row=0, column=col, padx=8, sticky="ew")
            ctk.CTkLabel(card, text=title, text_color=MUTED, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=14, pady=(12, 0))
            lbl = ctk.CTkLabel(card, text=value, text_color=TXT, font=("Segoe UI", 18, "bold"))
            lbl.pack(anchor="w", padx=14, pady=(4, 8))
            bar = ctk.CTkFrame(card, fg_color=color, height=3, corner_radius=10)
            bar.pack(fill="x", padx=14, pady=(0, 12))
            return lbl

        self.lbl_kpi_activos = kpi(kpi_row, 0, "Vehículos activos", "—", SUCCESS)
        self.lbl_kpi_salidas  = kpi(kpi_row, 1, "Salidas (fecha)", "—", PRIMARY)
        self.lbl_kpi_mens     = kpi(kpi_row, 2, "Mensuales", "—", WARN)
        self.lbl_kpi_purg     = kpi(kpi_row, 3, "Purgados", "—", DANGER)
        self.lbl_kpi_saldo    = kpi(kpi_row, 4, "Saldo (fecha)", "—", "#0F172A")

        # Title row + refresh
        top = ctk.CTkFrame(wrap, fg_color="transparent")
        top.grid(row=1, column=0, sticky="ew", pady=(14, 10))
        top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            top,
            text="Resumen (HOME)",
            text_color=TXT,
            font=("Segoe UI", 14, "bold")
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkButton(
            top,
            text="Refrescar",
            fg_color=PRIMARY,
            hover_color=PRIMARY_HOV,
            text_color="white",
            height=34,
            corner_radius=10,
            command=lambda: self._safe_call(self._dash_refresh_once, "Refrescar dashboard")
        ).grid(row=0, column=1, sticky="e")

        # Two tables: left + right
        two = ctk.CTkFrame(wrap, fg_color="transparent")
        two.grid(row=2, column=0, sticky="nsew")
        two.grid_columnconfigure(0, weight=1)
        two.grid_columnconfigure(1, weight=1)
        two.grid_rowconfigure(0, weight=1)

        # LEFT: pendientes por mes
        left_card = ctk.CTkFrame(two, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        left_card.grid(row=0, column=0, padx=(0, 8), sticky="nsew")
        left_card.grid_rowconfigure(1, weight=1)
        left_card.grid_columnconfigure(0, weight=1)

        headL = ctk.CTkFrame(left_card, fg_color="transparent")
        headL.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 8))
        headL.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(headL, text="Pendientes por mes (Vehículos sin salida)", text_color=TXT, font=("Segoe UI", 13, "bold")).grid(row=0, column=0, sticky="w")
        self.lbl_pend_info = ctk.CTkLabel(headL, text="—", text_color=MUTED, font=("Segoe UI", 10))
        self.lbl_pend_info.grid(row=1, column=0, sticky="w", pady=(4, 0))

        colsL = ("MES", "DESDE", "HASTA", "CANTIDAD")
        self.tree_pendientes_mes = ttk.Treeview(left_card, columns=colsL, show="headings")
        for c in colsL:
            self.tree_pendientes_mes.heading(c, text=c)
            self.tree_pendientes_mes.column(c, anchor="center", width=140)
        self.tree_pendientes_mes.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self._bind_tree_autofit(self.tree_pendientes_mes)

        # RIGHT: ingresos hoy (fecha seleccionada)
        right_card = ctk.CTkFrame(two, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        right_card.grid(row=0, column=1, padx=(8, 0), sticky="nsew")
        right_card.grid_rowconfigure(1, weight=1)
        right_card.grid_columnconfigure(0, weight=1)

        headR = ctk.CTkFrame(right_card, fg_color="transparent")
        headR.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 8))
        headR.grid_columnconfigure(0, weight=1)

        self.lbl_ing_title = ctk.CTkLabel(headR, text="Ingresos (fecha seleccionada)", text_color=TXT, font=("Segoe UI", 13, "bold"))
        self.lbl_ing_title.grid(row=0, column=0, sticky="w")

        self.lbl_ing_info = ctk.CTkLabel(headR, text="—", text_color=MUTED, font=("Segoe UI", 10))
        self.lbl_ing_info.grid(row=1, column=0, sticky="w", pady=(4, 0))

        colsR = ("TICKET", "PLACA", "TIPO", "FH_ENTRADA", "USUARIO", "ESTACION", "CODIGO")
        self.tree_ingresos_hoy = ttk.Treeview(right_card, columns=colsR, show="headings")
        for c in colsR:
            self.tree_ingresos_hoy.heading(c, text=c)
            self.tree_ingresos_hoy.column(c, anchor="center", width=140)

        self.tree_ingresos_hoy.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))
        self._bind_tree_autofit(self.tree_ingresos_hoy)

        # primera carga inmediata (sin demoras)
        self._safe_call(self._dash_refresh_once, "Dashboard inicial")

    # ✅ FIX: guardamos el after id para poder cancelarlo, y validamos existencia de ventana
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

    # ✅ FIX: token gen + checks winfo_exists para evitar actualizar widgets destruidos
    def _dash_refresh_once(self):
        gen = self._dash_gen  # snapshot

        try:
            if not self.winfo_exists():
                return
        except Exception:
            return

        dash_day = self._dash_date

        # Actualiza título SOLO si existe (estás en HOME)
        try:
            if hasattr(self, "lbl_ing_title") and self.lbl_ing_title.winfo_exists():
                self.lbl_ing_title.configure(text=f"Ingresos ({dash_day.strftime('%Y-%m-%d')})")
        except Exception:
            return

        # carga en thread (NO BLOQUEA)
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

                # KPI: activos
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

                # KPI: salidas en fecha seleccionada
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

                # KPI: purgados total
                try:
                    cur.execute(f"SELECT COUNT(*) FROM {TABLA_VEHICULOS} WHERE COALESCE(VEH_PURGADO,'N')='S'")
                    k_purg = int(cur.fetchone()[0] or 0)
                except Exception:
                    k_purg = None

                # KPI: mensuales total
                try:
                    cur.execute(f"SELECT COUNT(*) FROM {TABLA_MENSUALES}")
                    k_mens = int(cur.fetchone()[0] or 0)
                except Exception:
                    k_mens = None

                # SALDO: suma facturas del día seleccionado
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

                # PENDIENTES por mes: veh sin salida agrupado por mes de entrada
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

                # INGRESOS del día seleccionado (limitado a los que caben en pantalla)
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
                # ✅ si cambiaste de vista, ignora callback viejo
                if gen != self._dash_gen:
                    return
                # ✅ si ya cerraste app, ignora
                try:
                    if not self.winfo_exists():
                        return
                except Exception:
                    return
                # ✅ si HOME ya no existe, ignora
                if not (hasattr(self, "lbl_kpi_activos") and self.lbl_kpi_activos.winfo_exists()):
                    return

                if err:
                    messagebox.showerror("BD", err)
                    return

                # KPIs
                self.lbl_kpi_activos.configure(text=("—" if k_activos is None else str(k_activos)))
                self.lbl_kpi_salidas.configure(text=("—" if k_salidas is None else str(k_salidas)))
                self.lbl_kpi_purg.configure(text=("—" if k_purg is None else str(k_purg)))
                self.lbl_kpi_mens.configure(text=("—" if k_mens is None else str(k_mens)))
                if saldo is None:
                    self.lbl_kpi_saldo.configure(text="—")
                else:
                    self.lbl_kpi_saldo.configure(text=f"${saldo:,.0f}")

                # LEFT table
                for it in self.tree_pendientes_mes.get_children():
                    self.tree_pendientes_mes.delete(it)

                meses = len(pendientes_rows or [])
                self.lbl_pend_info.configure(text=f"Pendientes (sin salida): {pend_total} • Meses: {meses}")

                for r in (pendientes_rows or []):
                    mes = "" if r[0] is None else str(r[0])
                    d1  = r[1].strftime("%Y-%m-%d") if isinstance(r[1], (datetime, date)) else ("" if r[1] is None else str(r[1]))
                    d2  = r[2].strftime("%Y-%m-%d") if isinstance(r[2], (datetime, date)) else ("" if r[2] is None else str(r[2]))
                    qty = "" if r[3] is None else str(r[3])
                    self.tree_pendientes_mes.insert("", "end", values=(mes, d1, d2, qty))

                # RIGHT table (sin scroll -> solo los que caben)
                for it in self.tree_ingresos_hoy.get_children():
                    self.tree_ingresos_hoy.delete(it)

                fit = self._calc_rows_that_fit(self.tree_ingresos_hoy)
                rows_to_show = (ingresos_rows or [])[:fit]

                self.lbl_ing_info.configure(text=f"Mostrando: {len(rows_to_show)} (de {len(ingresos_rows or [])})")

                for r in rows_to_show:
                    veh_id = "" if r[0] is None else str(r[0])
                    placa  = "" if r[1] is None else str(r[1])
                    tipo   = "" if r[2] is None else str(r[2])
                    fh_in  = r[3].strftime("%Y-%m-%d %H:%M:%S") if isinstance(r[3], datetime) else ("" if r[3] is None else str(r[3]))
                    usu    = "" if r[4] is None else str(r[4])
                    est    = "" if r[5] is None else str(r[5])
                    cod    = "" if r[6] is None else str(r[6])
                    self.tree_ingresos_hoy.insert("", "end", values=(veh_id, placa, tipo, fh_in, usu, est, cod))

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    # ============================================================
    # =====================   SEDES (CRUD) =======================
    # ============================================================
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

            # tabla
            cols = ("NOMBRE", "HOST", "PUERTO", "USER")
            tree = ttk.Treeview(card, columns=cols, show="headings")
            for c in cols:
                tree.heading(c, text=c)
                tree.column(c, anchor="center", width=180)
            tree.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 14))
            self._bind_tree_autofit(tree)

            # footer botones
            footer = ctk.CTkFrame(card, fg_color="transparent")
            footer.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 14))
            footer.grid_columnconfigure(0, weight=1)

            def load():
                for it in tree.get_children():
                    tree.delete(it)
                data = get_sedes_config()
                for name, conf in data.items():
                    tree.insert("", "end", values=(
                        name,
                        conf.get("host", ""),
                        conf.get("port", ""),
                        conf.get("user", DB_BASE_CONFIG.get("user", "SYSDBA"))
                    ))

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

    # ============================================================
    # =====================   LOTES  =============================
    # ============================================================
    def _open_mod_lotes(self):
        try:
            self._clear_content()

            self.content.grid_rowconfigure(1, weight=1)

            top = ctk.CTkFrame(self.content, fg_color="transparent")
            top.grid(row=0, column=0, sticky="ew", padx=18, pady=(18, 10))

            title = ctk.CTkFrame(top, fg_color="transparent")
            title.pack(side="left")
            ctk.CTkLabel(title, text="Lotes", text_color=TXT, font=("Segoe UI", 16, "bold")).pack(anchor="w")
            ctk.CTkLabel(title, text="Administración", text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w")

            def topbtn(text, cmd, color=PRIMARY, hover=PRIMARY_HOV):
                return ctk.CTkButton(
                    top, text=text, command=cmd,
                    fg_color=color, hover_color=hover,
                    text_color="white", height=36,
                    corner_radius=10, font=("Segoe UI", 11, "bold")
                )

            topbtn("Refrescar", self._lotes_load, PRIMARY, PRIMARY_HOV).pack(side="right", padx=6)
            topbtn("Exportar CSV", self._lotes_export_csv, "#334155", "#475569").pack(side="right", padx=6)
            topbtn("Exportar Excel", lambda: self._export_tree_to_excel(self.tree_lotes, "Lotes", "lotes.xlsx"),
                   "#0F172A", "#111827").pack(side="right", padx=6)
            topbtn("Eliminar", self._lotes_delete, DANGER, DANGER_HOV).pack(side="right", padx=6)
            topbtn("Editar", self._lotes_edit, "#7C3AED", "#6D28D9").pack(side="right", padx=6)
            topbtn("Crear", self._lotes_create, SUCCESS, "#15803D").pack(side="right", padx=6)

            card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            card.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 18))
            card.grid_rowconfigure(0, weight=1)
            card.grid_columnconfigure(0, weight=1)

            columnas = ("LOT_CODIGO","LOT_DESCRIPCION","LOT_CUPO_TOTAL","LOT_CUPO_MENSUALES","LOT_DIFERENCIAR","LOT_CONTADOR")
            self.tree_lotes = ttk.Treeview(card, columns=columnas, show="headings")
            for c in columnas:
                self.tree_lotes.heading(c, text=c)
                self.tree_lotes.column(c, anchor="center", width=140)

            self.tree_lotes.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)

            self._lotes_load()

        except Exception as e:
            _err("Lotes", e)

    def _lotes_load(self):
        try:
            if not hasattr(self, "tree_lotes"):
                return
            for it in self.tree_lotes.get_children():
                self.tree_lotes.delete(it)

            sql = f"""
                SELECT LOT_CODIGO, LOT_DESCRIPCION, LOT_CUPO_TOTAL,
                       LOT_CUPO_MENSUALES, LOT_DIFERENCIAR, LOT_CONTADOR
                FROM {TABLA_LOTES}
                ORDER BY LOT_CODIGO
            """

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(sql)
            rows = cur.fetchall()
            cur.close()
            conn.close()

            for r in rows:
                pretty = [("" if v is None else str(v)) for v in r]
                self.tree_lotes.insert("", "end", values=pretty)

        except Exception as e:
            _err("BD — Lotes Load", e)

    def _lotes_export_csv(self):
        try:
            if not hasattr(self, "tree_lotes") or not self.tree_lotes.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return

            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Guardar como"
            )
            if not filename:
                return

            cols = self.tree_lotes["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree_lotes.get_children():
                    w.writerow(self.tree_lotes.item(iid, "values"))

            messagebox.showinfo("Lotes", "Archivo CSV guardado.")
        except Exception as e:
            _err("Exportar CSV Lotes", e)

    def _lotes_open_popup(self, mode="crear", values=None):
        win = ctk.CTkToplevel(self)
        win.title("Lote — " + ("Crear" if mode == "crear" else "Editar"))
        win.geometry("460x420")
        win.grab_set()

        body = ctk.CTkFrame(win, fg_color=APP_BG)
        body.pack(fill="both", expand=True, padx=12, pady=12)

        card = ctk.CTkFrame(body, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        card.pack(fill="both", expand=True)

        fields = ["LOT_CODIGO","LOT_DESCRIPCION","LOT_CUPO_TOTAL","LOT_CUPO_MENSUALES","LOT_DIFERENCIAR","LOT_CONTADOR"]
        self._lot_inputs = {}

        grid = ctk.CTkFrame(card, fg_color="transparent")
        grid.pack(fill="both", expand=True, padx=14, pady=14)
        grid.grid_columnconfigure(1, weight=1)

        for i, f in enumerate(fields):
            ctk.CTkLabel(grid, text=f, text_color=TXT, font=("Segoe UI", 11)).grid(row=i, column=0, sticky="w", pady=6)
            ent = ctk.CTkEntry(grid, width=240)
            ent.grid(row=i, column=1, sticky="ew", pady=6, padx=(10, 0))
            self._lot_inputs[f] = ent

        if mode == "crear":
            self._lot_inputs["LOT_DIFERENCIAR"].insert(0, "N")
            self._lot_inputs["LOT_CUPO_TOTAL"].insert(0, "0")
            self._lot_inputs["LOT_CUPO_MENSUALES"].insert(0, "0")
            self._lot_inputs["LOT_CONTADOR"].insert(0, "0")

        if values:
            for k, v in values.items():
                if k in self._lot_inputs:
                    self._lot_inputs[k].insert(0, v)
            self._lot_inputs["LOT_CODIGO"].configure(state="disabled")

        footer = ctk.CTkFrame(body, fg_color="transparent")
        footer.pack(pady=10)

        def _guardar():
            try:
                data = {k: self._lot_inputs[k].get() for k in fields}
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                if mode == "crear":
                    cur.execute(f"""
                        INSERT INTO {TABLA_LOTES}
                        (LOT_CODIGO, LOT_DESCRIPCION, LOT_CUPO_TOTAL,
                         LOT_CUPO_MENSUALES, LOT_DIFERENCIAR, LOT_CONTADOR)
                        VALUES (?,?,?,?,?,?)
                    """, [
                        data["LOT_CODIGO"],
                        data["LOT_DESCRIPCION"],
                        int(data["LOT_CUPO_TOTAL"] or 0),
                        int(data["LOT_CUPO_MENSUALES"] or 0),
                        (data["LOT_DIFERENCIAR"] or "N")[:1],
                        int(data["LOT_CONTADOR"] or 0),
                    ])
                else:
                    cur.execute(f"""
                        UPDATE {TABLA_LOTES} SET
                            LOT_DESCRIPCION=?,
                            LOT_CUPO_TOTAL=?,
                            LOT_CUPO_MENSUALES=?,
                            LOT_DIFERENCIAR=?,
                            LOT_CONTADOR=?
                        WHERE LOT_CODIGO=?
                    """, [
                        data["LOT_DESCRIPCION"],
                        int(data["LOT_CUPO_TOTAL"] or 0),
                        int(data["LOT_CUPO_MENSUALES"] or 0),
                        (data["LOT_DIFERENCIAR"] or "N")[:1],
                        int(data["LOT_CONTADOR"] or 0),
                        data["LOT_CODIGO"],
                    ])

                conn.commit()
                cur.close()
                conn.close()

                self._lotes_load()
                win.destroy()
            except Exception as e:
                _err("Guardar Lote", e)

        ctk.CTkButton(footer, text="Guardar", fg_color=SUCCESS, hover_color="#15803D",
                      text_color="white", command=_guardar, corner_radius=10).pack(side="left", padx=6)
        ctk.CTkButton(footer, text="Cancelar", fg_color="#94A3B8", hover_color="#64748B",
                      text_color="white", command=win.destroy, corner_radius=10).pack(side="left", padx=6)

    def _lotes_create(self):
        self._lotes_open_popup(mode="crear", values=None)

    def _lotes_edit(self):
        if not hasattr(self, "tree_lotes"):
            return
        sel = self.tree_lotes.selection()
        if not sel:
            messagebox.showinfo("Editar", "Seleccione un lote.")
            return
        vals = self.tree_lotes.item(sel[0], "values")
        keys = ["LOT_CODIGO","LOT_DESCRIPCION","LOT_CUPO_TOTAL","LOT_CUPO_MENSUALES","LOT_DIFERENCIAR","LOT_CONTADOR"]
        data = dict(zip(keys, vals))
        self._lotes_open_popup(mode="editar", values=data)

    def _lotes_delete(self):
        if not hasattr(self, "tree_lotes"):
            return
        sel = self.tree_lotes.selection()
        if not sel:
            messagebox.showinfo("Eliminar", "Seleccione un lote.")
            return
        vals = self.tree_lotes.item(sel[0], "values")
        codigo = vals[0]
        if not messagebox.askyesno("Confirmar", f"¿Eliminar el lote {codigo}?"):
            return
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(f"DELETE FROM {TABLA_LOTES} WHERE LOT_CODIGO = ?", [codigo])
            conn.commit()
            cur.close()
            conn.close()
            self._lotes_load()
        except Exception as e:
            _err("Eliminar Lote", e)

    # ============================================================
    # =====================   MENSUALES  =========================
    # ============================================================
    def _mens_set_today(self):
        try:
            if getattr(self, "calm_inicio", None) and getattr(self, "calm_fin", None):
                hoy = date.today()
                self.calm_inicio.set_date(hoy)
                self.calm_fin.set_date(hoy)
        except Exception:
            pass

    def _mens_export_csv(self):
        try:
            if not self.tree_mens.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return
            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Guardar como"
            )
            if not filename:
                return
            cols = self.tree_mens["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree_mens.get_children():
                    w.writerow(self.tree_mens.item(iid, "values"))
            messagebox.showinfo("Exportar", f"Archivo guardado:\n{filename}")
        except Exception as e:
            _err("Exportar CSV (mensuales)", e)

    def _mens_export_excel(self):
        try:
            if not self.tree_mens.get_children():
                messagebox.showinfo("Exportar a Excel", "No hay datos para exportar.")
                return
            if Workbook is None:
                messagebox.showwarning(
                    "Falta dependencia",
                    "Para exportar a Excel necesitas instalar openpyxl.\n\nEjecuta:\n  pip install openpyxl"
                )
                return
            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                title="Guardar como"
            )
            if not filename:
                return

            cols = list(self.tree_mens["columns"])
            data = []
            for iid in self.tree_mens.get_children():
                data.append(list(self.tree_mens.item(iid, "values")))

            wb = Workbook()
            ws = wb.active
            ws.title = "Mensuales"
            ws.append(cols)
            for row in data:
                ws.append(row)
            wb.save(filename)
            messagebox.showinfo("Exportar a Excel", "Archivo guardado:\n" + str(filename))
        except Exception as e:
            _err("Exportar Excel (mensuales)", e)

    def _mens_apply_filters(self):
        try:
            for it in self.tree_mens.get_children():
                self.tree_mens.delete(it)

            where = []
            params = []

            tipo = self.mens_tipo_var.get()
            if tipo == "Solo VIP":
                where.append("COALESCE(MEN_VIP,'N') = 'S'")
            elif tipo == "Solo Mensuales":
                where.append("COALESCE(MEN_VIP,'N') = 'N'")

            q = (self.mens_search_var.get() or "").strip()
            if q:
                like = f"%{q.upper()}%"
                where.append("(UPPER(COALESCE(MEN_PLACA,'')) LIKE ? OR UPPER(COALESCE(MEN_NOMBRE,'')) LIKE ? OR UPPER(COALESCE(MEN_DOCUMENTO,'')) LIKE ?)")
                params.extend([like, like, like])

            if getattr(self, "calm_inicio", None) and getattr(self, "calm_fin", None):
                d1 = self.calm_inicio.get_date()
                d2 = self.calm_fin.get_date()
                fi = f"{d1.year:04d}-{d1.month:02d}-{d1.day:02d}"
                ff = f"{d2.year:04d}-{d2.month:02d}-{d2.day:02d}"
                where.append("(CAST(MEN_DESDE AS DATE) <= CAST(? AS DATE) AND CAST(MEN_HASTA AS DATE) >= CAST(? AS DATE))")
                params.extend([ff, fi])

            where_sql = (" WHERE " + " AND ".join(where)) if where else ""

            sql = f"""
                SELECT
                    COALESCE(MEN_NOMBRE,''), COALESCE(MEN_DIRECCION,''), COALESCE(MEN_TELEFONO,''),
                    COALESCE(MEN_ID,''), COALESCE(MEN_PLACA,''), MEN_DESDE, MEN_HASTA,
                    MEN_FAC_NUMERO, COALESCE(MEN_VIP,''), COALESCE(MEN_LOTE,''), MEN_FACILITY_CODE
                FROM {TABLA_MENSUALES}
                {where_sql}
                ORDER BY MEN_DESDE DESC
            """

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(sql, params)
            rows = cur.fetchall()
            cur.close()
            conn.close()

            for i, r in enumerate(rows, start=1):
                pretty = [i]
                for v in r:
                    if isinstance(v, datetime):
                        pretty.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                    else:
                        pretty.append("" if v is None else str(v))
                tags = ("vip",) if ((r[8] or "").upper() == "S") else ("no_vip",)
                self.tree_mens.insert("", "end", values=pretty, tags=tags)

            self.tree_mens.tag_configure("vip", background="#FFF7ED")
            self.tree_mens.tag_configure("no_vip", background="#FFFFFF")

            self.mens_info_label.configure(
                text=f"Registros: {len(rows)} • Filtro: {tipo} • Búsqueda: {q or '-'}"
            )

        except Exception as e:
            _err("BD — Mensuales", e)

    def _open_mod_mensuales(self):
        try:
            self._clear_content()
            self.content.grid_rowconfigure(2, weight=1)

            top = ctk.CTkFrame(self.content, fg_color="transparent")
            top.grid(row=0, column=0, sticky="ew", padx=18, pady=(18, 10))

            title = ctk.CTkFrame(top, fg_color="transparent")
            title.pack(side="left")
            ctk.CTkLabel(title, text="Mensuales", text_color=TXT, font=("Segoe UI", 16, "bold")).pack(anchor="w")
            ctk.CTkLabel(title, text="Registros", text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w")

            def topbtn(text, cmd, color=PRIMARY, hover=PRIMARY_HOV):
                return ctk.CTkButton(
                    top, text=text, command=cmd,
                    fg_color=color, hover_color=hover,
                    text_color="white", height=36,
                    corner_radius=10, font=("Segoe UI", 11, "bold")
                )

            topbtn("Refrescar", self._mens_apply_filters, PRIMARY, PRIMARY_HOV).pack(side="right", padx=6)
            topbtn("Exportar CSV", self._mens_export_csv, "#334155", "#475569").pack(side="right", padx=6)
            topbtn("Exportar Excel", self._mens_export_excel, "#0F172A", "#111827").pack(side="right", padx=6)

            filter_card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            filter_card.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 12))
            filter_card.grid_columnconfigure(10, weight=1)

            ctk.CTkLabel(filter_card, text="Tipo:", text_color=TXT).grid(row=0, column=0, padx=12, pady=12, sticky="w")
            self.mens_tipo_var = ctk.StringVar(value="Todos")
            ctk.CTkComboBox(
                filter_card,
                values=["Todos", "Solo VIP", "Solo Mensuales"],
                variable=self.mens_tipo_var,
                width=180
            ).grid(row=0, column=1, padx=(0, 12), pady=12, sticky="w")

            ctk.CTkLabel(filter_card, text="Buscar:", text_color=TXT).grid(row=0, column=2, padx=12, pady=12, sticky="w")
            self.mens_search_var = ctk.StringVar(value="")
            ctk.CTkEntry(filter_card, textvariable=self.mens_search_var, width=240).grid(row=0, column=3, padx=(0, 12), pady=12, sticky="w")

            if DateEntry is None:
                ctk.CTkLabel(
                    filter_card,
                    text="tkcalendar no instalado. Instala: pip install tkcalendar",
                    text_color=DANGER
                ).grid(row=0, column=4, padx=12, pady=12, sticky="w")
                self.calm_inicio = None
                self.calm_fin = None
            else:
                ctk.CTkLabel(filter_card, text="Desde:", text_color=TXT).grid(row=0, column=4, padx=12, pady=12, sticky="w")
                self.calm_inicio = DateEntry(filter_card, width=12, date_pattern='dd/mm/yyyy')
                self.calm_inicio.grid(row=0, column=5, padx=(0, 10), pady=12)

                ctk.CTkLabel(filter_card, text="Hasta:", text_color=TXT).grid(row=0, column=6, padx=12, pady=12, sticky="w")
                self.calm_fin = DateEntry(filter_card, width=12, date_pattern='dd/mm/yyyy')
                self.calm_fin.grid(row=0, column=7, padx=(0, 10), pady=12)

                ctk.CTkButton(filter_card, text="Hoy", fg_color="#E2E8F0", hover_color="#CBD5E1",
                              text_color=TXT, height=34, corner_radius=10,
                              command=self._mens_set_today).grid(row=0, column=8, padx=(0, 12), pady=12)

            ctk.CTkButton(filter_card, text="Aplicar Filtros 🔎",
                          fg_color=PRIMARY, hover_color=PRIMARY_HOV,
                          text_color="white", height=34, corner_radius=10,
                          command=self._mens_apply_filters).grid(row=0, column=9, padx=(0, 12), pady=12, sticky="e")

            self.mens_info_label = ctk.CTkLabel(self.content, text="", text_color=MUTED, font=("Segoe UI", 11))
            self.mens_info_label.grid(row=3, column=0, padx=18, pady=(0, 10), sticky="w")

            table_card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            table_card.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 18))
            table_card.grid_rowconfigure(0, weight=1)
            table_card.grid_columnconfigure(0, weight=1)

            columnas = ("NRO","MEN_NOMBRE","MEN_DIRECCION","MEN_TELEFONO","MEN_ID","MEN_PLACA","MEN_DESDE","MEN_HASTA","MEN_FAC_NUMERO","MEN_VIP","MEN_LOTE","MEN_FACILITY_CODE")
            self.tree_mens = ttk.Treeview(table_card, columns=columnas, show="headings")
            for c in columnas:
                self.tree_mens.heading(c, text=c)
                self.tree_mens.column(c, width=130, anchor="center")

            self.tree_mens.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)

            try:
                self._mens_set_today()
            except Exception:
                pass
            self._mens_apply_filters()

        except Exception as e:
            _err("Mensuales", e)

    # ============================================================
    # ==============   MENSUALES VENCIDOS (nuevo)  ===============
    # ============================================================
    def _open_mod_mensuales_vencidos(self):
        try:
            self._clear_content()
            self.content.grid_rowconfigure(1, weight=1)

            top = ctk.CTkFrame(self.content, fg_color="transparent")
            top.grid(row=0, column=0, sticky="ew", padx=18, pady=(18, 10))

            title = ctk.CTkFrame(top, fg_color="transparent")
            title.pack(side="left")
            ctk.CTkLabel(title, text="Mensuales vencidos", text_color=TXT, font=("Segoe UI", 16, "bold")).pack(anchor="w")
            ctk.CTkLabel(title, text="MEN_HASTA < fecha", text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w")

            self.menv_date_var = ctk.StringVar(value=date.today().strftime("%Y-%m-%d"))
            opts = [(date.today() - timedelta(days=i)).strftime("%Y-%m-%d") for i in range(0, 30)]
            ctk.CTkComboBox(top, values=opts, variable=self.menv_date_var, width=150).pack(side="right", padx=6)

            ctk.CTkButton(
                top, text="Refrescar",
                fg_color=PRIMARY, hover_color=PRIMARY_HOV,
                text_color="white", height=36, corner_radius=10,
                command=lambda: self._safe_call(self._mensv_load, "Mensuales vencidos")
            ).pack(side="right", padx=6)

            card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            card.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 18))
            card.grid_rowconfigure(1, weight=1)
            card.grid_columnconfigure(0, weight=1)

            self.lbl_menv_info = ctk.CTkLabel(card, text="—", text_color=MUTED, font=("Segoe UI", 11))
            self.lbl_menv_info.grid(row=0, column=0, sticky="w", padx=12, pady=(12, 6))

            cols = ("MEN_PLACA","MEN_NOMBRE","MEN_DOCUMENTO","MEN_DESDE","MEN_HASTA","MEN_VIP","MEN_LOTE","MEN_FACILITY_CODE")
            self.tree_menv = ttk.Treeview(card, columns=cols, show="headings")
            for c in cols:
                self.tree_menv.heading(c, text=c)
                self.tree_menv.column(c, anchor="center", width=150)
            self.tree_menv.grid(row=1, column=0, sticky="nsew", padx=12, pady=12)
            self._bind_tree_autofit(self.tree_menv)

            self._mensv_load()

        except Exception as e:
            _err("Mensuales vencidos", e)

    def _mensv_load(self):
        try:
            for it in self.tree_menv.get_children():
                self.tree_menv.delete(it)

            try:
                d = datetime.strptime(self.menv_date_var.get(), "%Y-%m-%d").date()
            except Exception:
                d = date.today()

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            cur.execute(f"""
                SELECT
                    COALESCE(MEN_PLACA,''),
                    COALESCE(MEN_NOMBRE,''),
                    COALESCE(MEN_DOCUMENTO,''),
                    MEN_DESDE,
                    MEN_HASTA,
                    COALESCE(MEN_VIP,''),
                    COALESCE(MEN_LOTE,''),
                    MEN_FACILITY_CODE
                FROM {TABLA_MENSUALES}
                WHERE CAST(MEN_HASTA AS DATE) < CAST(? AS DATE)
                ORDER BY MEN_HASTA DESC
            """, [d.strftime("%Y-%m-%d")])

            rows = cur.fetchall()
            cur.close()
            conn.close()

            for r in rows:
                out = []
                for v in r:
                    if isinstance(v, datetime):
                        out.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                    else:
                        out.append("" if v is None else str(v))
                self.tree_menv.insert("", "end", values=out)

            self.lbl_menv_info.configure(text=f"Vencidos: {len(rows)} • Corte: {d.strftime('%Y-%m-%d')}")

        except Exception as e:
            _err("Mensuales vencidos", e)

    # ============================================================
    # =====================   VEHÍCULOS  =========================
    # ============================================================
    def _veh_set_today(self):
        if self.cal_inicio and self.cal_fin:
            hoy = date.today()
            try:
                self.cal_inicio.set_date(hoy)
                self.cal_fin.set_date(hoy)
            except Exception:
                pass

    def _veh_apply_filters(self):
        try:
            for it in self.tree.get_children():
                self.tree.delete(it)

            fi = ff = None
            if self.cal_inicio and self.cal_fin:
                d1 = self.cal_inicio.get_date()
                d2 = self.cal_fin.get_date()
                fi = f"{d1.year:04d}-{d1.month:02d}-{d1.day:02d}"
                ff = f"{d2.year:04d}-{d2.month:02d}-{d2.day:02d}"

            estado_ui = self.estado_var.get()
            if "Entradas" in estado_ui:
                filtro_estado = "ACTIVOS"
            elif "Salidas" in estado_ui:
                filtro_estado = "SALIDOS"
            else:
                filtro_estado = None

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            where = []
            params = []

            if fi and ff:
                where.append("VEH_FE_ENTRADA BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)")
                params.extend([fi, ff])

            if filtro_estado == "ACTIVOS":
                where.append("VEH_FH_SALIDA IS NULL")
            elif filtro_estado == "SALIDOS":
                where.append("VEH_FH_SALIDA IS NOT NULL")

            where.append("COALESCE(VEH_ROBADO,'N')='N'")
            where.append("COALESCE(VEH_PURGADO,'N')='N'")

            where_sql = (" WHERE " + " AND ".join(where)) if where else ""
            sql = f"""
                SELECT
                    VEH_ID,
                    COALESCE(VEH_PLACA,'') AS VEH_PLACA,
                    COALESCE(VEH_TIPO,'')  AS VEH_TIPO,
                    VEH_FH_ENTRADA,
                    VEH_FH_SALIDA,
                    CASE WHEN VEH_FH_SALIDA IS NULL THEN 'PARQUEADO' ELSE 'SALIDO' END AS ESTADO,
                    COALESCE(VEH_USUARIO,'')  AS VEH_USUARIO,
                    COALESCE(VEH_ESTACION,'') AS VEH_ESTACION
                FROM {TABLA_VEHICULOS}
                {where_sql}
                ORDER BY VEH_FH_ENTRADA DESC
            """

            cur.execute(sql, params)
            rows = cur.fetchall()
            cur.close()
            conn.close()

            activo_count = 0
            for r in rows:
                pretty = []
                for v in r:
                    if isinstance(v, datetime):
                        pretty.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                    else:
                        pretty.append("" if v is None else str(v))
                if pretty[5] == "PARQUEADO":
                    activo_count += 1
                    self.tree.insert("", "end", values=pretty, tags=("activo",))
                else:
                    self.tree.insert("", "end", values=pretty, tags=("salio",))

            self.tree.tag_configure("activo", background="#ECFDF5")
            self.tree.tag_configure("salio", background="#FFFFFF")

            self.info_label.configure(text=f"Registros: {len(rows)} • Activos: {activo_count} • Filtro: {estado_ui}")

        except Exception as e:
            _err("BD — Vehículos", e)

    def _veh_export_csv(self):
        try:
            if not self.tree.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return
            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Guardar como"
            )
            if not filename:
                return
            cols = self.tree["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree.get_children():
                    w.writerow(self.tree.item(iid, "values"))
            messagebox.showinfo("Exportar", f"Archivo guardado:\n{filename}")
        except Exception as e:
            _err("Exportar CSV", e)

    def _veh_purge_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Purga", "Seleccione al menos un registro.")
            return

        ids = [self.tree.item(iid, "values")[0] for iid in sel]
        if not messagebox.askyesno("Confirmar", f"¿Dar SALIDA (PURGA) a {len(ids)} registro(s) activo(s)?"):
            return

        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            try:
                # update por lote con executemany
                sql = f"""
                    UPDATE {TABLA_VEHICULOS}
                       SET VEH_FH_SALIDA = CURRENT_TIMESTAMP,
                           VEH_FE_SALIDA = CURRENT_DATE,
                           VEH_PURGADO = 'S',
                           VEH_PURGA_SES_ESTACION = ?,
                           VEH_PURGA_SES_USUARIO  = ?,
                           VEH_PURGA_SES_FH_INICIO = CURRENT_TIMESTAMP,
                           VEH_PURGA_FECHA_HORA = CURRENT_TIMESTAMP,
                           VEH_SITIO_SALIDA = 'PURGA'
                     WHERE VEH_ID = ?
                       AND VEH_FH_SALIDA IS NULL
                """
                params = [(self.current_sede, self.user_code, vid) for vid in ids]
                cur.executemany(sql, params)
                conn.commit()

            except fdb.Error:
                # fallback simple
                sql2 = f"""
                    UPDATE {TABLA_VEHICULOS}
                       SET VEH_FH_SALIDA = CURRENT_TIMESTAMP,
                           VEH_FE_SALIDA = CURRENT_DATE
                     WHERE VEH_ID = ?
                       AND VEH_FH_SALIDA IS NULL
                """
                cur.executemany(sql2, [(vid,) for vid in ids])
                conn.commit()

            cur.close()
            conn.close()

            self._veh_apply_filters()
            messagebox.showinfo("Purga", "Salida aplicada a los seleccionados (si estaban activos).")
        except Exception as e:
            _err("BD — Purga selección", e)

    def _open_mod_vehiculos(self):
        try:
            self._clear_content()
            self.content.grid_rowconfigure(2, weight=1)

            top = ctk.CTkFrame(self.content, fg_color="transparent")
            top.grid(row=0, column=0, sticky="ew", padx=18, pady=(18, 10))

            title = ctk.CTkFrame(top, fg_color="transparent")
            title.pack(side="left")
            ctk.CTkLabel(title, text="Vehículos", text_color=TXT, font=("Segoe UI", 16, "bold")).pack(anchor="w")
            ctk.CTkLabel(title, text="Registros", text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w")

            def topbtn(text, cmd, color=PRIMARY, hover=PRIMARY_HOV):
                return ctk.CTkButton(
                    top, text=text, command=cmd,
                    fg_color=color, hover_color=hover,
                    text_color="white", height=36,
                    corner_radius=10, font=("Segoe UI", 11, "bold")
                )

            topbtn("Refrescar", self._veh_apply_filters, PRIMARY, PRIMARY_HOV).pack(side="right", padx=6)
            topbtn("Exportar CSV", self._veh_export_csv, "#334155", "#475569").pack(side="right", padx=6)
            topbtn("Exportar Excel", lambda: self._export_tree_to_excel(self.tree, "Vehículos", "vehiculos.xlsx"),
                   "#0F172A", "#111827").pack(side="right", padx=6)
            topbtn("Purgar selección", self._veh_purge_selected, DANGER, DANGER_HOV).pack(side="right", padx=6)

            filter_card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            filter_card.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 12))
            filter_card.grid_columnconfigure(12, weight=1)

            if DateEntry is None:
                ctk.CTkLabel(
                    filter_card,
                    text="tkcalendar no instalado. Instala: pip install tkcalendar",
                    text_color=DANGER
                ).grid(row=0, column=0, padx=12, pady=12, sticky="w")

            ctk.CTkLabel(filter_card, text="Fecha Inicial:", text_color=TXT).grid(row=0, column=0, padx=12, pady=12, sticky="w")
            self.cal_inicio = DateEntry(filter_card, width=12, date_pattern="dd/mm/yyyy") if DateEntry else None
            if self.cal_inicio:
                self.cal_inicio.grid(row=0, column=1, padx=(0, 10), pady=12)

            ctk.CTkLabel(filter_card, text="Fecha Final:", text_color=TXT).grid(row=0, column=2, padx=12, pady=12, sticky="w")
            self.cal_fin = DateEntry(filter_card, width=12, date_pattern="dd/mm/yyyy") if DateEntry else None
            if self.cal_fin:
                self.cal_fin.grid(row=0, column=3, padx=(0, 10), pady=12)

            ctk.CTkButton(filter_card, text="Hoy", fg_color="#E2E8F0", hover_color="#CBD5E1",
                          text_color=TXT, height=34, corner_radius=10,
                          command=self._veh_set_today).grid(row=0, column=4, padx=(0, 12), pady=12)

            ctk.CTkLabel(filter_card, text="Estado:", text_color=TXT).grid(row=0, column=5, padx=12, pady=12, sticky="w")
            self.estado_var = ctk.StringVar(value="Entradas (Activos)")
            self.combo_estado = ctk.CTkComboBox(
                filter_card,
                values=["Todos (Históricos y Activos)", "Entradas (Activos)", "Salidas (Históricos)"],
                variable=self.estado_var,
                width=240
            )
            self.combo_estado.grid(row=0, column=6, padx=(0, 12), pady=12, sticky="w")

            ctk.CTkButton(filter_card, text="Aplicar Filtros 🔎",
                          fg_color=PRIMARY, hover_color=PRIMARY_HOV,
                          text_color="white", height=34, corner_radius=10,
                          command=self._veh_apply_filters).grid(row=0, column=7, padx=(0, 12), pady=12)

            table_card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            table_card.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 18))
            table_card.grid_rowconfigure(0, weight=1)
            table_card.grid_columnconfigure(0, weight=1)

            columnas = ("VEH_ID","VEH_PLACA","VEH_TIPO","VEH_FH_ENTRADA","VEH_FH_SALIDA","ESTADO","VEH_USUARIO","VEH_ESTACION")
            self.tree = ttk.Treeview(table_card, columns=columnas, show="headings")
            for c in columnas:
                self.tree.heading(c, text=c)
                self.tree.column(c, anchor="center", width=140)

            self.tree.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)

            self.info_label = ctk.CTkLabel(self.content, text="", text_color=MUTED, font=("Segoe UI", 11))
            self.info_label.grid(row=3, column=0, padx=18, pady=(0, 10), sticky="w")

            self._veh_set_today()
            self._veh_apply_filters()

        except Exception as e:
            _err("Vehículos", e)

    # ============================================================
    # =====================   PURGADOS  ==========================
    # ============================================================
    def _purg_set_today(self):
        if getattr(self, "calp_inicio", None) and getattr(self, "calp_fin", None):
            hoy = date.today()
            try:
                self.calp_inicio.set_date(hoy)
                self.calp_fin.set_date(hoy)
            except Exception:
                pass

    def _purg_apply_filters(self):
        try:
            for it in self.tree_purg.get_children():
                self.tree_purg.delete(it)
            self._purg_offset = 0
            self._purg_total = 0
            self._purg_fi = self._purg_ff = None
            if getattr(self, "calp_inicio", None) and getattr(self, "calp_fin", None):
                d1 = self.calp_inicio.get_date()
                d2 = self.calp_fin.get_date()
                self._purg_fi = f"{d1.year:04d}-{d1.month:02d}-{d1.day:02d}"
                self._purg_ff = f"{d2.year:04d}-{d2.month:02d}-{d2.day:02d}"
            self.info_label_purg.configure(text="Cargando...")
            self._purg_fetch_page(reset_total=True)
        except Exception as e:
            _err("Purgados — filtros", e)

    def _purg_load_more(self):
        if not self._purg_loading:
            self._purg_fetch_page()

    def _purg_fetch_page(self, reset_total=False):
        if self._purg_loading:
            return
        self._purg_loading = True
        if hasattr(self, "btn_purg_more"):
            self.btn_purg_more.configure(state="disabled")
        self.info_label_purg.configure(text="Cargando...")

        fi, ff = self._purg_fi, self._purg_ff
        offset = self._purg_offset
        page = self._purg_page_size

        def worker():
            rows, total, error = [], None, None
            where = ["COALESCE(VEH_ROBADO,'N')='N'", "COALESCE(VEH_PURGADO,'N')='S'"]
            limit_clause = f" FIRST {page} SKIP {offset} "
            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                if fi and ff:
                    where1 = "CAST(COALESCE(CAST(VEH_PURGA_FECHA_HORA AS DATE), VEH_FE_SALIDA, CAST(VEH_FH_SALIDA AS DATE)) AS DATE) BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)"
                    where_sql = " WHERE " + " AND ".join(where + [where1])
                    sql = f"""
                        SELECT {limit_clause}
                            VEH_ID, COALESCE(VEH_PLACA,''), COALESCE(VEH_TIPO,''),
                            VEH_FH_ENTRADA, VEH_FH_SALIDA,
                            COALESCE(VEH_PURGA_FECHA_HORA, VEH_FH_SALIDA) AS FH_PURGA,
                            COALESCE(VEH_USUARIO,''), COALESCE(VEH_ESTACION,''),
                            'PURGADO' AS ESTADO
                        FROM {TABLA_VEHICULOS}
                        {where_sql}
                        ORDER BY FH_PURGA DESC
                    """
                    cur.execute(sql, [fi, ff])
                else:
                    sql = f"""
                        SELECT {limit_clause}
                            VEH_ID, COALESCE(VEH_PLACA,''), COALESCE(VEH_TIPO,''),
                            VEH_FH_ENTRADA, VEH_FH_SALIDA,
                            COALESCE(VEH_PURGA_FECHA_HORA, VEH_FH_SALIDA) AS FH_PURGA,
                            COALESCE(VEH_USUARIO,''), COALESCE(VEH_ESTACION,''),
                            'PURGADO' AS ESTADO
                        FROM {TABLA_VEHICULOS}
                        WHERE {' AND '.join(where)}
                        ORDER BY FH_PURGA DESC
                    """
                    cur.execute(sql)

                rows = cur.fetchall()

                if reset_total:
                    try:
                        if fi and ff:
                            cur.execute(f"SELECT COUNT(*) FROM {TABLA_VEHICULOS} WHERE " + " AND ".join(where + [where1]), [fi, ff])
                        else:
                            cur.execute(f"SELECT COUNT(*) FROM {TABLA_VEHICULOS} WHERE " + " AND ".join(where))
                        total = cur.fetchone()[0]
                    except Exception:
                        total = None

                cur.close()
                conn.close()

            except Exception as e:
                error = str(e)

            def done():
                if error:
                    messagebox.showerror("BD", f"Error de consulta: {error}")
                else:
                    for r in rows:
                        pretty = []
                        for v in r:
                            if isinstance(v, datetime):
                                pretty.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                            else:
                                pretty.append("" if v is None else str(v))
                        self.tree_purg.insert("", "end", values=pretty)

                    if reset_total and total is not None:
                        self._purg_total = total

                    self._purg_offset += len(rows)
                    self.info_label_purg.configure(
                        text=f"Purgados: {self._purg_offset}/{self._purg_total or '??'} • Rango: {fi or '-'} a {ff or '-'}"
                    )

                    if len(rows) < page or (self._purg_total and self._purg_offset >= self._purg_total):
                        self.btn_purg_more.configure(state="disabled", text="No hay más")
                    else:
                        self.btn_purg_more.configure(state="normal", text="Cargar más")

                self._purg_loading = False

            self.after(1, done)

        threading.Thread(target=worker, daemon=True).start()

    def _purg_export_csv(self):
        try:
            if not self.tree_purg.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return
            filename = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")], title="Guardar como")
            if not filename:
                return
            cols = self.tree_purg["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree_purg.get_children():
                    w.writerow(self.tree_purg.item(iid, "values"))
            messagebox.showinfo("Exportar", f"Archivo guardado:\n{filename}")
        except Exception as e:
            _err("Exportar CSV (purgados)", e)

    # ---------- DEVOLVER PURGA (seleccionados) ----------
    def _purg_devolver_seleccion(self):
        if not hasattr(self, "tree_purg"):
            return
        sel = self.tree_purg.selection()
        if not sel:
            messagebox.showinfo("Devolver", "Seleccione uno o más registros purgados.")
            return

        ids = [self.tree_purg.item(i, "values")[0] for i in sel]
        if not messagebox.askyesno(
            "Confirmar",
            f"¿Devolver {len(ids)} registro(s) a NO PURGADOS?\n\nEsto quitará: PURGADO, fechas/hora y salida aplicada por PURGA."
        ):
            return

        def worker():
            err = None
            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # revertir todo lo aplicado por la purga
                sql = f"""
                    UPDATE {TABLA_VEHICULOS}
                       SET VEH_PURGADO = 'N',
                           VEH_PURGA_SES_ESTACION = NULL,
                           VEH_PURGA_SES_USUARIO = NULL,
                           VEH_PURGA_SES_FH_INICIO = NULL,
                           VEH_PURGA_FECHA_HORA = NULL,
                           VEH_SITIO_SALIDA = NULL,
                           VEH_DIR_SALIDA = NULL,
                           VEH_FH_SALIDA = NULL,
                           VEH_FE_SALIDA = NULL
                     WHERE VEH_ID = ?
                """
                cur.executemany(sql, [(vid,) for vid in ids])
                conn.commit()
                cur.close()
                conn.close()

            except Exception as e:
                err = str(e)

            def done():
                if err:
                    messagebox.showerror("Devolver", err)
                else:
                    messagebox.showinfo("Devolver", "Registros devueltos a NO PURGADOS.")
                    self._purg_apply_filters()
            self.after(1, done)

        threading.Thread(target=worker, daemon=True).start()

    # ---------- PURGA MASIVA (anti-bloqueo real) ----------
    def _purgar_masivo(self):
        try:
            fi = ff = None
            if getattr(self, "calp_inicio", None) and getattr(self, "calp_fin", None):
                d1 = self.calp_inicio.get_date()
                d2 = self.calp_fin.get_date()
                fi = f"{d1.year:04d}-{d1.month:02d}-{d1.day:02d}"
                ff = f"{d2.year:04d}-{d2.month:02d}-{d2.day:02d}"

            if not fi or not ff:
                messagebox.showwarning("Advertencia", "Debe elegir un rango de fechas para purgar.")
                return

            if not messagebox.askyesno("Confirmar", f"¿Dar salida (PURGA) a registros del {fi} al {ff}?\nEsta acción es irreversible."):
                return

            if getattr(self, "_purga_en_curso", False):
                messagebox.showinfo("Purga", "Ya hay una purga en curso.")
                return

            self._purga_en_curso = True
            self._purga_total = 0
            self._purga_done = 0
            self._purga_error = None

            self.purge_progress.set(0)
            self.info_label_purg.configure(text="Inicializando purga (sin bloquear)...")
            threading.Thread(target=self._purga_worker, args=(fi, ff), daemon=True).start()

        except Exception as e:
            _err("Purga masiva", e)

    def _purga_worker(self, fi, ff):
        """
        SOLUCIÓN BLOQUEO:
        - NO se actualiza uno por uno en UI
        - Se hace SELECT por lote
        - Se hace UPDATE por lote con executemany
        - commit por lote
        - UI update 1 vez por lote
        """
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            try:
                conn.autocommit = False
            except Exception:
                pass
            cur = conn.cursor()

            # total
            cur.execute(f"""
                SELECT COUNT(*)
                FROM {TABLA_VEHICULOS}
                WHERE COALESCE(VEH_ROBADO,'N')='N'
                  AND COALESCE(VEH_PURGADO,'N')='N'
                  AND VEH_FH_SALIDA IS NULL
                  AND CAST(VEH_FE_ENTRADA AS DATE) BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
            """, [fi, ff])
            total = int(cur.fetchone()[0] or 0)
            self._purga_total = total

            self.after(1, lambda: self.info_label_purg.configure(text=f"Purga masiva: 0/{self._purga_total}"))
            if total <= 0:
                raise RuntimeError("No hay registros activos (sin salida) en ese rango.")

            batch = int(getattr(self, "_purga_batch", 500) or 500)
            updated = 0

            while True:
                # traer lote de IDs
                cur.execute(f"""
                    SELECT FIRST {batch} VEH_ID
                    FROM {TABLA_VEHICULOS}
                    WHERE COALESCE(VEH_ROBADO,'N')='N'
                      AND COALESCE(VEH_PURGADO,'N')='N'
                      AND VEH_FH_SALIDA IS NULL
                      AND CAST(VEH_FE_ENTRADA AS DATE) BETWEEN CAST(? AS DATE) AND CAST(? AS DATE)
                    ORDER BY VEH_ID
                """, [fi, ff])
                ids = [r[0] for r in cur.fetchall()]
                if not ids:
                    break

                # actualizar lote
                sql_up = f"""
                    UPDATE {TABLA_VEHICULOS}
                       SET VEH_PURGADO='S',
                           VEH_PURGA_FECHA_HORA = CURRENT_TIMESTAMP,
                           VEH_FH_SALIDA = CURRENT_TIMESTAMP,
                           VEH_FE_SALIDA = CURRENT_DATE,
                           VEH_PURGA_SES_ESTACION = ?,
                           VEH_PURGA_SES_USUARIO  = ?,
                           VEH_SITIO_SALIDA = 'PURGA'
                     WHERE VEH_ID = ?
                       AND VEH_FH_SALIDA IS NULL
                """
                cur.executemany(sql_up, [(self.current_sede, self.user_code, vid) for vid in ids])
                conn.commit()

                updated += len(ids)
                self._purga_done = updated

                # UI update (1 vez por lote)
                def _ui_update():
                    self.purge_progress.set(min(1.0, self._purga_done / max(1, self._purga_total)))
                    self.info_label_purg.configure(text=f"Purga masiva: {self._purga_done}/{self._purga_total}")
                self.after(1, _ui_update)

                # ceder CPU (evita congelamiento por saturación)
                time.sleep(0.01)

                if updated >= self._purga_total:
                    break

            cur.close()
            conn.close()

        except Exception as e:
            self._purga_error = str(e)

        def _finish():
            self._purga_en_curso = False
            if self._purga_error:
                messagebox.showerror("Purga", self._purga_error)
                self.purge_progress.set(0)
            else:
                self.purge_progress.set(1)
                self.info_label_purg.configure(text=f"Finalizado: purga aplicada a {self._purga_done} registros.")
                try:
                    self._purg_apply_filters()
                except Exception:
                    pass

        self.after(1, _finish)

    def _open_mod_purgados(self):
        try:
            self._clear_content()
            self.content.grid_rowconfigure(2, weight=1)

            top = ctk.CTkFrame(self.content, fg_color="transparent")
            top.grid(row=0, column=0, sticky="ew", padx=18, pady=(18, 10))

            title = ctk.CTkFrame(top, fg_color="transparent")
            title.pack(side="left")
            ctk.CTkLabel(title, text="Purgados", text_color=TXT, font=("Segoe UI", 16, "bold")).pack(anchor="w")
            ctk.CTkLabel(title, text="Histórico", text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w")

            def topbtn(text, cmd, color=PRIMARY, hover=PRIMARY_HOV):
                return ctk.CTkButton(
                    top, text=text, command=cmd,
                    fg_color=color, hover_color=hover,
                    text_color="white", height=36,
                    corner_radius=10, font=("Segoe UI", 11, "bold")
                )

            topbtn("Refrescar", self._purg_apply_filters, PRIMARY, PRIMARY_HOV).pack(side="right", padx=6)
            topbtn("Exportar CSV", self._purg_export_csv, "#334155", "#475569").pack(side="right", padx=6)
            topbtn("Exportar Excel", lambda: self._export_tree_to_excel(self.tree_purg, "Purgados", "purgados.xlsx"),
                   "#0F172A", "#111827").pack(side="right", padx=6)

            filter_card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            filter_card.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 12))
            filter_card.grid_columnconfigure(12, weight=1)

            if DateEntry is None:
                ctk.CTkLabel(
                    filter_card,
                    text="tkcalendar no instalado. Instala: pip install tkcalendar",
                    text_color=DANGER
                ).grid(row=0, column=0, padx=12, pady=12, sticky="w")

            ctk.CTkLabel(filter_card, text="Fecha Inicial:", text_color=TXT).grid(row=0, column=0, padx=12, pady=12, sticky="w")
            self.calp_inicio = DateEntry(filter_card, width=12, date_pattern="dd/mm/yyyy") if DateEntry else None
            if self.calp_inicio:
                self.calp_inicio.grid(row=0, column=1, padx=(0, 10), pady=12)

            ctk.CTkLabel(filter_card, text="Fecha Final:", text_color=TXT).grid(row=0, column=2, padx=12, pady=12, sticky="w")
            self.calp_fin = DateEntry(filter_card, width=12, date_pattern="dd/mm/yyyy") if DateEntry else None
            if self.calp_fin:
                self.calp_fin.grid(row=0, column=3, padx=(0, 10), pady=12)

            ctk.CTkButton(filter_card, text="Hoy", fg_color="#E2E8F0", hover_color="#CBD5E1",
                          text_color=TXT, height=34, corner_radius=10,
                          command=self._purg_set_today).grid(row=0, column=4, padx=(0, 12), pady=12)

            ctk.CTkButton(filter_card, text="Aplicar Filtros 🔎",
                          fg_color=PRIMARY, hover_color=PRIMARY_HOV,
                          text_color="white", height=34, corner_radius=10,
                          command=self._purg_apply_filters).grid(row=0, column=5, padx=(0, 12), pady=12)

            ctk.CTkButton(filter_card, text="Purgar rango (masivo) ⚡",
                          fg_color=WARN, hover_color="#D97706",
                          text_color="white", height=34, corner_radius=10,
                          command=self._purgar_masivo).grid(row=0, column=6, padx=(0, 12), pady=12)

            ctk.CTkButton(filter_card, text="Devolver (No purgar) ↩",
                          fg_color="#334155", hover_color="#475569",
                          text_color="white", height=34, corner_radius=10,
                          command=self._purg_devolver_seleccion).grid(row=0, column=7, padx=(0, 12), pady=12)

            table_card = ctk.CTkFrame(self.content, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
            table_card.grid(row=2, column=0, sticky="nsew", padx=18, pady=(0, 10))
            table_card.grid_rowconfigure(0, weight=1)
            table_card.grid_columnconfigure(0, weight=1)

            columnas = ("VEH_ID","VEH_PLACA","VEH_TIPO","FH_ENTRADA","FH_SALIDA","FH_PURGA","USUARIO","ESTACION","ESTADO")
            self.tree_purg = ttk.Treeview(table_card, columns=columnas, show="headings")
            for c in columnas:
                self.tree_purg.heading(c, text=c)
                self.tree_purg.column(c, width=140, anchor="center")

            # (Aquí SÍ dejamos scroll, porque histórico puede ser grande)
            vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.tree_purg.yview)
            hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.tree_purg.xview)
            self.tree_purg.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

            self.tree_purg.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
            vsb.grid(row=0, column=1, sticky="ns", pady=12)
            hsb.grid(row=1, column=0, sticky="ew", padx=12)

            foot = ctk.CTkFrame(self.content, fg_color="transparent")
            foot.grid(row=3, column=0, sticky="ew", padx=18, pady=(0, 12))
            foot.grid_columnconfigure(0, weight=1)

            self.info_label_purg = ctk.CTkLabel(foot, text="", text_color=MUTED, font=("Segoe UI", 11))
            self.info_label_purg.grid(row=0, column=0, sticky="w")

            self.btn_purg_more = ctk.CTkButton(
                foot, text="Cargar más",
                fg_color="#E2E8F0", hover_color="#CBD5E1",
                text_color=TXT, height=34, corner_radius=10,
                command=self._purg_load_more
            )
            self.btn_purg_more.grid(row=0, column=1, sticky="e")

            self.purge_progress = ctk.CTkProgressBar(self.content)
            self.purge_progress.grid(row=4, column=0, padx=18, pady=(0, 18), sticky="ew")
            self.purge_progress.set(0)
            self.purge_progress.configure(progress_color=SUCCESS)

            self._purg_set_today()
            self._purg_apply_filters()

        except Exception as e:
            _err("Purgados", e)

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


# ----------------- MAIN TEST -----------------
if __name__ == "__main__":
    AppVehiculosDashboard(user_name="Admin", user_code="ADM001", current_sede="local").mainloop()
