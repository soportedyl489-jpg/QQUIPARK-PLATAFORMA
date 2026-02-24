# ----------------------------------------------------
# NOMBRE DEL ARCHIVO: login_app.py
# DESCRIPCIÓN: Login Final - Botón Rojo Profesional
# ----------------------------------------------------

import os
import sys
import customtkinter as ctk
import tkinter.messagebox as messagebox
import fdb
from PIL import Image

# Importaciones locales (Asegúrate de tener estos archivos)
from db_config import conectar_firebird, SEDES_DISPONIBLES
from licencia_client import ensure_license

# ================== RUTA PROYECTO ==================
RUTA_PROYECTO = os.path.dirname(os.path.abspath(__file__))
if RUTA_PROYECTO not in sys.path:
    sys.path.insert(0, RUTA_PROYECTO)

# ================== IMPORTAR DASHBOARD ==================
try:
    import dashboard_app as dashboard_mod
except Exception as e:
    dashboard_mod = None
    messagebox.showerror("Error", f"No se pudo importar dashboard_app.py:\n{e}")

def _get_dashboard_class():
    if dashboard_mod is None:
        return None
    if hasattr(dashboard_mod, "AppVehiculosDashboard"):
        return getattr(dashboard_mod, "AppVehiculosDashboard")
    for name in ("DashboardApp", "AppDashboard", "Dashboard", "App"):
        if hasattr(dashboard_mod, name):
            return getattr(dashboard_mod, name)
    try:
        for k, v in vars(dashboard_mod).items():
            if isinstance(v, type) and issubclass(v, ctk.CTk):
                return v
    except Exception:
        pass
    return None

# ================== AUTH MANAGER ==================
class AuthManager:
    def __init__(self):
        self.conn = None

    def verificar_credenciales(self, usuario, password, sede):
        self.conn = conectar_firebird(sede)
        if not self.conn:
            return False, "Error de conexión a la BD."

        query = """SELECT USU_NOMBRE, USU_TIPO
                   FROM TB$USUARIOS
                   WHERE USU_CODIGO = ?
                     AND USU_PASSWORD = ?
                     AND USU_BLOQUEO = 'N'
                     AND USU_ELIMINADO = 'N'"""
        cursor = self.conn.cursor()
        try:
            cursor.execute(query, (usuario, password))
            row = cursor.fetchone()
            cursor.close()
            if row:
                return True, row
            return False, "Credenciales inválidas."
        except fdb.Error as e:
            return False, f"Error BD: {e}"
        finally:
            try:
                self.conn.close()
            except Exception:
                pass

# ================== INTERFAZ GRÁFICA (LOGIN) ==================
ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

class LoginApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        # Configuración básica de la ventana
        self.WIDTH = 750
        self.HEIGHT = 480
        self.title("SERVICIOS_TECNOLOGICOS")
        self.resizable(False, False)
        
        # CÓDIGO PARA CAMBIAR EL ICONO DE LA VENTANA
        self.current_path = os.path.dirname(os.path.realpath(__file__))
        icon_path = os.path.join(self.current_path, "icono.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self._center_window(self.WIDTH, self.HEIGHT)
        self.auth_manager = AuthManager()

        self._cargar_recursos()

        # Configuración de la cuadrícula principal
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._crear_layout()

    def _center_window(self, w, h):
        self.geometry(f"{w}x{h}")
        self.update_idletasks()
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x = (sw // 2) - (w // 2)
        y = (sh // 2) - (h // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _cargar_recursos(self):
        self.bg_left_img = None
        bg_left_path = os.path.join(self.current_path, "login_bg_left.png")
        if os.path.exists(bg_left_path):
            try:
                pil = Image.open(bg_left_path)
                self.bg_left_img = ctk.CTkImage(light_image=pil, dark_image=pil, size=(320, self.HEIGHT))
            except Exception:
                pass

        self.logo_img = None
        logo_path = os.path.join(self.current_path, "logo_empresa.png")
        if os.path.exists(logo_path):
            try:
                pil_logo = Image.open(logo_path)
                self.logo_img = ctk.CTkImage(light_image=pil_logo, dark_image=pil_logo, size=(60, 60))
            except Exception:
                pass

    def _crear_layout(self):
        # =================================================
        # PANEL IZQUIERDO
        # =================================================
        left_width = 320
        left = ctk.CTkFrame(self, width=left_width, height=self.HEIGHT, fg_color="#111827", corner_radius=0)
        left.grid(row=0, column=0, sticky="nsew")
        left.grid_propagate(False)

        if self.bg_left_img:
            ctk.CTkLabel(left, text="", image=self.bg_left_img).place(x=0, y=0, relwidth=1, relheight=1)

        hero = ctk.CTkFrame(left, fg_color="transparent")
        hero.place(relx=0.5, rely=0.5, anchor="center")

        ctk.CTkLabel(hero, text="SISTEMA DE PARKING", font=("Segoe UI", 30, "bold"), text_color="white", justify="center").pack(anchor="center", pady=(0, 5))
        ctk.CTkLabel(hero, text="TECNOLOGYDYL", font=("Segoe UI", 18, "bold"), text_color="#A5B4FC", justify="center").pack(anchor="center", pady=(0, 20))
        ctk.CTkLabel(hero, text="Control de acceso y\nestacionamiento.", font=("Segoe UI", 24, "bold"), text_color="#D1D5DB", justify="center").pack(anchor="center", pady=(10, 0))

        # =================================================
        # PANEL DERECHO
        # =================================================
        right = ctk.CTkFrame(self, fg_color="#F8FAFC", corner_radius=0)
        right.grid(row=0, column=1, sticky="nsew")

        center_box = ctk.CTkFrame(right, fg_color="transparent")
        center_box.place(relx=0.5, rely=0.5, anchor="center", relwidth=0.85)

        if self.logo_img:
            ctk.CTkLabel(center_box, text="", image=self.logo_img).pack(pady=(0, 5))

        ctk.CTkLabel(center_box, text="Bienvenido", font=("Segoe UI", 20, "bold"), text_color="#0F172A").pack()
        ctk.CTkLabel(center_box, text="Ingresa tus credenciales", font=("Segoe UI", 11), text_color="#64748B").pack(pady=(0, 15))

        self.user_entry = ctk.CTkEntry(center_box, placeholder_text="Usuario", height=32, 
                                       fg_color="white", border_color="#E2E8F0", text_color="#333")
        self.user_entry.pack(fill="x", pady=(0, 10))

        self.pass_entry = ctk.CTkEntry(center_box, placeholder_text="Contraseña", show="*", height=32, 
                                       fg_color="white", border_color="#E2E8F0", text_color="#333")
        self.pass_entry.pack(fill="x", pady=(0, 10))

        self.sede_combobox = ctk.CTkComboBox(center_box, values=SEDES_DISPONIBLES, height=32, 
                                             fg_color="white", border_color="#E2E8F0", text_color="#333", button_color="#E2E8F0")
        if SEDES_DISPONIBLES:
            self.sede_combobox.set(SEDES_DISPONIBLES[0])
        self.sede_combobox.pack(fill="x", pady=(0, 20)) # Un poco más de espacio antes del botón

        # ---------------------------------------------------------
        # BOTÓN ROJO PROFESIONAL Y MÁS PEQUEÑO
        # ---------------------------------------------------------
        ctk.CTkButton(
            center_box, 
            text="INICIAR SESIÓN", 
            command=self._handle_login,
            width=180,           # Ancho fijo más pequeño
            height=32,           # Altura compacta
            fg_color="#D32F2F",  # Rojo profesional
            hover_color="#B71C1C", # Rojo más oscuro al pasar el mouse
            corner_radius=8,     # Bordes redondeados modernos
            font=("Segoe UI", 12, "bold")
        ).pack() # Se centra automáticamente al no tener fill="x"

        ctk.CTkLabel(right, text="© 2025 Equipark SAS", font=("Segoe UI", 9), text_color="#CBD5E1").place(relx=0.5, rely=0.95, anchor="center")

    def _handle_login(self):
        u = self.user_entry.get().strip()
        p = self.pass_entry.get().strip()
        s = self.sede_combobox.get().strip()

        if not u or not p or not s:
            messagebox.showwarning("Atención", "Todos los campos son obligatorios.")
            return

        ok, res = self.auth_manager.verificar_credenciales(u, p, s)
        if not ok:
            messagebox.showerror("Error", res)
            return

        self.destroy()
        Dash = _get_dashboard_class()
        if Dash:
            try:
                Dash(user_name=res[0], user_code=u, current_sede=s).mainloop()
            except Exception as e:
                messagebox.showerror("Error Dashboard", str(e))
        else:
            messagebox.showerror("Error", "No se encontró la clase Dashboard.")

if __name__ == "__main__":
    if ensure_license():
        app = LoginApp()
        app.mainloop()
        