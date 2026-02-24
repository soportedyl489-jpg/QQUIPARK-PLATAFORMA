# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: mod_mensuales_vip.py
# DESCRIPCIÓN: Módulo para la gestión de Mensuales VIP
# --------------------------------------------------------------

import customtkinter as ctk
from tkinter import ttk, messagebox
import threading
from db_config import conectar_firebird

def build(parent, app):
    """Función estándar para que el dashboard cargue el módulo"""
    frame = MensualesVIPFrame(parent, app)
    return frame

class MensualesVIPFrame(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self.app = app
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # --- Título y Controles Superiores ---
        self.header = ctk.CTkFrame(self, fg_color="transparent")
        self.header.grid(row=0, column=0, sticky="ew", padx=20, pady=20)
        
        ctk.CTkLabel(
            self.header, 
            text="⭐ Registro de Mensuales VIP", 
            font=("Segoe UI", 20, "bold"),
            text_color="#0F172A"
        ).pack(side="left")

        self.btn_exportar = ctk.CTkButton(
            self.header,
            text="Excel",
            width=100,
            fg_color="#16A34A",
            hover_color="#15803D",
            command=self._exportar_excel
        )
        self.btn_exportar.pack(side="right", padx=5)

        self.btn_refrescar = ctk.CTkButton(
            self.header,
            text="Refrescar",
            width=100,
            command=self.cargar_datos
        )
        self.btn_refrescar.pack(side="right", padx=5)

        # --- Tabla (Treeview) ---
        self.container = ctk.CTkFrame(self, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E6EAF2")
        self.container.grid(row=1, column=0, sticky="nsew", padx=20, pady=(0, 20))
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure(0, weight=1)

        cols = ("ID", "PLACA", "NOMBRE", "ESTADO", "VENCE", "CATEGORIA")
        self.tree = ttk.Treeview(self.container, columns=cols, show="headings")
        
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=120)

        vsb = ttk.Scrollbar(self.container, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        vsb.grid(row=0, column=1, sticky="ns", pady=10)

        self.cargar_datos()

    def cargar_datos(self):
        def worker():
            try:
                conn = conectar_firebird(self.app.current_sede)
                cur = conn.cursor()
                # Ajusta el campo VIP según el nombre real en tu base de datos (ej: MEN_VIP)
                query = "SELECT MEN_ID, MEN_PLACA, MEN_NOMBRE, MEN_ESTADO, MEN_FECHA_VENCE, MEN_CATEGORIA FROM TB$MENSUALES WHERE MEN_VIP = 'S' OR MEN_CATEGORIA = 'VIP'"
                cur.execute(query)
                rows = cur.fetchall()
                
                self.app.after(0, lambda: self._update_tree(rows))
                cur.close()
                conn.close()
            except Exception as e:
                self.app.after(0, lambda: messagebox.showerror("Error", f"No se pudo cargar VIPs: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _update_tree(self, rows):
        for it in self.tree.get_children():
            self.tree.delete(it)
        for r in rows:
            self.tree.insert("", "end", values=r)

    def _exportar_excel(self):
        self.app._export_tree_to_excel(self.tree, title="Mensuales_VIP", default_name="vip_report.xlsx")