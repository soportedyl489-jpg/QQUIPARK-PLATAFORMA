# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: mod_cierre_caja.py
# DESCRIPCIÓN:
# Módulo embebible para Dashboard Equipark: Cierre de Caja
# - Compatible con AppVehiculosDashboard._open_module_in_dashboard
# - Expone build(parent, app) -> Frame
# - Usa conectar_firebird() desde db_config.py
# - Muestra ventas del día (FACTURAS) + totales + export CSV
# --------------------------------------------------------------

import os
import csv
from datetime import datetime, date

import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

from db_config import conectar_firebird

# Si tus tablas cambian de nombre, ajusta aquí:
TABLA_FACTURAS = "TB$FACTURAS"


APP_BG   = "#F4F6FA"
CARD_BG  = "#FFFFFF"
BORDER   = "#E6EAF2"
TXT      = "#0F172A"
MUTED    = "#64748B"
PRIMARY  = "#2563EB"
SUCCESS  = "#16A34A"
DANGER   = "#DC2626"


def build(parent, app):
    """
    Hook estándar para dashboard_app._open_module_in_dashboard()
    parent: frame host
    app: instancia del dashboard (tiene current_sede, user_name, user_code, etc.)
    """
    return CierreCajaFrame(parent=parent, app=app)


class CierreCajaFrame(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color=APP_BG, corner_radius=0)
        self.app = app
        self._build_ui()
        self._load_data()

    def _build_ui(self):
        # Card principal
        card = ctk.CTkFrame(self, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        card.pack(fill="both", expand=True, padx=16, pady=16)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(3, weight=1)

        # Header
        top = ctk.CTkFrame(card, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=14, pady=(14, 6))
        top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(top, text="Cierre de Caja", text_color=TXT, font=("Segoe UI", 16, "bold")).grid(row=0, column=0, sticky="w")
        self.lbl_sub = ctk.CTkLabel(top, text="—", text_color=MUTED, font=("Segoe UI", 11))
        self.lbl_sub.grid(row=1, column=0, sticky="w", pady=(2, 0))

        # KPIs
        kpi = ctk.CTkFrame(card, fg_color="transparent")
        kpi.grid(row=1, column=0, sticky="ew", padx=14, pady=(6, 8))
        for i in range(4):
            kpi.grid_columnconfigure(i, weight=1)

        self.lbl_total = self._kpi_card(kpi, "Total", 0)
        self.lbl_iva   = self._kpi_card(kpi, "IVA", 1)
        self.lbl_subt  = self._kpi_card(kpi, "Subtotal", 2)
        self.lbl_cnt   = self._kpi_card(kpi, "Facturas", 3)

        # Botonera
        btns = ctk.CTkFrame(card, fg_color="transparent")
        btns.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 10))
        btns.grid_columnconfigure(0, weight=1)

        left = ctk.CTkFrame(btns, fg_color="transparent")
        left.grid(row=0, column=0, sticky="w")

        ctk.CTkButton(
            left, text="Refrescar", fg_color=PRIMARY, text_color="white", height=34, corner_radius=10,
            command=self._load_data
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            left, text="Exportar CSV", fg_color="#334155", text_color="white", height=34, corner_radius=10,
            command=self._export_csv
        ).pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            left, text="Cerrar Caja", fg_color=SUCCESS, text_color="white", height=34, corner_radius=10,
            command=self._cerrar_caja
        ).pack(side="left")

        # Tabla detalle
        cols = ("FAC_ID", "FECHA", "TOTAL", "IVA", "USUARIO", "ANULADA")
        self.tree = ttk.Treeview(card, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=140)

        vsb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=3, column=0, sticky="nsew", padx=14, pady=(0, 14))
        vsb.grid(row=3, column=1, sticky="ns", pady=(0, 14))

    def _kpi_card(self, parent, title, col):
        fr = ctk.CTkFrame(parent, fg_color=CARD_BG, corner_radius=14, border_width=1, border_color=BORDER)
        fr.grid(row=0, column=col, sticky="ew", padx=(0, 10) if col < 3 else 0)
        ctk.CTkLabel(fr, text=title, text_color=MUTED, font=("Segoe UI", 11)).pack(anchor="w", padx=12, pady=(10, 0))
        lbl = ctk.CTkLabel(fr, text="—", text_color=TXT, font=("Segoe UI", 18, "bold"))
        lbl.pack(anchor="w", padx=12, pady=(2, 10))
        return lbl

    def _get_dash_date(self):
        # Usa la fecha seleccionada en el dashboard si existe
        try:
            s = getattr(self.app, "dash_date_var", None)
            if s is not None:
                s = s.get().strip()
                return datetime.strptime(s, "%Y-%m-%d").date()
        except Exception:
            pass
        return date.today()

    def _load_data(self):
        for it in self.tree.get_children():
            self.tree.delete(it)

        d = self._get_dash_date()
        self.lbl_sub.configure(
            text=f"Sede: {self.app.current_sede}   •   Fecha: {d.strftime('%Y-%m-%d')}   •   Usuario: {self.app.user_code}"
        )

        total = 0.0
        iva = 0.0
        subtotal = 0.0
        cnt = 0
        rows = []

        try:
            conn = conectar_firebird(self.app.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            # Si tu tabla tiene otros campos, ajusta el SELECT
            cur.execute(f"""
                SELECT
                    FAC_ID,
                    FAC_FE_EMISION,
                    COALESCE(FAC_TOTAL,0),
                    COALESCE(FAC_IVA,0),
                    COALESCE(FAC_USUARIO,''),
                    COALESCE(FAC_ANULADA,'N')
                FROM {TABLA_FACTURAS}
                WHERE CAST(FAC_FE_EMISION AS DATE) = CAST(? AS DATE)
                ORDER BY FAC_FE_EMISION DESC
            """, [d.strftime("%Y-%m-%d")])

            rows = cur.fetchall() or []
            cur.close()
            conn.close()

        except Exception as e:
            messagebox.showerror("Cierre de Caja", str(e))
            return

        for r in rows:
            fac_id = "" if r[0] is None else str(r[0])
            fe = r[1]
            fe_txt = fe.strftime("%Y-%m-%d %H:%M:%S") if isinstance(fe, datetime) else ("" if fe is None else str(fe))
            fac_total = float(r[2] or 0)
            fac_iva = float(r[3] or 0)
            fac_user = "" if r[4] is None else str(r[4])
            anulada = "" if r[5] is None else str(r[5])

            # Solo suma no anuladas
            if anulada.strip().upper() != "S":
                total += fac_total
                iva += fac_iva
                subtotal += (fac_total - fac_iva)
                cnt += 1

            self.tree.insert("", "end", values=(fac_id, fe_txt, f"{fac_total:,.0f}", f"{fac_iva:,.0f}", fac_user, anulada))

        self.lbl_total.configure(text=f"${total:,.0f}")
        self.lbl_iva.configure(text=f"${iva:,.0f}")
        self.lbl_subt.configure(text=f"${subtotal:,.0f}")
        self.lbl_cnt.configure(text=str(cnt))

    def _export_csv(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            title="Exportar cierre a CSV"
        )
        if not path:
            return

        try:
            cols = self.tree["columns"]
            with open(path, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(cols)
                for iid in self.tree.get_children():
                    w.writerow(self.tree.item(iid, "values"))
            messagebox.showinfo("Exportar", "CSV generado correctamente.")
        except Exception as e:
            messagebox.showerror("Exportar", str(e))

    def _cerrar_caja(self):
        """
        Aquí dejamos la acción lista para ampliar:
        - Insertar en TB$CIERRE_CAJA (si existe)
        - Guardar usuario, fecha, total, etc.
        """
        d = self._get_dash_date()
        total_txt = self.lbl_total.cget("text")

        if not messagebox.askyesno("Confirmar", f"¿Desea generar el cierre para {d.strftime('%Y-%m-%d')}?\nTotal: {total_txt}"):
            return

        # Por ahora: confirmación (y queda listo para insertar a una tabla)
        messagebox.showinfo("Cierre de Caja", f"Cierre generado (pendiente de registrar en tabla).\nFecha: {d}\nTotal: {total_txt}")
