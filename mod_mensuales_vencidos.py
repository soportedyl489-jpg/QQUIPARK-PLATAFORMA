# --------------------------------------------------------------
# NOMBRE: mod_mensuales_vencidos.py
# DESCRIPCIÓN:
# Módulo embebible para Dashboard (CustomTkinter)
# - Lista mensuales vencidos (MEN_HASTA < fecha corte)
# - Buscador automático
# - Filtro: Todos / Solo VIP / Solo Pago (Mensuales normales)
# - Selector de fecha corte
# - Actualización MASIVA de MEN_DESDE y MEN_HASTA SOLO para seleccionados
# - Popup para cambiar fechas manualmente
# --------------------------------------------------------------

import os
import sys
import csv
import traceback
from datetime import date, datetime

import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog

try:
    from tkcalendar import DateEntry
except Exception:
    DateEntry = None

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

# Asegurar imports locales
RUTA_PROYECTO = os.path.dirname(os.path.abspath(__file__))
if RUTA_PROYECTO not in sys.path:
    sys.path.insert(0, RUTA_PROYECTO)

from db_config import conectar_firebird


TABLA_MENSUALES = "TB$MENSUALES"


def build(parent, app):
    """
    Entrada estándar para el dashboard:
      - parent: frame host donde debe dibujarse
      - app: instancia del dashboard (tiene current_sede, user_code, etc.)
    """
    ui = MensualesVencidosUI(parent=parent, app=app)
    ui.pack(fill="both", expand=True)
    return ui


class MensualesVencidosUI(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self.app = app

        # ---------- Top ----------
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=14, pady=(14, 8))

        title = ctk.CTkFrame(top, fg_color="transparent")
        title.pack(side="left")
        ctk.CTkLabel(title, text="Mensuales vencidos", font=("Segoe UI", 16, "bold")).pack(anchor="w")
        ctk.CTkLabel(title, text="MEN_HASTA < fecha corte", font=("Segoe UI", 11)).pack(anchor="w")

        def btn(text, cmd, fg="#2563EB", hov="#1D4ED8"):
            return ctk.CTkButton(
                top, text=text, command=cmd,
                fg_color=fg, hover_color=hov,
                text_color="white", height=36,
                corner_radius=10, font=("Segoe UI", 11, "bold")
            )

        btn("Exportar Excel", self._export_excel, fg="#0F172A", hov="#111827").pack(side="right", padx=6)
        btn("Exportar CSV", self._export_csv, fg="#334155", hov="#475569").pack(side="right", padx=6)
        btn("Refrescar", self._refresh, fg="#2563EB", hov="#1D4ED8").pack(side="right", padx=6)

        # ---------- Filtros (como tu imagen) ----------
        filtros = ctk.CTkFrame(self, corner_radius=14)
        filtros.pack(fill="x", padx=14, pady=(0, 10))

        # Grid “tipo / buscar / fecha / hoy / aplicar”
        filtros.grid_columnconfigure(20, weight=1)

        ctk.CTkLabel(filtros, text="Tipo:", font=("Segoe UI", 11)).grid(row=0, column=0, padx=12, pady=12, sticky="w")
        self.tipo_var = ctk.StringVar(value="Todos")
        self.tipo_cb = ctk.CTkComboBox(
            filtros,
            values=["Todos", "Solo VIP", "Solo Pago"],
            variable=self.tipo_var,
            width=180,
            command=lambda _v=None: self._apply_filters_auto()
        )
        self.tipo_cb.grid(row=0, column=1, padx=(0, 12), pady=12, sticky="w")

        ctk.CTkLabel(filtros, text="Buscar:", font=("Segoe UI", 11)).grid(row=0, column=2, padx=12, pady=12, sticky="w")
        self.search_var = ctk.StringVar(value="")
        self.search_entry = ctk.CTkEntry(filtros, textvariable=self.search_var, width=260)
        self.search_entry.grid(row=0, column=3, padx=(0, 12), pady=12, sticky="w")
        # buscador automático (tecla suelta)
        self.search_entry.bind("<KeyRelease>", lambda _e=None: self._apply_filters_auto())

        # Fecha corte (lo que define vencidos MEN_HASTA < corte)
        ctk.CTkLabel(filtros, text="Corte:", font=("Segoe UI", 11)).grid(row=0, column=4, padx=12, pady=12, sticky="w")

        if DateEntry is None:
            self.corte_entry = ctk.CTkEntry(filtros, width=140)
            self.corte_entry.insert(0, date.today().strftime("%Y-%m-%d"))
            self.corte_entry.grid(row=0, column=5, padx=(0, 12), pady=12, sticky="w")
        else:
            self.corte_cal = DateEntry(filtros, width=12, date_pattern="dd/mm/yyyy")
            self.corte_cal.set_date(date.today())
            self.corte_cal.grid(row=0, column=5, padx=(0, 12), pady=12, sticky="w")
            self.corte_cal.bind("<<DateEntrySelected>>", lambda _e=None: self._apply_filters_auto())

        self.btn_hoy = ctk.CTkButton(
            filtros, text="Hoy", height=34, corner_radius=10,
            fg_color="#E2E8F0", hover_color="#CBD5E1", text_color="#0F172A",
            command=self._set_today
        )
        self.btn_hoy.grid(row=0, column=6, padx=(0, 12), pady=12, sticky="w")

        self.btn_aplicar = ctk.CTkButton(
            filtros, text="Aplicar Filtros 🔎",
            height=34, corner_radius=10,
            fg_color="#2563EB", hover_color="#1D4ED8", text_color="white",
            command=self._refresh
        )
        self.btn_aplicar.grid(row=0, column=7, padx=(0, 12), pady=12, sticky="e")

        # ---------- Acciones masivas ----------
        acciones = ctk.CTkFrame(self, fg_color="transparent")
        acciones.pack(fill="x", padx=14, pady=(0, 8))
        acciones.grid_columnconfigure(0, weight=1)

        self.info_lbl = ctk.CTkLabel(acciones, text="—", font=("Segoe UI", 11))
        self.info_lbl.grid(row=0, column=0, sticky="w")

        self.btn_update = ctk.CTkButton(
            acciones, text="Actualizar fechas seleccionados",
            height=34, corner_radius=10,
            fg_color="#16A34A", hover_color="#15803D", text_color="white",
            command=self._popup_update_fechas
        )
        self.btn_update.grid(row=0, column=1, sticky="e")

        # ---------- Tabla ----------
        card = ctk.CTkFrame(self, corner_radius=14)
        card.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        card.grid_rowconfigure(0, weight=1)
        card.grid_columnconfigure(0, weight=1)

        cols = (
            "MEN_ID", "MEN_PLACA", "MEN_NOMBRE", "MEN_DOCUMENTO",
            "MEN_DESDE", "MEN_HASTA", "MEN_VIP", "MEN_LOTE", "MEN_FACILITY_CODE"
        )

        self.tree = ttk.Treeview(card, columns=cols, show="headings", selectmode="extended")
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=150)

        vsb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(card, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew", padx=12, pady=12)
        vsb.grid(row=0, column=1, sticky="ns", pady=12)
        hsb.grid(row=1, column=0, sticky="ew", padx=12)

        self._refresh()

    # ---------------- Helpers ----------------
    def _set_today(self):
        try:
            if DateEntry is None:
                self.corte_entry.delete(0, "end")
                self.corte_entry.insert(0, date.today().strftime("%Y-%m-%d"))
            else:
                self.corte_cal.set_date(date.today())
            self._refresh()
        except Exception:
            pass

    def _get_corte_date(self) -> date:
        if DateEntry is None:
            s = (self.corte_entry.get() or "").strip()
            try:
                return datetime.strptime(s, "%Y-%m-%d").date()
            except Exception:
                return date.today()
        else:
            return self.corte_cal.get_date()

    def _apply_filters_auto(self):
        # Auto: solo refresca cuando el usuario escribe (sin spamear demasiado)
        # Puedes ajustar el delay si quieres
        self.after_cancel(getattr(self, "_job", "after#0")) if hasattr(self, "_job") else None
        self._job = self.after(250, self._refresh)

    def _clear_tree(self):
        for it in self.tree.get_children():
            self.tree.delete(it)

    def _err(self, title, e: Exception):
        try:
            # si el dashboard tiene logging, úsalo
            if hasattr(self.app, "log_exception"):
                self.app.log_exception(title, e)
        except Exception:
            pass

        messagebox.showerror(title, f"{e.__class__.__name__}: {e}")

    # ---------------- Data ----------------
    def _refresh(self):
        try:
            self._clear_tree()

            corte = self._get_corte_date()
            tipo = (self.tipo_var.get() or "Todos").strip()
            q = (self.search_var.get() or "").strip().upper()

            where = ["CAST(MEN_HASTA AS DATE) < CAST(? AS DATE)"]
            params = [corte.strftime("%Y-%m-%d")]

            # VIP / Pago
            if tipo == "Solo VIP":
                where.append("COALESCE(MEN_VIP,'N') = 'S'")
            elif tipo == "Solo Pago":
                where.append("COALESCE(MEN_VIP,'N') <> 'S'")

            # Búsqueda
            if q:
                like = f"%{q}%"
                where.append("("
                             "UPPER(COALESCE(MEN_PLACA,'')) LIKE ? OR "
                             "UPPER(COALESCE(MEN_NOMBRE,'')) LIKE ? OR "
                             "UPPER(COALESCE(MEN_DOCUMENTO,'')) LIKE ? "
                             ")")
                params.extend([like, like, like])

            where_sql = " WHERE " + " AND ".join(where)

            sql = f"""
                SELECT
                    COALESCE(MEN_ID,'') as MEN_ID,
                    COALESCE(MEN_PLACA,'') as MEN_PLACA,
                    COALESCE(MEN_NOMBRE,'') as MEN_NOMBRE,
                    COALESCE(MEN_DOCUMENTO,'') as MEN_DOCUMENTO,
                    MEN_DESDE,
                    MEN_HASTA,
                    COALESCE(MEN_VIP,'') as MEN_VIP,
                    COALESCE(MEN_LOTE,'') as MEN_LOTE,
                    MEN_FACILITY_CODE
                FROM {TABLA_MENSUALES}
                {where_sql}
                ORDER BY MEN_HASTA DESC
            """

            conn = conectar_firebird(self.app.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(sql, params)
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
                self.tree.insert("", "end", values=out)

            self.info_lbl.configure(
                text=f"Registros: {len(rows)} • Corte: {corte.strftime('%Y-%m-%d')} • Filtro: {tipo} • Buscar: {q or '-'}"
            )

        except Exception as e:
            self._err("Mensuales vencidos", e)

    # ---------------- Export ----------------
    def _export_csv(self):
        try:
            if not self.tree.get_children():
                messagebox.showinfo("Exportar CSV", "No hay datos para exportar.")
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

            messagebox.showinfo("Exportar CSV", "Archivo guardado.")
        except Exception as e:
            self._err("Exportar CSV", e)

    def _export_excel(self):
        try:
            if not self.tree.get_children():
                messagebox.showinfo("Exportar Excel", "No hay datos para exportar.")
                return
            if Workbook is None:
                messagebox.showwarning("Falta dependencia", "Instala openpyxl:\n\npip install openpyxl")
                return

            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                title="Guardar como"
            )
            if not filename:
                return

            wb = Workbook()
            ws = wb.active
            ws.title = "Mensuales vencidos"

            cols = list(self.tree["columns"])
            ws.append(cols)

            for iid in self.tree.get_children():
                ws.append(list(self.tree.item(iid, "values")))

            wb.save(filename)
            messagebox.showinfo("Exportar Excel", "Archivo guardado.")
        except Exception as e:
            self._err("Exportar Excel", e)

    # ---------------- Update masivo ----------------
    def _popup_update_fechas(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Actualizar", "Seleccione uno o más registros.")
            return

        ids = []
        for iid in sel:
            vals = self.tree.item(iid, "values")
            # MEN_ID es la primera columna
            ids.append(vals[0])

        win = ctk.CTkToplevel(self)
        win.title("Actualizar fechas (seleccionados)")
        win.geometry("420x260")
        win.grab_set()

        body = ctk.CTkFrame(win, corner_radius=14)
        body.pack(fill="both", expand=True, padx=12, pady=12)
        body.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(body, text=f"Seleccionados: {len(ids)}", font=("Segoe UI", 12, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", padx=12, pady=(12, 8)
        )

        ctk.CTkLabel(body, text="Nuevo DESDE:", font=("Segoe UI", 11)).grid(row=1, column=0, sticky="w", padx=12, pady=10)
        ctk.CTkLabel(body, text="Nuevo HASTA:", font=("Segoe UI", 11)).grid(row=2, column=0, sticky="w", padx=12, pady=10)

        if DateEntry is None:
            ent_desde = ctk.CTkEntry(body)
            ent_hasta = ctk.CTkEntry(body)
            ent_desde.insert(0, date.today().strftime("%Y-%m-%d"))
            ent_hasta.insert(0, date.today().strftime("%Y-%m-%d"))
            ent_desde.grid(row=1, column=1, sticky="ew", padx=12, pady=10)
            ent_hasta.grid(row=2, column=1, sticky="ew", padx=12, pady=10)
        else:
            ent_desde = DateEntry(body, width=12, date_pattern="dd/mm/yyyy")
            ent_hasta = DateEntry(body, width=12, date_pattern="dd/mm/yyyy")
            ent_desde.set_date(date.today())
            ent_hasta.set_date(date.today())
            ent_desde.grid(row=1, column=1, sticky="w", padx=12, pady=10)
            ent_hasta.grid(row=2, column=1, sticky="w", padx=12, pady=10)

        def _parse_date(entry):
            if DateEntry is None:
                s = (entry.get() or "").strip()
                return datetime.strptime(s, "%Y-%m-%d").date()
            return entry.get_date()

        def aplicar():
            try:
                d1 = _parse_date(ent_desde)
                d2 = _parse_date(ent_hasta)

                if d2 < d1:
                    messagebox.showwarning("Validación", "HASTA no puede ser menor que DESDE.")
                    return

                if not messagebox.askyesno(
                    "Confirmar",
                    f"¿Actualizar MEN_DESDE y MEN_HASTA a:\n\nDESDE: {d1}\nHASTA: {d2}\n\nPara {len(ids)} registro(s)?"
                ):
                    return

                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                sql = f"""
                    UPDATE {TABLA_MENSUALES}
                       SET MEN_DESDE = ?,
                           MEN_HASTA = ?
                     WHERE MEN_ID = ?
                """
                params = [(d1.strftime("%Y-%m-%d"), d2.strftime("%Y-%m-%d"), mid) for mid in ids]
                cur.executemany(sql, params)
                conn.commit()
                cur.close()
                conn.close()

                messagebox.showinfo("Actualizar", "Fechas actualizadas correctamente.")
                win.destroy()
                self._refresh()

            except Exception as e:
                self._err("Actualizar fechas", e)

        btns = ctk.CTkFrame(body, fg_color="transparent")
        btns.grid(row=3, column=0, columnspan=2, pady=14)

        ctk.CTkButton(btns, text="Actualizar", fg_color="#16A34A", hover_color="#15803D",
                      text_color="white", corner_radius=10, command=aplicar).pack(side="left", padx=6)
        ctk.CTkButton(btns, text="Cancelar", fg_color="#94A3B8", hover_color="#64748B",
                      text_color="white", corner_radius=10, command=win.destroy).pack(side="left", padx=6)
