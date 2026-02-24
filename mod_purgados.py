import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
from datetime import date, datetime
import threading

from tkcalendar import DateEntry

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from db_config import conectar_firebird, TABLA_VEHICULOS


class VehiculosModule(ctk.CTkFrame):
    """
    HISTÓRICO DE PURGAS + CALENDARIO + CONTADOR + RESTAURAR + PROGRESO
    - Filtra purgados por fecha de entrada
    - Muestra barra % y solo al 100% pinta la tabla
    - Exporta Excel con todas las columnas
    """

    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self.app = app
        self.current_sede = getattr(app, "current_sede", "PRINCIPAL")

        # Colores
        self.PRIMARY = "#2563EB"
        self.DARK_BTN = "#111827"
        self.DANGER = "#DC2626"
        self.CARD_BG = "#FFFFFF"
        self.BORDER = "#E6EAF2"
        self.TXT = "#0F172A"
        self.MUTED = "#64748B"

        # Detectados
        self._col_index = {}
        self._fecha_entrada_col = None
        self._salida_cols = []

        self._build_ui()
        self._init_schema()
        self._cargar_datos()

    # ==========================================================
    # UI
    # ==========================================================
    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

        # HEADER
        header_row = ctk.CTkFrame(self, fg_color="transparent")
        header_row.grid(row=0, column=0, sticky="ew", padx=20, pady=(20, 10))

        title_frame = ctk.CTkFrame(header_row, fg_color="transparent")
        title_frame.pack(side="left")
        ctk.CTkLabel(title_frame, text="Vehículos Purgados", font=("Segoe UI", 26, "bold"), text_color=self.TXT).pack(anchor="w")
        ctk.CTkLabel(title_frame, text="Histórico por fecha de entrada", font=("Segoe UI", 13), text_color=self.MUTED).pack(anchor="w")

        btn_box = ctk.CTkFrame(header_row, fg_color="transparent")
        btn_box.pack(side="right")

        ctk.CTkButton(
            btn_box,
            text="Restaurar a Normal",
            fg_color=self.DANGER,
            height=40,
            command=self._restaurar_seleccion
        ).pack(side="left", padx=5)

        ctk.CTkButton(
            btn_box,
            text="Exportar Excel (todas columnas)",
            fg_color=self.DARK_BTN,
            height=40,
            command=self._exportar_excel_todas_columnas
        ).pack(side="left", padx=5)

        ctk.CTkButton(
            btn_box,
            text="Refrescar",
            fg_color=self.PRIMARY,
            height=40,
            command=self._cargar_datos
        ).pack(side="left", padx=5)

        # FILTROS
        filter_card = ctk.CTkFrame(self, fg_color=self.CARD_BG, border_width=1, border_color=self.BORDER, corner_radius=15)
        filter_card.grid(row=1, column=0, sticky="ew", padx=20, pady=10)

        inner = ctk.CTkFrame(filter_card, fg_color="transparent")
        inner.pack(padx=20, pady=15, fill="x")

        ctk.CTkLabel(inner, text="Fecha Inicial:", text_color=self.TXT).pack(side="left", padx=(0, 5))
        self.cal_fi = DateEntry(inner, width=12, background="darkblue", foreground="white", date_pattern="dd/mm/yyyy")
        self.cal_fi.set_date(date.today())
        self.cal_fi.pack(side="left", padx=(0, 15))

        ctk.CTkLabel(inner, text="Fecha Final:", text_color=self.TXT).pack(side="left", padx=(0, 5))
        self.cal_ff = DateEntry(inner, width=12, background="darkblue", foreground="white", date_pattern="dd/mm/yyyy")
        self.cal_ff.set_date(date.today())
        self.cal_ff.pack(side="left", padx=(0, 15))

        self.cmb_estado = ctk.CTkComboBox(inner, values=["Entradas (Activos)", "Salidas", "Todos"], width=180)
        self.cmb_estado.set("Todos")
        self.cmb_estado.pack(side="left", padx=(0, 20))

        ctk.CTkButton(inner, text="Aplicar Filtros 🔑", fg_color=self.PRIMARY, command=self._cargar_datos).pack(side="left", padx=(0, 15))

        self.lbl_count = ctk.CTkLabel(inner, text="Registros: 0", text_color=self.MUTED)
        self.lbl_count.pack(side="right")

        # ====== BARRA DE PROGRESO (arriba) ======
        progress_card = ctk.CTkFrame(self, fg_color=self.CARD_BG, border_width=1, border_color=self.BORDER, corner_radius=15)
        progress_card.grid(row=2, column=0, sticky="ew", padx=20, pady=(0, 10))
        progress_card.grid_columnconfigure(0, weight=1)

        self.progress_label = ctk.CTkLabel(progress_card, text="Progreso: 0%", text_color=self.MUTED)
        self.progress_label.grid(row=0, column=0, sticky="w", padx=15, pady=(10, 5))

        self.progress_bar = ctk.CTkProgressBar(progress_card)
        self.progress_bar.grid(row=1, column=0, sticky="ew", padx=15, pady=(0, 12))
        self.progress_bar.set(0)

        # TABLA
        table_bg = ctk.CTkFrame(self, fg_color=self.CARD_BG, corner_radius=15, border_width=1, border_color=self.BORDER)
        table_bg.grid(row=3, column=0, sticky="nsew", padx=20, pady=(0, 20))

        cols = ("ID", "PLACA", "TIPO", "ENTRADA", "USUARIO", "SALIDA", "ESTACION")
        self.tree = ttk.Treeview(table_bg, columns=cols, show="headings", selectmode="extended")
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, anchor="center", width=140)
        self.tree.pack(fill="both", expand=True, padx=10, pady=10)

        style = ttk.Style()
        try:
            style.theme_use("default")
        except Exception:
            pass
        style.map("Treeview", background=[("selected", "#2563EB")], foreground=[("selected", "white")])

        if hasattr(self.app, "_bind_tree_autofit"):
            self.app._bind_tree_autofit(self.tree)

        # Auto-recarga
        self.cal_fi.bind("<<DateEntrySelected>>", lambda e: self._cargar_datos())
        self.cal_ff.bind("<<DateEntrySelected>>", lambda e: self._cargar_datos())
        self.cmb_estado.configure(command=lambda _: self._cargar_datos())

    # ==========================================================
    # Detectar columnas reales
    # ==========================================================
    def _init_schema(self):
        conn = None
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                messagebox.showerror("BD", "No se pudo conectar a la base de datos.")
                return
            cur = conn.cursor()
            cur.execute(f"SELECT FIRST 1 * FROM {TABLA_VEHICULOS}")
            cols = [d[0] for d in cur.description]
            self._col_index = {c.upper(): i for i, c in enumerate(cols)}

            # Fecha entrada
            for cand in ["VEH_FH_ENTRADA", "VEH_FE_ENTRADA", "VEH_FEC_ENTRADA", "FECHA_ENTRADA", "FH_ENTRADA"]:
                if cand in self._col_index:
                    self._fecha_entrada_col = cand
                    break
            if not self._fecha_entrada_col:
                self._fecha_entrada_col = "VEH_FE_ENTRADA"

            # Columnas salida (si existen)
            salida_candidates = ["VEH_FH_SALIDA", "VEH_FE_SALIDA", "VEH_HO_SALIDA", "VEH_FEC_SALIDA", "FH_SALIDA", "FECHA_SALIDA"]
            self._salida_cols = [c for c in salida_candidates if c in self._col_index]

        except Exception as e:
            messagebox.showerror("BD", f"No se pudo leer estructura de tabla:\n{repr(e)}")
        finally:
            try:
                if conn:
                    conn.close()
            except Exception:
                pass

    # ==========================================================
    # Helpers
    # ==========================================================
    def _get_filters(self):
        fi = self.cal_fi.get_date()
        ff = self.cal_ff.get_date()
        if ff < fi:
            raise ValueError("La Fecha Final no puede ser menor que la Fecha Inicial.")
        return fi.strftime("%Y-%m-%d"), ff.strftime("%Y-%m-%d"), self.cmb_estado.get()

    def _fmt_dt(self, v):
        if v is None:
            return ""
        if isinstance(v, datetime):
            return v.strftime("%d/%m/%Y %H:%M")
        if isinstance(v, date):
            return v.strftime("%d/%m/%Y")
        return str(v)

    def _get_val(self, row, *possible_cols):
        for c in possible_cols:
            idx = self._col_index.get(c.upper())
            if idx is not None:
                return row[idx]
        return None

    def _set_progress(self, percent):
        # percent: 0..100
        if percent < 0: percent = 0
        if percent > 100: percent = 100
        self.progress_label.configure(text=f"Progreso: {percent}%")
        self.progress_bar.set(percent / 100.0)

    def _update_count(self):
        self.lbl_count.configure(text=f"Registros: {len(self.tree.get_children())}")

    # ==========================================================
    # CARGAR DATOS con barra de progreso (0-100)
    # - NO muestra registros hasta llegar a 100%
    # ==========================================================
    def _cargar_datos(self):
        # limpiar tabla y reset progress
        for i in self.tree.get_children():
            self.tree.delete(i)
        self._update_count()
        self._set_progress(0)

        try:
            f1, f2, estado = self._get_filters()
        except Exception as e:
            messagebox.showwarning("Filtros", str(e))
            return

        fecha_col = (self._fecha_entrada_col or "VEH_FE_ENTRADA")

        def run_sql():
            conn = None
            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    self.after(0, lambda: messagebox.showerror("BD", "No se pudo conectar a la base de datos."))
                    return
                cur = conn.cursor()

                # Construir WHERE base
                where = f"""
                    COALESCE(VEH_PURGADO,'N')='S'
                    AND CAST({fecha_col} AS DATE) BETWEEN ? AND ?
                """
                params = [f1, f2]

                # Estado si hay columnas salida
                extra_estado = ""
                if self._salida_cols:
                    null_conds = " AND ".join([f"{c} IS NULL" for c in self._salida_cols])
                    notnull_conds = " OR ".join([f"{c} IS NOT NULL" for c in self._salida_cols])
                    if "Activos" in estado:
                        extra_estado = f" AND ({null_conds})"
                    elif "Salidas" in estado:
                        extra_estado = f" AND ({notnull_conds})"

                # 1) COUNT para porcentaje real
                cur.execute(f"SELECT COUNT(*) FROM {TABLA_VEHICULOS} WHERE {where} {extra_estado}", params)
                total = cur.fetchone()[0] or 0

                # 2) Traer filas
                cur.execute(f"SELECT * FROM {TABLA_VEHICULOS} WHERE {where} {extra_estado} ORDER BY VEH_ID DESC", params)
                rows = cur.fetchall()

                # Progreso durante procesamiento (no mostramos aún en tabla)
                view_data = []
                processed = 0

                for r in rows:
                    processed += 1

                    vid = self._get_val(r, "VEH_ID", "ID")
                    placa = self._get_val(r, "VEH_PLACA", "PLACA")
                    vtipo = self._get_val(r, "VEH_TIPO", "TIPO")
                    entrada = self._get_val(r, fecha_col)
                    usuario = self._get_val(r, "VEH_USUARIO", "USUARIO")
                    salida = self._get_val(r, "VEH_FH_SALIDA", "VEH_FE_SALIDA", "FECHA_SALIDA", "FH_SALIDA")
                    estacion = self._get_val(r, "VEH_ESTACION", "ESTACION")

                    view_data.append((
                        "" if vid is None else str(vid).strip(),
                        "" if placa is None else str(placa).strip(),
                        "" if vtipo is None else str(vtipo).strip(),
                        self._fmt_dt(entrada),
                        "" if usuario is None else str(usuario).strip(),
                        self._fmt_dt(salida),
                        "" if estacion is None else str(estacion).strip()
                    ))

                    if total > 0:
                        pct = int((processed / total) * 100)
                    else:
                        pct = 100

                    # Actualizar UI cada cierto número para no saturar
                    if processed == 1 or processed == total or (processed % 25 == 0):
                        self.after(0, lambda p=pct: self._set_progress(p))

                # Garantizar 100
                self.after(0, lambda: self._set_progress(100))

                # 3) Mostrar registros SOLO al 100%
                def show_table():
                    for row in view_data:
                        self.tree.insert("", "end", values=row)
                    self._update_count()

                self.after(0, show_table)

            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Error", f"No se pudo cargar:\n{repr(e)}"))
                self.after(0, lambda: self._set_progress(0))
            finally:
                try:
                    if conn:
                        conn.close()
                except Exception:
                    pass

        threading.Thread(target=run_sql, daemon=True).start()

    # ==========================================================
    # RESTAURAR SELECCIÓN
    # ==========================================================
    def _restaurar_seleccion(self):
        items = self.tree.selection()
        if not items:
            messagebox.showwarning("Restaurar", "Seleccione uno o varios registros.")
            return

        ids = []
        for iid in items:
            vals = self.tree.item(iid).get("values", [])
            if vals and vals[0] is not None:
                rid = str(vals[0]).strip()
                if rid:
                    ids.append(rid)
        ids = list(dict.fromkeys(ids))

        if not ids:
            messagebox.showwarning("Restaurar", "No se pudieron leer los IDs seleccionados.")
            return

        if not messagebox.askyesno("Confirmar", f"Se restaurarán {len(ids)} registros a estado NORMAL.\n¿Desea continuar?"):
            return

        def run_update():
            conn = None
            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    self.after(0, lambda: messagebox.showerror("BD", "No se pudo conectar a la base de datos."))
                    return
                cur = conn.cursor()

                ph = ",".join(["?"] * len(ids))
                cur.execute(
                    f"UPDATE {TABLA_VEHICULOS} SET VEH_PURGADO='N' WHERE CAST(VEH_ID AS VARCHAR(50)) IN ({ph})",
                    tuple(ids)
                )
                conn.commit()

                def remove_rows():
                    for iid in list(items):
                        try:
                            self.tree.delete(iid)
                        except Exception:
                            pass
                    self.tree.selection_remove(self.tree.selection())
                    self._update_count()
                    messagebox.showinfo("Restaurar", f"Registros restaurados: {len(ids)}")

                self.after(0, remove_rows)

            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Restaurar", f"No se pudo restaurar:\n{repr(e)}"))
            finally:
                try:
                    if conn:
                        conn.close()
                except Exception:
                    pass

        threading.Thread(target=run_update, daemon=True).start()

    # ==========================================================
    # EXPORTAR EXCEL (todas columnas)
    # ==========================================================
    def _exportar_excel_todas_columnas(self):
        try:
            f1, f2, estado = self._get_filters()
        except Exception as e:
            messagebox.showwarning("Filtros", str(e))
            return

        fecha_col = (self._fecha_entrada_col or "VEH_FE_ENTRADA")

        default_name = f"Vehiculos_Purgados_{f1.replace('-','')}_{f2.replace('-','')}.xlsx"
        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=default_name
        )
        if not save_path:
            return

        def run_export():
            conn = None
            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    self.after(0, lambda: messagebox.showerror("BD", "No se pudo conectar a la base de datos."))
                    return
                cur = conn.cursor()

                where = f"""
                    COALESCE(VEH_PURGADO,'N')='S'
                    AND CAST({fecha_col} AS DATE) BETWEEN ? AND ?
                """
                params = [f1, f2]

                extra_estado = ""
                if self._salida_cols:
                    null_conds = " AND ".join([f"{c} IS NULL" for c in self._salida_cols])
                    notnull_conds = " OR ".join([f"{c} IS NOT NULL" for c in self._salida_cols])
                    if "Activos" in estado:
                        extra_estado = f" AND ({null_conds})"
                    elif "Salidas" in estado:
                        extra_estado = f" AND ({notnull_conds})"

                cur.execute(f"SELECT * FROM {TABLA_VEHICULOS} WHERE {where} {extra_estado} ORDER BY VEH_ID DESC", params)
                rows = cur.fetchall()
                colnames = [d[0] for d in cur.description]

                wb = Workbook()
                ws = wb.active
                ws.title = "PURGADOS"

                ws.append(colnames)
                header_fill = PatternFill("solid", fgColor="1D4ED8")
                for c in ws[1]:
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = header_fill

                for r in rows:
                    out = []
                    for v in r:
                        if isinstance(v, datetime):
                            out.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                        elif isinstance(v, date):
                            out.append(v.strftime("%Y-%m-%d"))
                        else:
                            out.append(v)
                    ws.append(out)

                wb.save(save_path)
                self.after(0, lambda: messagebox.showinfo("Excel", f"Archivo generado:\n{save_path}"))

            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Excel", f"No se pudo exportar:\n{repr(e)}"))
            finally:
                try:
                    if conn:
                        conn.close()
                except Exception:
                    pass

        threading.Thread(target=run_export, daemon=True).start()


def build(parent, app):
    return VehiculosModule(parent, app)
