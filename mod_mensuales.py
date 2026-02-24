# =================================================================
# MODULO: mod_mensuales.py - CÓDIGO COMPLETO (FINAL + FIX PICO PLACA)
# ✅ Header responsive (botones siempre visibles) + botón EDITAR
# ✅ Dashboard con filtro: texto + tipo + FECHA DESDE/HASTA (MEN_DESDE/MEN_HASTA)
# ✅ Tabla + selección
# ✅ Editar: carga SIEMPRE el registro desde la BD (por MEN_ID)
# ✅ Editar: formulario PRO con SCROLL + 2 columnas + secciones
# ✅ Editar: permite CAMBIAR MEN_ID (con validación de duplicado)
# ✅ MEN_PICOPLACA FIJO "N/A" (no editable) + se fuerza en GUARDAR e IMPORTAR
# ✅ Fecha Masiva + Seleccionar Filtro
# ✅ Importación masiva Excel con consola + log errores
# ✅ Exportar
# =================================================================

import os
import threading
import pandas as pd
from datetime import datetime, date

import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
from tkcalendar import DateEntry

from db_config import conectar_firebird

TABLA_MENSUALES = "TB$MENSUALES"

COL_FULL = [
    "MEN_NOMBRE", "MEN_DIRECCION", "MEN_TELEFONO", "MEN_ID", "MEN_PLACA",
    "MEN_DESDE", "MEN_HASTA", "MEN_FAC_NUMERO", "MEN_VIP", "MEN_LOTE",
    "MEN_FACILITY_CODE", "MEN_PLACA2", "MEN_FAC_PREFIJO", "MEN_ID2",
    "MEN_FACILITY_CODE2", "MEN_VALOR", "MEN_HORARIO", "MEN_DOCUMENTO",
    "MEN_FECHA_LOCATARIO", "MEN_ANTIPASSBACK", "MEN_POSTPAGO", "MEN_CLASE",
    "MEN_LOCATARIO", "MEN_HORAS", "MEN_PICOPLACA", "MEN_BLOQUEADO",
    "MEN_MULTIPLE", "MEN_ACTUALIZADO", "MEN_RENOVAR_0", "MEN_RENOVAR0", "MEN_EMAIL"
]

INT_COLS = {"MEN_ID", "MEN_ID2"}
DATE_COLS = {"MEN_DESDE", "MEN_HASTA", "MEN_FECHA_LOCATARIO", "MEN_ACTUALIZADO"}
NUM_COLS = {"MEN_VALOR"}

ERROR_DIR = r"E:\SF-MENSUALES"
BACKUP_DELETE_DIR = r"E:\MENSUAL-REGISTRO"

REQUIRED_DEFAULTS = {
    "MEN_TELEFONO": "0",
    "MEN_VALOR": 0,
    "MEN_NOMBRE": "N/A",
    "MEN_PLACA": "SINPLACA",
    "MEN_VIP": "N",
    "MEN_PICOPLACA": "N/A",  # ✅ FIJO PARA BD
}

# ---------------- HELPERS ----------------
def _ensure_dir(path: str):
    os.makedirs(path, exist_ok=True)

def _is_na(v):
    try:
        return pd.isna(v)
    except:
        return v is None

def to_int(v):
    if v is None or _is_na(v):
        return None
    try:
        return int(float(str(v).strip()))
    except:
        return None

def to_float(v):
    if v is None or _is_na(v):
        return None
    try:
        s = str(v).strip().replace(",", ".")
        n = float(s)
        return int(n) if n.is_integer() else n
    except:
        return None

def to_str(v):
    if v is None or _is_na(v):
        return None
    s = str(v).strip()
    return s if s else None

def to_date(v):
    if v is None or _is_na(v):
        return None
    if isinstance(v, (pd.Timestamp, datetime)):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if len(s) >= 10:
        try:
            return datetime.strptime(s[:10], "%Y-%m-%d").date()
        except:
            return None
    return None

def coerce_value(col, v):
    if col in INT_COLS:
        return to_int(v)
    if col in DATE_COLS:
        return to_date(v)
    if col in NUM_COLS:
        return to_float(v)
    return to_str(v)

def _fmt(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip() if v is not None else ""


# =================================================================
# CLASE PRINCIPAL
# =================================================================
class MensualesModule(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="#F0F2F5", corner_radius=0)
        self.app = app

        self._load_gen = 0
        self.full_data = {}
        self.seleccionados = {}
        self.db_conn = None
        self.select_all_mode = False

        # Filtros fecha
        self.filtro_desde = None
        self.filtro_hasta = None

        # Consola Importación
        self.import_win = None
        self.pb = None
        self.pb_status = None
        self.console = None

        # Editor
        self._edit_widgets = {}
        self._edit_vars = {}

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._build_header_full()
        self._build_dashboard_filters()
        self._build_table_container()
        self.after(250, self._cargar_async)

    # ---------------- DB ----------------
    def get_db_connection(self):
        try:
            if self.db_conn is None or getattr(self.db_conn, "closed", False):
                self.db_conn = conectar_firebird(self.app.current_sede)
            return self.db_conn
        except Exception as e:
            messagebox.showerror("DB", f"Error conexión:\n{e}")
            return None

    # ---------------- UI: HEADER (RESPONSIVE) ----------------
    def _build_header_full(self):
        header = ctk.CTkFrame(self, fg_color="white", height=90, corner_radius=0)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)
        header.grid_columnconfigure(1, weight=0)

        ctk.CTkLabel(
            header,
            text="📊 Gestión de Mensuales",
            font=("Segoe UI", 22, "bold"),
            text_color="#1E293B"
        ).grid(row=0, column=0, sticky="w", padx=25, pady=10)

        btn_area = ctk.CTkFrame(header, fg_color="transparent")
        btn_area.grid(row=0, column=1, sticky="e", padx=15, pady=10)

        for c in range(4):
            btn_area.grid_columnconfigure(c, weight=1, uniform="btns")

        b_font = ("Segoe UI", 11, "bold")
        btn_opts = dict(font=b_font, height=34)

        ctk.CTkButton(btn_area, text="📥 Subir Excel", fg_color="#4F46E5",
                      command=self._import_excel_massive, **btn_opts)\
            .grid(row=0, column=0, sticky="ew", padx=4, pady=3)

        ctk.CTkButton(btn_area, text="📤 Exportar", fg_color="#10B981",
                      command=self._export_excel, **btn_opts)\
            .grid(row=0, column=1, sticky="ew", padx=4, pady=3)

        ctk.CTkButton(btn_area, text="🔄 Refrescar", fg_color="#64748B",
                      command=self._cargar_async, **btn_opts)\
            .grid(row=0, column=2, sticky="ew", padx=4, pady=3)

        ctk.CTkButton(btn_area, text="✏️ Editar", fg_color="#F59E0B",
                      command=self._edit_selected, **btn_opts)\
            .grid(row=0, column=3, sticky="ew", padx=4, pady=3)

        ctk.CTkButton(btn_area, text="🗑️ Eliminar", fg_color="#DC2626",
                      command=self._delete_massive, **btn_opts)\
            .grid(row=1, column=0, sticky="ew", padx=4, pady=3)

        ctk.CTkButton(btn_area, text="📅 Fecha Masiva", fg_color="#8B5CF6",
                      command=self._update_dates_massive, **btn_opts)\
            .grid(row=1, column=1, sticky="ew", padx=4, pady=3)

        ctk.CTkButton(btn_area, text="✅ Seleccionar Filtro", fg_color="#0EA5E9",
                      command=self._select_all_filter_button, **btn_opts)\
            .grid(row=1, column=2, columnspan=2, sticky="ew", padx=4, pady=3)

    # ---------------- UI: FILTROS (incluye fechas) ----------------
    def _build_dashboard_filters(self):
        container = ctk.CTkFrame(self, fg_color="transparent")
        container.grid(row=1, column=0, sticky="ew", padx=20, pady=15)
        container.grid_columnconfigure(0, weight=1)

        f_card = ctk.CTkFrame(container, fg_color="white", corner_radius=12, border_width=1, border_color="#E2E8F0")
        f_card.grid(row=0, column=0, sticky="nsew", padx=(0, 15))

        ctk.CTkLabel(f_card, text="Mostrar:", font=("Segoe UI", 11, "bold")).grid(row=0, column=0, padx=(15, 5), pady=12)
        self.combo_tipo = ctk.CTkComboBox(
            f_card, values=["Todos", "Solo VIP", "Solo Mensuales"],
            width=150, command=lambda _: self._cargar_async()
        )
        self.combo_tipo.set("Todos")
        self.combo_tipo.grid(row=0, column=1, padx=5, pady=12)

        self.search_var = ctk.StringVar()
        self.search_var.trace_add("write", lambda *a: self._cargar_async())
        ctk.CTkEntry(
            f_card, textvariable=self.search_var,
            placeholder_text="🔍 Buscar nombre o placa...",
            width=280, height=36
        ).grid(row=0, column=2, padx=10, pady=12)

        ctk.CTkLabel(f_card, text="Desde:", font=("Segoe UI", 11, "bold")).grid(row=0, column=3, padx=(10, 5), pady=12, sticky="e")
        self.cal_f_desde = DateEntry(f_card, width=12, date_pattern="yyyy-mm-dd")
        self.cal_f_desde.grid(row=0, column=4, padx=(0, 10), pady=12, sticky="w")

        ctk.CTkLabel(f_card, text="Hasta:", font=("Segoe UI", 11, "bold")).grid(row=0, column=5, padx=(10, 5), pady=12, sticky="e")
        self.cal_f_hasta = DateEntry(f_card, width=12, date_pattern="yyyy-mm-dd")
        self.cal_f_hasta.grid(row=0, column=6, padx=(0, 10), pady=12, sticky="w")

        def aplicar_fechas():
            self.filtro_desde = self.cal_f_desde.get_date()
            self.filtro_hasta = self.cal_f_hasta.get_date()
            self._cargar_async()

        def limpiar_fechas():
            self.filtro_desde = None
            self.filtro_hasta = None
            self._cargar_async()

        ctk.CTkButton(f_card, text="📅 Aplicar", fg_color="#0EA5E9", width=90, command=aplicar_fechas)\
            .grid(row=0, column=7, padx=(0, 8), pady=12)

        ctk.CTkButton(f_card, text="🧹 Limpiar", fg_color="#64748B", width=90, command=limpiar_fechas)\
            .grid(row=0, column=8, padx=(0, 15), pady=12)

        c_card = ctk.CTkFrame(container, fg_color="#FFFFFF", corner_radius=12, border_width=2, border_color="#3B82F6")
        c_card.grid(row=0, column=1, sticky="nsew")
        ctk.CTkLabel(c_card, text="ENCONTRADOS", font=("Segoe UI", 10, "bold"), text_color="#64748B").pack(pady=(10, 0), padx=20)
        self.lbl_contador = ctk.CTkLabel(c_card, text="0", font=("Segoe UI", 28, "bold"), text_color="#2563EB")
        self.lbl_contador.pack(pady=(0, 10))

    # ---------------- UI: TABLA ----------------
    def _build_table_container(self):
        wrap = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        wrap.grid(row=2, column=0, sticky="nsew", padx=20, pady=(0, 20))
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)

        self.cols_vista = ["SEL", "MEN_ID", "MEN_NOMBRE", "MEN_PLACA", "MEN_VIP", "MEN_DESDE", "MEN_HASTA", "MEN_VALOR"]
        self.tree = ttk.Treeview(wrap, columns=self.cols_vista, show="headings", selectmode="none")

        for c in self.cols_vista:
            self.tree.heading(c, text=c.replace("MEN_", ""))
            self.tree.column(c, width=320 if c == "MEN_NOMBRE" else 120, anchor="center")

        self.tree.bind("<ButtonRelease-1>", self._on_click_row)
        self.tree.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)

        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.grid(row=0, column=1, sticky="ns")

    def _on_click_row(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.seleccionados[item] = not self.seleccionados.get(item, False)
            v = list(self.tree.item(item, "values"))
            v[0] = "✅" if self.seleccionados[item] else "☐"
            self.tree.item(item, values=v)

    # ---------------- LOGIC: WHERE FILTROS ----------------
    def _build_where_from_filters(self):
        search_q = self.search_var.get().upper().strip()
        tipo_f = self.combo_tipo.get()
        where_clause, params = " WHERE 1=1", []

        if search_q:
            where_clause += " AND (UPPER(MEN_NOMBRE) CONTAINING ? OR UPPER(MEN_PLACA) CONTAINING ?)"
            params.extend([search_q, search_q])

        if tipo_f == "Solo VIP":
            where_clause += " AND UPPER(TRIM(COALESCE(MEN_VIP, ''))) = 'S'"
        elif tipo_f == "Solo Mensuales":
            where_clause += " AND UPPER(TRIM(COALESCE(MEN_VIP, ''))) = 'N'"

        if self.filtro_desde:
            where_clause += " AND MEN_DESDE >= ?"
            params.append(self.filtro_desde)

        if self.filtro_hasta:
            where_clause += " AND MEN_HASTA <= ?"
            params.append(self.filtro_hasta)

        return where_clause, params, tipo_f

    # ---------------- LOGIC: CARGA ----------------
    def _cargar_async(self):
        self._load_gen += 1
        gen = self._load_gen

        def worker():
            conn = self.get_db_connection()
            if not conn:
                return
            try:
                cur = conn.cursor()
                where, params, _ = self._build_where_from_filters()

                cur.execute(f"SELECT COUNT(*) FROM {TABLA_MENSUALES} {where}", params)
                total = cur.fetchone()[0]

                cur.execute(f"SELECT FIRST 500 {', '.join(COL_FULL)} FROM {TABLA_MENSUALES} {where}", params)
                rows = cur.fetchall()
                cur.close()

                self.after(0, lambda: self._fill_table(rows, gen, total))
            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Error", f"Fallo al cargar:\n{e}"))

        threading.Thread(target=worker, daemon=True).start()

    def _fill_table(self, rows, gen, total):
        if gen != self._load_gen:
            return

        self.select_all_mode = False

        self.tree.delete(*self.tree.get_children())
        self.full_data.clear()
        self.seleccionados.clear()

        for r in rows:
            d = dict(zip(COL_FULL, r))
            is_vip = "⭐ SI" if str(d.get("MEN_VIP", "")).strip().upper() == "S" else "NO"
            vista = [
                "☐",
                d.get("MEN_ID"),
                _fmt(d.get("MEN_NOMBRE")),
                _fmt(d.get("MEN_PLACA")),
                is_vip,
                _fmt(d.get("MEN_DESDE")),
                _fmt(d.get("MEN_HASTA")),
                _fmt(d.get("MEN_VALOR")),
            ]
            iid = self.tree.insert("", "end", values=vista)
            self.full_data[iid] = d
            self.seleccionados[iid] = False

        self.lbl_contador.configure(text=str(total))

    def _select_all_filter_button(self):
        self.select_all_mode = True
        for iid in self.tree.get_children():
            self.seleccionados[iid] = True
            v = list(self.tree.item(iid, "values"))
            v[0] = "✅"
            self.tree.item(iid, values=v)
        messagebox.showinfo("Selección masiva", "Se marcaron los visibles. La acción aplicará a todo el filtro.")

    # =================================================================
    # EDITAR (carga desde BD) + PERMITE CAMBIAR MEN_ID + PICO PLACA FIJO
    # =================================================================
    def _edit_selected(self):
        if self.select_all_mode:
            return messagebox.showwarning("Editar", "No se puede editar en modo 'Seleccionar Filtro'. Refresca y marca solo 1 registro.")

        ids = [iid for iid, s in self.seleccionados.items() if s]
        if not ids:
            return messagebox.showwarning("Editar", "Marca una fila para editar.")
        if len(ids) > 1:
            return messagebox.showwarning("Editar", "Edita de a 1 registro. Marca solo una fila.")

        iid = ids[0]
        mid = self.full_data.get(iid, {}).get("MEN_ID")
        if mid is None:
            return messagebox.showerror("Editar", "No se encontró MEN_ID en el registro seleccionado.")

        d_db = self._fetch_record_from_db(mid)
        if not d_db:
            return messagebox.showerror("Editar", "No se pudo cargar el registro desde la BD.")
        self._open_edit_window(d_db)

    def _fetch_record_from_db(self, men_id):
        conn = self.get_db_connection()
        if not conn:
            return None
        try:
            cur = conn.cursor()
            cur.execute(f"SELECT {', '.join(COL_FULL)} FROM {TABLA_MENSUALES} WHERE MEN_ID=?", (men_id,))
            row = cur.fetchone()
            cur.close()
            if not row:
                return None
            return dict(zip(COL_FULL, row))
        except Exception as e:
            messagebox.showerror("DB", f"Error cargando registro:\n{e}")
            return None

    def _open_edit_window(self, d):
        win = ctk.CTkToplevel(self)
        win.title("✏️ Editar Mensual - Todos los Campos")
        win.grab_set()

        try:
            win.state("zoomed")
        except:
            try:
                win.attributes("-zoomed", True)
            except:
                win.geometry("1100x700")

        root = ctk.CTkFrame(win, fg_color="#F1F5F9", corner_radius=0)
        root.pack(fill="both", expand=True)

        header = ctk.CTkFrame(root, fg_color="white", corner_radius=0, height=70)
        header.pack(fill="x")
        header.pack_propagate(False)

        ctk.CTkLabel(
            header,
            text=f"✏️ Editar Registro Mensual  |  MEN_ID actual: {d.get('MEN_ID')}",
            font=("Segoe UI", 18, "bold"),
            text_color="#0F172A",
        ).pack(side="left", padx=18)

        btns = ctk.CTkFrame(header, fg_color="transparent")
        btns.pack(side="right", padx=14)

        card = ctk.CTkFrame(root, fg_color="white", corner_radius=14)
        card.pack(fill="both", expand=True, padx=18, pady=18)

        form = ctk.CTkScrollableFrame(card, fg_color="transparent")
        form.pack(fill="both", expand=True, padx=10, pady=10)
        form.grid_columnconfigure(0, weight=1)
        form.grid_columnconfigure(1, weight=1)

        self._edit_widgets = {}
        self._edit_vars = {}

        sections = [
            ("Datos principales", [
                "MEN_ID", "MEN_NOMBRE", "MEN_DOCUMENTO", "MEN_EMAIL",
                "MEN_DIRECCION", "MEN_TELEFONO", "MEN_PLACA", "MEN_PLACA2",
                "MEN_VIP", "MEN_VALOR", "MEN_PICOPLACA"
            ]),
            ("Vigencias y control", [
                "MEN_DESDE", "MEN_HASTA", "MEN_FECHA_LOCATARIO", "MEN_ACTUALIZADO",
                "MEN_HORARIO", "MEN_HORAS", "MEN_LOCATARIO", "MEN_LOTE",
                "MEN_CLASE", "MEN_BLOQUEADO", "MEN_MULTIPLE",
                "MEN_ANTIPASSBACK", "MEN_POSTPAGO"
            ]),
            ("Facturación / Facility", [
                "MEN_FAC_PREFIJO", "MEN_FAC_NUMERO", "MEN_FACILITY_CODE", "MEN_FACILITY_CODE2", "MEN_ID2"
            ]),
            ("Renovación", ["MEN_RENOVAR_0", "MEN_RENOVAR0"]),
        ]
        in_sections = set(sum([s[1] for s in sections], []))
        restantes = [c for c in COL_FULL if c not in in_sections]
        if restantes:
            sections.append(("Otros", restantes))

        row = 0
        for title, cols in sections:
            row = self._edit_section_header(form, title, row)
            row = self._edit_build_fields(form, d, cols, row)

        def guardar():
            conn = self.get_db_connection()
            if not conn:
                return

            old_mid = d.get("MEN_ID")
            new_mid = self._edit_get_value("MEN_ID")
            if new_mid is None:
                return messagebox.showerror("MEN_ID", "MEN_ID debe ser numérico y no puede ir vacío.")

            new_data = {}
            for col in COL_FULL:
                if col == "MEN_ID":
                    continue
                val = self._edit_get_value(col)
                if val is None and col in REQUIRED_DEFAULTS:
                    val = REQUIRED_DEFAULTS[col]
                new_data[col] = val

            # ✅ FORZAR PICO PLACA SIEMPRE
            new_data["MEN_PICOPLACA"] = "N/A"

            placa = new_data.get("MEN_PLACA") or REQUIRED_DEFAULTS["MEN_PLACA"]

            f_desde = new_data.get("MEN_DESDE")
            f_hasta = new_data.get("MEN_HASTA")
            if f_desde and f_hasta and f_hasta < f_desde:
                return messagebox.showerror("Fechas", "MEN_HASTA no puede ser menor que MEN_DESDE.")

            try:
                cur = conn.cursor()

                cur.execute(f"SELECT COUNT(*) FROM {TABLA_MENSUALES} WHERE MEN_ID=?", (new_mid,))
                exists_id = cur.fetchone()[0]
                if exists_id > 0 and new_mid != old_mid:
                    cur.close()
                    return messagebox.showerror("MEN_ID", f"El MEN_ID {new_mid} ya existe. No se puede duplicar.")

                cur.execute(
                    f"SELECT COUNT(*) FROM {TABLA_MENSUALES} WHERE MEN_PLACA=? AND MEN_ID<>?",
                    (placa, old_mid),
                )
                if cur.fetchone()[0] > 0:
                    cur.close()
                    return messagebox.showerror("Duplicado", f"La placa {placa} ya existe en otro registro.")

                set_cols = []
                vals = []

                set_cols.append("MEN_ID=?")
                vals.append(new_mid)

                for col in COL_FULL:
                    if col == "MEN_ID":
                        continue
                    set_cols.append(f"{col}=?")
                    vals.append(new_data.get(col))

                vals.append(old_mid)

                cur.execute(
                    f"UPDATE {TABLA_MENSUALES} SET {', '.join(set_cols)} WHERE MEN_ID=?",
                    vals,
                )

                conn.commit()
                cur.close()

                messagebox.showinfo("OK", "Registro actualizado (MEN_ID editable) y PICO PLACA fijo N/A.")
                win.destroy()
                self._cargar_async()

            except Exception as e:
                messagebox.showerror("Error", str(e))

        ctk.CTkButton(btns, text="💾 Guardar", fg_color="#22C55E", width=120, command=guardar).pack(side="right", padx=6)
        ctk.CTkButton(btns, text="Cancelar", fg_color="#64748B", width=120, command=win.destroy).pack(side="right", padx=6)

    def _edit_section_header(self, parent, title, row):
        sec = ctk.CTkFrame(parent, fg_color="#EEF2FF", corner_radius=10)
        sec.grid(row=row, column=0, columnspan=2, sticky="ew", padx=6, pady=(10, 6))
        ctk.CTkLabel(sec, text=title, font=("Segoe UI", 13, "bold"), text_color="#1E40AF").pack(anchor="w", padx=12, pady=8)
        return row + 1

    def _edit_build_fields(self, parent, d, cols, row):
        col_index = 0
        for field in cols:
            cell = ctk.CTkFrame(parent, fg_color="#F8FAFC", corner_radius=12, border_width=1, border_color="#E2E8F0")
            cell.grid(row=row, column=col_index, sticky="ew", padx=6, pady=6)
            cell.grid_columnconfigure(0, weight=1)

            nice = field.replace("MEN_", "").replace("_", " ")
            ctk.CTkLabel(cell, text=nice, font=("Segoe UI", 10, "bold"), text_color="#334155")\
                .grid(row=0, column=0, sticky="w", padx=10, pady=(8, 2))

            w = self._edit_make_widget(cell, field, d.get(field))
            w.grid(row=1, column=0, sticky="ew", padx=10, pady=(0, 10))

            self._edit_widgets[field] = w

            if col_index == 0:
                col_index = 1
            else:
                col_index = 0
                row += 1

        if col_index == 1:
            row += 1
        return row

    def _edit_make_widget(self, parent, field, value):
        # MEN_ID: EDITABLE
        if field == "MEN_ID":
            var = ctk.StringVar(value=_fmt(value))
            self._edit_vars[field] = var
            return ctk.CTkEntry(parent, textvariable=var)

        # ✅ PICO PLACA FIJO N/A (bloqueado)
        if field == "MEN_PICOPLACA":
            var = ctk.StringVar(value="N/A")
            self._edit_vars[field] = var
            e = ctk.CTkEntry(parent, textvariable=var)
            e.configure(state="disabled")
            return e

        # Fechas
        if field in DATE_COLS:
            de = DateEntry(parent, width=12, date_pattern="yyyy-mm-dd")
            try:
                if value:
                    de.set_date(value)
            except:
                pass
            return de

        # VIP
        if field == "MEN_VIP":
            var = ctk.StringVar(value="S" if str(value or "").strip().upper() == "S" else "N")
            self._edit_vars[field] = var
            return ctk.CTkComboBox(parent, values=["S", "N"], variable=var)

        # S/N comunes (SIN MEN_PICOPLACA)
        yesno_like = {
            "MEN_BLOQUEADO", "MEN_MULTIPLE", "MEN_ANTIPASSBACK",
            "MEN_POSTPAGO", "MEN_RENOVAR_0", "MEN_RENOVAR0"
        }
        if field in yesno_like:
            v0 = _fmt(value)
            var = ctk.StringVar(value=v0 if v0 else "N")
            self._edit_vars[field] = var
            return ctk.CTkComboBox(parent, values=["S", "N", "SI", "NO", "1", "0"], variable=var)

        var = ctk.StringVar(value=_fmt(value))
        self._edit_vars[field] = var
        return ctk.CTkEntry(parent, textvariable=var)

    def _edit_get_value(self, field):
        w = self._edit_widgets.get(field)
        if not w:
            return None

        if field in DATE_COLS:
            try:
                return w.get_date()
            except:
                return None

        try:
            raw = w.get()
        except:
            raw = None

        if field in INT_COLS:
            return to_int(raw)
        if field in NUM_COLS:
            v = to_float(raw)
            return 0 if v is None else v
        return to_str(raw)

    # ---------------- FECHA MASIVA ----------------
    def _ask_date_window(self, f_desde_act=None, f_hasta_act=None):
        win = ctk.CTkToplevel(self)
        win.title("Selector de Fechas")
        win.geometry("400x420")
        win.grab_set()

        main_frame = ctk.CTkFrame(win, fg_color="transparent")
        main_frame.pack(expand=True, fill="both", padx=20, pady=10)

        ctk.CTkLabel(main_frame, text="📅 Actualizar Vigencias", font=("Segoe UI", 16, "bold")).pack(pady=10)

        f_d = ctk.CTkFrame(main_frame, fg_color="#F1F5F9", corner_radius=8)
        f_d.pack(fill="x", pady=5, padx=5)
        ctk.CTkLabel(f_d, text=f"Fecha Inicio (Actual: {f_desde_act or 'N/A'})", font=("Segoe UI", 11, "bold")).pack(pady=5)
        cal_desde = DateEntry(f_d, width=12, background="darkblue", foreground="white", borderwidth=2, date_pattern="yyyy-mm-dd")
        cal_desde.pack(pady=5)

        f_h = ctk.CTkFrame(main_frame, fg_color="#F1F5F9", corner_radius=8)
        f_h.pack(fill="x", pady=5, padx=5)
        ctk.CTkLabel(f_h, text=f"Fecha Fin (Actual: {f_hasta_act or 'N/A'})", font=("Segoe UI", 11, "bold")).pack(pady=5)
        cal_hasta = DateEntry(f_h, width=12, background="darkblue", foreground="white", borderwidth=2, date_pattern="yyyy-mm-dd")
        cal_hasta.pack(pady=5)

        res = {"desde": None, "hasta": None, "ok": False}

        def confirm():
            res["desde"], res["hasta"], res["ok"] = cal_desde.get_date(), cal_hasta.get_date(), True
            win.destroy()

        ctk.CTkButton(main_frame, text="Aplicar Cambios", fg_color="#8B5CF6", command=confirm).pack(pady=20)
        win.wait_window()
        return (res["desde"], res["hasta"]) if res["ok"] else (None, None)

    def _update_dates_massive(self):
        conn = self.get_db_connection()
        if not conn:
            return

        f_d, f_h = None, None
        seleccionados_ids = [iid for iid, s in self.seleccionados.items() if s]
        if seleccionados_ids:
            primer_reg = self.full_data[seleccionados_ids[0]]
            f_d, f_h = _fmt(primer_reg.get("MEN_DESDE")), _fmt(primer_reg.get("MEN_HASTA"))

        new_d, new_h = self._ask_date_window(f_d, f_h)
        if not new_d:
            return

        try:
            cur = conn.cursor()
            if self.select_all_mode:
                where, p_where, _ = self._build_where_from_filters()
                cur.execute(
                    f"UPDATE {TABLA_MENSUALES} SET MEN_DESDE=?, MEN_HASTA=? {where}",
                    [new_d, new_h] + p_where
                )
            else:
                if not seleccionados_ids:
                    return messagebox.showwarning("Aviso", "No hay filas marcadas.")
                for iid in seleccionados_ids:
                    cur.execute(
                        f"UPDATE {TABLA_MENSUALES} SET MEN_DESDE=?, MEN_HASTA=? WHERE MEN_ID=?",
                        (new_d, new_h, self.full_data[iid]["MEN_ID"])
                    )
            conn.commit()
            cur.close()
            messagebox.showinfo("Éxito", "Fechas actualizadas.")
            self._cargar_async()
        except Exception as e:
            messagebox.showerror("Error", str(e))

    # ---------------- IMPORTACIÓN EXCEL (PICO PLACA FIJO) ----------------
    def _open_import_console(self, total, name):
        win = ctk.CTkToplevel(self)
        win.title("Consola de Importación")
        win.geometry("800x500")
        win.grab_set()

        ctk.CTkLabel(win, text=f"📥 Importando: {name}", font=("Segoe UI", 14, "bold")).pack(pady=10)
        self.pb = ctk.CTkProgressBar(win, width=700)
        self.pb.pack(pady=5)
        self.pb.set(0)
        self.pb_status = ctk.CTkLabel(win, text="Procesando: 0 / 0")
        self.pb_status.pack()

        self.console = ctk.CTkTextbox(win, width=750, height=300)
        self.console.pack(pady=10)

        self.import_win = win

    def _console_log(self, msg):
        if self.console:
            self.console.insert("end", msg + "\n")
            self.console.see("end")

    def _save_import_errors(self, errores, original_path):
        if not errores:
            return None
        _ensure_dir(ERROR_DIR)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        err_path = os.path.join(ERROR_DIR, f"Errores_{ts}.xlsx")
        pd.DataFrame(errores, columns=["FILA", "MEN_ID", "MEN_PLACA", "ERROR"]).to_excel(err_path, index=False)
        return err_path

    def _import_excel_massive(self):
        path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if not path:
            return

        conn = self.get_db_connection()
        if not conn:
            return

        try:
            df = pd.read_excel(path)
            df.columns = [str(c).strip().upper() for c in df.columns]
        except Exception as e:
            return messagebox.showerror("Error", f"Excel inválido: {e}")

        self._open_import_console(len(df), os.path.basename(path))

        def worker():
            cur = conn.cursor()
            ok, skip, errs = 0, 0, []
            total = len(df)

            for idx, row in df.iterrows():
                fila = idx + 2
                mid = to_int(row.get("MEN_ID"))
                placa = to_str(row.get("MEN_PLACA")) or REQUIRED_DEFAULTS["MEN_PLACA"]

                try:
                    cur.execute(f"SELECT COUNT(*) FROM {TABLA_MENSUALES} WHERE MEN_PLACA=?", (placa,))
                    if cur.fetchone()[0] > 0:
                        skip += 1
                        self.after(0, lambda f=fila, p=placa: self._console_log(f"⚠️ [SKIP] Fila {f}: Placa {p} ya existe."))
                    else:
                        cols, vals = [], []
                        for c in COL_FULL:
                            # ✅ forzar PICO PLACA fijo N/A en importación
                            if c == "MEN_PICOPLACA":
                                v = "N/A"
                            else:
                                v = coerce_value(c, row.get(c))

                            if v is None and c in REQUIRED_DEFAULTS:
                                v = REQUIRED_DEFAULTS[c]

                            if v is not None:
                                cols.append(c)
                                vals.append(v)

                        cur.execute(
                            f"INSERT INTO {TABLA_MENSUALES} ({','.join(cols)}) VALUES ({','.join(['?'] * len(vals))})",
                            vals
                        )
                        ok += 1
                        self.after(0, lambda f=fila, p=placa: self._console_log(f"✅ [OK] Fila {f}: Placa {p} insertada."))
                except Exception as e:
                    errs.append((fila, mid, placa, str(e)))
                    self.after(0, lambda f=fila, p=placa, et=str(e): self._console_log(f"❌ [ERR] Fila {f}: {p} -> {et}"))

                def _upd(i=idx + 1, t=total):
                    if self.pb:
                        self.pb.set(i / t if t else 0)
                    if self.pb_status:
                        self.pb_status.configure(text=f"Procesando: {i} / {t}")
                self.after(0, _upd)

            conn.commit()
            cur.close()
            err_file = self._save_import_errors(errs, path)

            def _fin():
                msg = f"OK: {ok}\nSaltados: {skip}\nErrores: {len(errs)}"
                if err_file:
                    msg += f"\nErrores en: {err_file}"
                messagebox.showinfo("Fin", msg)
                self._cargar_async()

            self.after(0, _fin)

        threading.Thread(target=worker, daemon=True).start()

    # ---------------- ELIMINAR / EXPORTAR ----------------
    def _delete_massive(self):
        conn = self.get_db_connection()
        if not conn:
            return

        where, params, tipo_f = self._build_where_from_filters()
        try:
            cur = conn.cursor()

            if self.select_all_mode:
                cur.execute(f"SELECT COUNT(*) FROM {TABLA_MENSUALES} {where}", params)
                total = cur.fetchone()[0]
                if not messagebox.askyesno("Confirmar", f"¿Eliminar {total} registros del filtro {tipo_f}?"):
                    cur.close()
                    return
                cur.execute(f"DELETE FROM {TABLA_MENSUALES} {where}", params)
            else:
                ids = [self.full_data[iid]["MEN_ID"] for iid, s in self.seleccionados.items() if s]
                if not ids:
                    cur.close()
                    return messagebox.showwarning("Aviso", "Nada marcado.")
                if not messagebox.askyesno("Confirmar", f"¿Eliminar {len(ids)} marcados?"):
                    cur.close()
                    return
                for mid in ids:
                    cur.execute(f"DELETE FROM {TABLA_MENSUALES} WHERE MEN_ID=?", (mid,))

            conn.commit()
            cur.close()
            messagebox.showinfo("Éxito", "Eliminado.")
            self._cargar_async()

        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _export_excel(self):
        if not self.full_data:
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx")
        if path:
            pd.DataFrame(list(self.full_data.values()))[COL_FULL].to_excel(path, index=False)

# =================================================================
# FIN DEL MODULO
# =================================================================
