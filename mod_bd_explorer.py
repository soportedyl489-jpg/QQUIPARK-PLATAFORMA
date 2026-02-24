# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: mod_bd_explorer.py
# DESCRIPCIÓN:
# Explorador BD Firebird:
# - Lista Tablas y Procedimientos (SP)
# - Ver registros de una tabla
# - Ver columnas / tipos / estructura (tabla o SP)
# - Descargar TODO (DDL básico de tablas + SP) a .sql
# - Exportar registros de tabla seleccionada (Excel/CSV)
# - Exportar TODAS las tablas a CSV (carpeta)
# Embebible en dashboard_app.py vía app._open_module_in_dashboard("mod_bd_explorer")
# --------------------------------------------------------------

import os
import threading
import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

from db_config import conectar_firebird


def build(parent, app):
    return BDExplorerFrame(parent=parent, app=app)


# ---- Helpers de tipos Firebird (códigos RDB$FIELD_TYPE) ----
_FB_TYPE_MAP = {
    7: "SMALLINT",
    8: "INTEGER",
    10: "FLOAT",
    12: "DATE",
    13: "TIME",
    14: "CHAR",
    16: "BIGINT/NUMERIC/DECIMAL",
    27: "DOUBLE PRECISION",
    35: "TIMESTAMP",
    37: "VARCHAR",
    261: "BLOB",
}


def _trim(s):
    return (s or "").strip()


def _safe_ident(name: str) -> str:
    # No forzamos comillas aquí: se devuelve tal cual (pero puedes ajustar)
    return name.strip()


class BDExplorerFrame(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self.app = app

        # Colores del dashboard si existen
        self.CARD_BG = getattr(app, "CARD_BG", "#FFFFFF")
        self.BORDER = getattr(app, "BORDER", "#E6EAF2")
        self.TXT = getattr(app, "TXT", "#0F172A")
        self.MUTED = getattr(app, "MUTED", "#64748B")
        self.PRIMARY = getattr(app, "PRIMARY", "#2563EB")
        self.PRIMARY_HOV = getattr(app, "PRIMARY_HOV", "#1D4ED8")
        self.SUCCESS = getattr(app, "SUCCESS", "#16A34A")
        self.DANGER = getattr(app, "DANGER", "#DC2626")
        self.DANGER_HOV = getattr(app, "DANGER_HOV", "#B91C1C")

        self._loading = False
        self._items = []  # (tipo, nombre)

        self._build_ui()
        self._load_catalog_async()

    # ---------------- UI ----------------
    def _build_ui(self):
        card = ctk.CTkFrame(self, fg_color=self.CARD_BG, corner_radius=14, border_width=1, border_color=self.BORDER)
        card.pack(fill="both", expand=True, padx=14, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(3, weight=1)

        ctk.CTkLabel(card, text="Explorador de Base de Datos", text_color=self.TXT,
                     font=("Segoe UI", 16, "bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 0))

        ctk.CTkLabel(card, text="Tablas y Procedimientos (SP) • Selecciona un item y usa los botones",
                     text_color=self.MUTED, font=("Segoe UI", 11)).grid(row=1, column=0, sticky="w", padx=14, pady=(4, 12))

        top = ctk.CTkFrame(card, fg_color="transparent")
        top.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 10))
        top.grid_columnconfigure(2, weight=1)

        self.search_var = ctk.StringVar(value="")
        ctk.CTkLabel(top, text="Buscar", text_color=self.TXT, font=("Segoe UI", 11)).grid(row=0, column=0, sticky="w")
        ent = ctk.CTkEntry(top, textvariable=self.search_var, width=260, placeholder_text="Nombre tabla o SP…")
        ent.grid(row=1, column=0, sticky="w", pady=(4, 0))
        ent.bind("<KeyRelease>", lambda e: self._apply_filter())

        btns = ctk.CTkFrame(top, fg_color="transparent")
        btns.grid(row=1, column=2, sticky="e")

        ctk.CTkButton(btns, text="Refrescar catálogo", fg_color=self.PRIMARY, hover_color=self.PRIMARY_HOV,
                      command=self._load_catalog_async, width=160).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Ver registros", fg_color=self.SUCCESS, hover_color="#15803D",
                      command=self._view_records_clicked, width=140).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Ver columnas / estructura", fg_color="#334155", hover_color="#475569",
                      command=self._view_structure_clicked, width=200).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Exportar registros (tabla)", fg_color="#7C3AED", hover_color="#6D28D9",
                      command=self._export_selected_table_records, width=210).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Descargar TODO (DDL Tablas+SP)", fg_color=self.PRIMARY, hover_color=self.PRIMARY_HOV,
                      command=self._download_all_ddl, width=240).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Exportar TODAS tablas (CSV)", fg_color=self.DANGER, hover_color=self.DANGER_HOV,
                      command=self._export_all_tables_csv, width=210).pack(side="left", padx=6)

        # Tabla del catálogo
        wrap = ctk.CTkFrame(card, fg_color="transparent")
        wrap.grid(row=3, column=0, sticky="nsew", padx=14, pady=(0, 14))
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(0, weight=1)

        cols = ("TIPO", "NOMBRE")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings")
        self.tree.heading("TIPO", text="TIPO")
        self.tree.heading("NOMBRE", text="NOMBRE")
        self.tree.column("TIPO", width=90, anchor="center")
        self.tree.column("NOMBRE", width=520, anchor="w")

        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        try:
            self.app._bind_tree_autofit(self.tree)
        except Exception:
            pass

        self.lbl_info = ctk.CTkLabel(card, text="—", text_color=self.MUTED, font=("Segoe UI", 10))
        self.lbl_info.grid(row=4, column=0, sticky="w", padx=14, pady=(0, 12))

    def _set_info(self, txt):
        try:
            self.lbl_info.configure(text=txt)
        except Exception:
            pass

    def _get_selected(self):
        sel = self.tree.selection()
        if not sel:
            return None
        vals = self.tree.item(sel[0], "values")
        if not vals or len(vals) < 2:
            return None
        return (vals[0], vals[1])

    # ---------------- Catálogo ----------------
    def _load_catalog_async(self):
        if self._loading:
            return
        self._loading = True
        self._set_info("Cargando catálogo…")

        def worker():
            err = None
            items = []
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # Tablas usuario: relaciones no sistema, no vistas
                cur.execute("""
                    SELECT TRIM(r.RDB$RELATION_NAME)
                    FROM RDB$RELATIONS r
                    WHERE COALESCE(r.RDB$SYSTEM_FLAG, 0) = 0
                      AND r.RDB$VIEW_BLR IS NULL
                    ORDER BY 1
                """)
                for (name,) in cur.fetchall() or []:
                    if name:
                        items.append(("TABLA", name))

                # Procedimientos (SP)
                cur.execute("""
                    SELECT TRIM(p.RDB$PROCEDURE_NAME)
                    FROM RDB$PROCEDURES p
                    WHERE COALESCE(p.RDB$SYSTEM_FLAG, 0) = 0
                    ORDER BY 1
                """)
                for (name,) in cur.fetchall() or []:
                    if name:
                        items.append(("SP", name))

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                self._loading = False
                if err:
                    messagebox.showerror("BD Explorer", f"{err.__class__.__name__}: {err}")
                    self._set_info("Error cargando catálogo.")
                    return
                self._items = items
                self._apply_filter()
                self._set_info(f"Items: {len(self._items)} (Tablas + SP)")

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _apply_filter(self):
        q = (self.search_var.get() or "").strip().lower()
        for it in self.tree.get_children():
            self.tree.delete(it)

        rows = self._items if not q else [x for x in self._items if q in x[1].lower() or q in x[0].lower()]
        for t, n in rows:
            self.tree.insert("", "end", values=(t, n))

        self._set_info(f"Mostrando: {len(rows)} (de {len(self._items)})")

    # ---------------- Ver registros ----------------
    def _view_records_clicked(self):
        sel = self._get_selected()
        if not sel:
            messagebox.showinfo("Ver registros", "Selecciona una TABLA.")
            return
        tipo, nombre = sel
        if tipo != "TABLA":
            messagebox.showinfo("Ver registros", "Los registros solo aplican a TABLAS (no SP).")
            return
        self._open_records_window(nombre)

    def _open_records_window(self, table_name: str):
        win = ctk.CTkToplevel(self)
        win.title(f"Registros • {table_name}")
        win.geometry("1100x650")
        win.grab_set()

        card = ctk.CTkFrame(win, fg_color=self.CARD_BG, corner_radius=14, border_width=1, border_color=self.BORDER)
        card.pack(fill="both", expand=True, padx=14, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(card, text=f"Registros: {table_name}", text_color=self.TXT,
                     font=("Segoe UI", 14, "bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 6))

        bar = ctk.CTkFrame(card, fg_color="transparent")
        bar.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 10))
        bar.grid_columnconfigure(1, weight=1)

        limit_var = ctk.StringVar(value="500")
        ctk.CTkLabel(bar, text="Límite", text_color=self.TXT, font=("Segoe UI", 11)).grid(row=0, column=0, sticky="w")
        ent_lim = ctk.CTkEntry(bar, textvariable=limit_var, width=100)
        ent_lim.grid(row=1, column=0, sticky="w", pady=(4, 0))

        info_lbl = ctk.CTkLabel(bar, text="—", text_color=self.MUTED, font=("Segoe UI", 10))
        info_lbl.grid(row=1, column=1, sticky="w", padx=(14, 0))

        table_wrap = ctk.CTkFrame(card, fg_color="transparent")
        table_wrap.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 14))
        table_wrap.grid_columnconfigure(0, weight=1)
        table_wrap.grid_rowconfigure(0, weight=1)

        tree = ttk.Treeview(table_wrap, columns=(), show="headings")
        vsb = ttk.Scrollbar(table_wrap, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(table_wrap, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        try:
            self.app._bind_tree_autofit(tree)
        except Exception:
            pass

        def load_async():
            try:
                lim = int((limit_var.get() or "500").strip())
            except Exception:
                lim = 500
                limit_var.set("500")

            info_lbl.configure(text="Cargando…")

            def worker():
                err = None
                cols = []
                rows = []
                try:
                    conn = conectar_firebird(self.app.current_sede)
                    if not conn:
                        raise RuntimeError("No se pudo conectar a la base de datos.")
                    cur = conn.cursor()

                    # FIRST N (Firebird)
                    sql = f'SELECT FIRST {lim} * FROM "{table_name}"'
                    cur.execute(sql)
                    rows = cur.fetchall() or []
                    cols = [d[0] for d in (cur.description or [])]

                    cur.close()
                    conn.close()
                except Exception as e:
                    err = e

                def done():
                    if err:
                        messagebox.showerror("Registros", f"{err.__class__.__name__}: {err}")
                        info_lbl.configure(text="Error.")
                        return
                    # Reconfigurar columnas
                    tree["columns"] = cols
                    for c in cols:
                        tree.heading(c, text=c)
                        tree.column(c, width=140, anchor="w")
                    # Cargar
                    for it in tree.get_children():
                        tree.delete(it)
                    for r in rows:
                        vals = []
                        for v in r:
                            vals.append("" if v is None else str(v))
                        tree.insert("", "end", values=vals)

                    info_lbl.configure(text=f"Mostrando {len(rows)} registros • Columnas: {len(cols)}")

                try:
                    win.after(1, done)
                except Exception:
                    pass

            threading.Thread(target=worker, daemon=True).start()

        btns = ctk.CTkFrame(bar, fg_color="transparent")
        btns.grid(row=1, column=2, sticky="e")
        ctk.CTkButton(btns, text="Cargar", fg_color=self.PRIMARY, hover_color=self.PRIMARY_HOV,
                      command=load_async, width=120).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Exportar (Excel/CSV)", fg_color="#7C3AED", hover_color="#6D28D9",
                      command=lambda: self._export_treeview(tree, default_name=f"{table_name}.xlsx"), width=170).pack(side="left", padx=6)

        ctk.CTkButton(btns, text="Cerrar", fg_color="#334155", hover_color="#475569",
                      command=win.destroy, width=110).pack(side="left", padx=6)

        load_async()

    # ---------------- Estructura (tabla o SP) ----------------
    def _view_structure_clicked(self):
        sel = self._get_selected()
        if not sel:
            messagebox.showinfo("Estructura", "Selecciona una TABLA o SP.")
            return
        tipo, nombre = sel
        if tipo == "TABLA":
            self._open_table_structure(nombre)
        else:
            self._open_sp_structure(nombre)

    def _open_table_structure(self, table_name: str):
        win = ctk.CTkToplevel(self)
        win.title(f"Estructura • {table_name}")
        win.geometry("980x600")
        win.grab_set()

        card = ctk.CTkFrame(win, fg_color=self.CARD_BG, corner_radius=14, border_width=1, border_color=self.BORDER)
        card.pack(fill="both", expand=True, padx=14, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(card, text=f"Estructura de tabla: {table_name}", text_color=self.TXT,
                     font=("Segoe UI", 14, "bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 6))

        info = ctk.CTkLabel(card, text="Cargando…", text_color=self.MUTED, font=("Segoe UI", 10))
        info.grid(row=1, column=0, sticky="w", padx=14, pady=(0, 10))

        wrap = ctk.CTkFrame(card, fg_color="transparent")
        wrap.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 14))
        wrap.grid_columnconfigure(0, weight=1)
        wrap.grid_rowconfigure(0, weight=1)

        cols = ("COLUMNA", "TIPO", "LARGO", "ESCALA", "PRECISION", "NULLABLE", "DEFAULT")
        tree = ttk.Treeview(wrap, columns=cols, show="headings")
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=140, anchor="w")
        tree.column("NULLABLE", width=90, anchor="center")
        tree.column("LARGO", width=80, anchor="e")
        tree.column("ESCALA", width=80, anchor="e")
        tree.column("PRECISION", width=90, anchor="e")

        vsb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        try:
            self.app._bind_tree_autofit(tree)
        except Exception:
            pass

        def worker():
            err = None
            rows = []
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # Columnas: relation_fields + fields
                cur.execute("""
                    SELECT
                        TRIM(rf.RDB$FIELD_NAME) AS COL,
                        f.RDB$FIELD_TYPE,
                        f.RDB$FIELD_LENGTH,
                        f.RDB$FIELD_SCALE,
                        f.RDB$FIELD_PRECISION,
                        COALESCE(rf.RDB$NULL_FLAG, 0) AS NULL_FLAG,
                        TRIM(rf.RDB$DEFAULT_SOURCE) AS DEF_SRC
                    FROM RDB$RELATION_FIELDS rf
                    JOIN RDB$FIELDS f ON f.RDB$FIELD_NAME = rf.RDB$FIELD_SOURCE
                    WHERE rf.RDB$RELATION_NAME = ?
                    ORDER BY rf.RDB$FIELD_POSITION
                """, [table_name])

                for col, ftype, flen, fscale, fprec, null_flag, defsrc in cur.fetchall() or []:
                    tname = _FB_TYPE_MAP.get(int(ftype), str(ftype))
                    nullable = "NO" if int(null_flag or 0) == 1 else "SI"
                    rows.append((
                        _trim(col),
                        tname,
                        "" if flen is None else str(flen),
                        "" if fscale is None else str(fscale),
                        "" if fprec is None else str(fprec),
                        nullable,
                        _trim(defsrc),
                    ))

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("Estructura", f"{err.__class__.__name__}: {err}")
                    info.configure(text="Error.")
                    return
                for it in tree.get_children():
                    tree.delete(it)
                for r in rows:
                    tree.insert("", "end", values=r)
                info.configure(text=f"Columnas: {len(rows)}")

            try:
                win.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _open_sp_structure(self, sp_name: str):
        win = ctk.CTkToplevel(self)
        win.title(f"SP • {sp_name}")
        win.geometry("980x650")
        win.grab_set()

        card = ctk.CTkFrame(win, fg_color=self.CARD_BG, corner_radius=14, border_width=1, border_color=self.BORDER)
        card.pack(fill="both", expand=True, padx=14, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(3, weight=1)

        ctk.CTkLabel(card, text=f"Procedimiento: {sp_name}", text_color=self.TXT,
                     font=("Segoe UI", 14, "bold")).grid(row=0, column=0, sticky="w", padx=14, pady=(14, 6))

        info = ctk.CTkLabel(card, text="Cargando…", text_color=self.MUTED, font=("Segoe UI", 10))
        info.grid(row=1, column=0, sticky="w", padx=14, pady=(0, 10))

        params_wrap = ctk.CTkFrame(card, fg_color="transparent")
        params_wrap.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 10))
        params_wrap.grid_columnconfigure(0, weight=1)
        params_wrap.grid_rowconfigure(0, weight=1)

        cols = ("DIR", "PARAM", "TIPO", "LARGO", "ESCALA", "PRECISION")
        tree = ttk.Treeview(params_wrap, columns=cols, show="headings", height=8)
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=140, anchor="w")
        tree.column("DIR", width=70, anchor="center")

        vsb = ttk.Scrollbar(params_wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        # Source
        src = ctk.CTkTextbox(card, height=260)
        src.grid(row=3, column=0, sticky="nsew", padx=14, pady=(0, 14))

        def worker():
            err = None
            params = []
            source = ""
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # Params
                cur.execute("""
                    SELECT
                        COALESCE(pp.RDB$PARAMETER_TYPE, 0) AS PTYPE,
                        TRIM(pp.RDB$PARAMETER_NAME) AS PNAME,
                        f.RDB$FIELD_TYPE,
                        f.RDB$FIELD_LENGTH,
                        f.RDB$FIELD_SCALE,
                        f.RDB$FIELD_PRECISION
                    FROM RDB$PROCEDURE_PARAMETERS pp
                    JOIN RDB$FIELDS f ON f.RDB$FIELD_NAME = pp.RDB$FIELD_SOURCE
                    WHERE pp.RDB$PROCEDURE_NAME = ?
                    ORDER BY pp.RDB$PARAMETER_TYPE, pp.RDB$PARAMETER_NUMBER
                """, [sp_name])

                for ptype, pname, ftype, flen, fscale, fprec in cur.fetchall() or []:
                    direction = "IN" if int(ptype or 0) == 0 else "OUT"
                    tname = _FB_TYPE_MAP.get(int(ftype), str(ftype))
                    params.append((
                        direction,
                        _trim(pname),
                        tname,
                        "" if flen is None else str(flen),
                        "" if fscale is None else str(fscale),
                        "" if fprec is None else str(fprec),
                    ))

                # Source
                cur.execute("""
                    SELECT TRIM(RDB$PROCEDURE_SOURCE)
                    FROM RDB$PROCEDURES
                    WHERE RDB$PROCEDURE_NAME = ?
                """, [sp_name])
                row = cur.fetchone()
                source = "" if not row else (row[0] or "")

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("SP", f"{err.__class__.__name__}: {err}")
                    info.configure(text="Error.")
                    return
                for it in tree.get_children():
                    tree.delete(it)
                for r in params:
                    tree.insert("", "end", values=r)

                src.delete("1.0", "end")
                src.insert("1.0", source or "-- (Sin source disponible en RDB$PROCEDURES) --")
                info.configure(text=f"Parámetros: {len(params)}")

            try:
                win.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    # ---------------- Export / Download ----------------
    def _export_treeview(self, tree: ttk.Treeview, default_name="export.xlsx"):
        if not tree.get_children():
            messagebox.showinfo("Exportar", "No hay datos para exportar.")
            return

        # Si hay openpyxl => Excel, sino CSV
        if Workbook is not None:
            file = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
                title="Guardar como",
                initialfile=default_name,
            )
        else:
            file = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Guardar como",
                initialfile=os.path.splitext(default_name)[0] + ".csv",
            )

        if not file:
            return

        cols = list(tree["columns"])
        try:
            ext = os.path.splitext(file)[1].lower()
            if ext == ".xlsx" and Workbook is not None:
                wb = Workbook()
                ws = wb.active
                ws.title = "Datos"
                ws.append(cols)
                for iid in tree.get_children():
                    ws.append(list(tree.item(iid, "values")))
                wb.save(file)
            else:
                import csv
                with open(file, "w", newline="", encoding="utf-8") as f:
                    w = csv.writer(f, delimiter=";")
                    w.writerow(cols)
                    for iid in tree.get_children():
                        w.writerow(list(tree.item(iid, "values")))
            messagebox.showinfo("Exportar", f"Archivo guardado:\n{file}")
        except Exception as e:
            messagebox.showerror("Exportar", f"{e.__class__.__name__}: {e}")

    def _export_selected_table_records(self):
        sel = self._get_selected()
        if not sel:
            messagebox.showinfo("Exportar", "Selecciona una TABLA.")
            return
        tipo, nombre = sel
        if tipo != "TABLA":
            messagebox.showinfo("Exportar", "Solo se exportan registros de TABLAS.")
            return

        # Preguntar límite (opcional)
        lim = 0
        try:
            lim = int(ctk.CTkInputDialog(title="Exportar", text="Límite de registros (0 = todos):").get_input() or "0")
        except Exception:
            lim = 0

        def worker():
            err = None
            cols = []
            rows = []
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()
                if lim and lim > 0:
                    sql = f'SELECT FIRST {lim} * FROM "{nombre}"'
                else:
                    sql = f'SELECT * FROM "{nombre}"'
                cur.execute(sql)
                rows = cur.fetchall() or []
                cols = [d[0] for d in (cur.description or [])]
                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("Exportar", f"{err.__class__.__name__}: {err}")
                    return

                # Crear TreeView temporal y reutilizar export
                temp = ttk.Treeview(self, columns=cols, show="headings")
                for c in cols:
                    temp.heading(c, text=c)

                for r in rows:
                    temp.insert("", "end", values=[("" if v is None else str(v)) for v in r])

                self._export_treeview(temp, default_name=f"{nombre}.xlsx")

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _download_all_ddl(self):
        file = filedialog.asksaveasfilename(
            defaultextension=".sql",
            filetypes=[("SQL", "*.sql")],
            title="Guardar DDL (Tablas + SP)",
            initialfile="bd_ddl_tablas_sp.sql",
        )
        if not file:
            return

        self._set_info("Generando DDL…")

        def worker():
            err = None
            ddl = ""
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # Tablas
                cur.execute("""
                    SELECT TRIM(r.RDB$RELATION_NAME)
                    FROM RDB$RELATIONS r
                    WHERE COALESCE(r.RDB$SYSTEM_FLAG, 0) = 0
                      AND r.RDB$VIEW_BLR IS NULL
                    ORDER BY 1
                """)
                tables = [r[0] for r in (cur.fetchall() or []) if r and r[0]]

                ddl_parts = []
                ddl_parts.append("-- --------------------------------------------------")
                ddl_parts.append("-- DDL BASICO - TABLAS + PROCEDIMIENTOS (SP)")
                ddl_parts.append("-- Generado desde Explorador BD (Python)")
                ddl_parts.append("-- NOTA: No incluye indices/constraints/triggers complejos.")
                ddl_parts.append("-- --------------------------------------------------\n")

                for t in tables:
                    ddl_parts.append(self._gen_create_table(cur, t))
                    ddl_parts.append("\n")

                # SPs
                cur.execute("""
                    SELECT TRIM(p.RDB$PROCEDURE_NAME)
                    FROM RDB$PROCEDURES p
                    WHERE COALESCE(p.RDB$SYSTEM_FLAG, 0) = 0
                    ORDER BY 1
                """)
                sps = [r[0] for r in (cur.fetchall() or []) if r and r[0]]

                for sp in sps:
                    ddl_parts.append(self._gen_create_procedure(cur, sp))
                    ddl_parts.append("\n")

                ddl = "\n".join(ddl_parts)

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("DDL", f"{err.__class__.__name__}: {err}")
                    self._set_info("Error generando DDL.")
                    return
                try:
                    with open(file, "w", encoding="utf-8") as f:
                        f.write(ddl)
                    messagebox.showinfo("DDL", f"Archivo guardado:\n{file}")
                    self._set_info("DDL generado correctamente.")
                except Exception as e2:
                    messagebox.showerror("DDL", f"{e2.__class__.__name__}: {e2}")
                    self._set_info("Error guardando DDL.")

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _gen_create_table(self, cur, table_name: str) -> str:
        # Columnas principales
        cur.execute("""
            SELECT
                TRIM(rf.RDB$FIELD_NAME) AS COL,
                f.RDB$FIELD_TYPE,
                f.RDB$FIELD_LENGTH,
                f.RDB$FIELD_SCALE,
                f.RDB$FIELD_PRECISION,
                COALESCE(rf.RDB$NULL_FLAG, 0) AS NULL_FLAG,
                TRIM(rf.RDB$DEFAULT_SOURCE) AS DEF_SRC
            FROM RDB$RELATION_FIELDS rf
            JOIN RDB$FIELDS f ON f.RDB$FIELD_NAME = rf.RDB$FIELD_SOURCE
            WHERE rf.RDB$RELATION_NAME = ?
            ORDER BY rf.RDB$FIELD_POSITION
        """, [table_name])

        cols = []
        for col, ftype, flen, fscale, fprec, null_flag, defsrc in (cur.fetchall() or []):
            col = _trim(col)
            ftype = int(ftype or 0)
            flen = int(flen or 0)
            fscale = int(fscale or 0) if fscale is not None else None
            fprec = fprec if fprec is not None else None
            null_flag = int(null_flag or 0)

            sql_type = self._field_sql_type(ftype, flen, fscale, fprec)
            nullable = " NOT NULL" if null_flag == 1 else ""
            default = f" {_trim(defsrc)}" if _trim(defsrc) else ""

            cols.append(f'    "{col}" {sql_type}{default}{nullable}')

        ddl = [f'CREATE TABLE "{table_name}" (']
        ddl.append(",\n".join(cols) if cols else "    -- (sin columnas detectadas)")
        ddl.append(");")
        return "\n".join(ddl)

    def _field_sql_type(self, ftype: int, flen: int, fscale, fprec):
        # Interpretación básica
        if ftype == 37:  # VARCHAR
            return f"VARCHAR({flen})"
        if ftype == 14:  # CHAR
            return f"CHAR({flen})"
        if ftype == 12:
            return "DATE"
        if ftype == 13:
            return "TIME"
        if ftype == 35:
            return "TIMESTAMP"
        if ftype == 261:
            return "BLOB"
        if ftype == 7:
            return "SMALLINT"
        if ftype == 8:
            return "INTEGER"
        if ftype == 10:
            return "FLOAT"
        if ftype == 27:
            return "DOUBLE PRECISION"
        if ftype == 16:
            # Puede ser BIGINT o NUMERIC/DECIMAL según escala/precision
            if fprec is not None:
                # si hay precision, tratamos como NUMERIC(prec, scale_abs)
                sc = abs(int(fscale or 0))
                return f"NUMERIC({int(fprec)},{sc})" if sc else f"NUMERIC({int(fprec)})"
            return "BIGINT"
        return _FB_TYPE_MAP.get(ftype, str(ftype))

    def _gen_create_procedure(self, cur, sp_name: str) -> str:
        # Params
        cur.execute("""
            SELECT
                COALESCE(pp.RDB$PARAMETER_TYPE, 0) AS PTYPE,
                TRIM(pp.RDB$PARAMETER_NAME) AS PNAME,
                f.RDB$FIELD_TYPE,
                f.RDB$FIELD_LENGTH,
                f.RDB$FIELD_SCALE,
                f.RDB$FIELD_PRECISION
            FROM RDB$PROCEDURE_PARAMETERS pp
            JOIN RDB$FIELDS f ON f.RDB$FIELD_NAME = pp.RDB$FIELD_SOURCE
            WHERE pp.RDB$PROCEDURE_NAME = ?
            ORDER BY pp.RDB$PARAMETER_TYPE, pp.RDB$PARAMETER_NUMBER
        """, [sp_name])

        ins = []
        outs = []
        for ptype, pname, ftype, flen, fscale, fprec in (cur.fetchall() or []):
            pname = _trim(pname)
            ftype = int(ftype or 0)
            flen = int(flen or 0)
            fscale = int(fscale or 0) if fscale is not None else None
            fprec = fprec if fprec is not None else None
            sql_type = self._field_sql_type(ftype, flen, fscale, fprec)

            if int(ptype or 0) == 0:
                ins.append(f'    "{pname}" {sql_type}')
            else:
                outs.append(f'    "{pname}" {sql_type}')

        # Source
        cur.execute("""
            SELECT TRIM(RDB$PROCEDURE_SOURCE)
            FROM RDB$PROCEDURES
            WHERE RDB$PROCEDURE_NAME = ?
        """, [sp_name])
        row = cur.fetchone()
        source = "" if not row else (row[0] or "")

        ddl = []
        ddl.append(f"CREATE PROCEDURE \"{sp_name}\"")
        if ins:
            ddl.append("(\n" + ",\n".join(ins) + "\n)")
        if outs:
            ddl.append("RETURNS (\n" + ",\n".join(outs) + "\n)")
        ddl.append("AS")
        if source.strip():
            ddl.append(source.strip())
        else:
            ddl.append("BEGIN")
            ddl.append("  -- (Sin source disponible en RDB$PROCEDURES)")
            ddl.append("END")
        ddl.append(";")
        return "\n".join(ddl)

    def _export_all_tables_csv(self):
        folder = filedialog.askdirectory(title="Selecciona carpeta para exportar CSV (todas las tablas)")
        if not folder:
            return

        self._set_info("Exportando todas las tablas a CSV…")

        def worker():
            err = None
            done_count = 0
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                cur.execute("""
                    SELECT TRIM(r.RDB$RELATION_NAME)
                    FROM RDB$RELATIONS r
                    WHERE COALESCE(r.RDB$SYSTEM_FLAG, 0) = 0
                      AND r.RDB$VIEW_BLR IS NULL
                    ORDER BY 1
                """)
                tables = [r[0] for r in (cur.fetchall() or []) if r and r[0]]

                import csv
                for t in tables:
                    try:
                        cur.execute(f'SELECT * FROM "{t}"')
                        rows = cur.fetchall() or []
                        cols = [d[0] for d in (cur.description or [])]

                        path = os.path.join(folder, f"{t}.csv")
                        with open(path, "w", newline="", encoding="utf-8") as f:
                            w = csv.writer(f, delimiter=";")
                            w.writerow(cols)
                            for r in rows:
                                w.writerow([("" if v is None else str(v)) for v in r])

                        done_count += 1
                    except Exception:
                        # si alguna tabla falla, seguimos con las demás
                        continue

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("Exportar CSV", f"{err.__class__.__name__}: {err}")
                    self._set_info("Error exportando CSV.")
                    return
                messagebox.showinfo("Exportar CSV", f"Exportadas {done_count} tablas en:\n{folder}")
                self._set_info(f"Exportadas {done_count} tablas a CSV.")

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()
