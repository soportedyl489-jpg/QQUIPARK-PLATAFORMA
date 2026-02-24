# --------------------------------------------------------------
# NOMBRE: mod_lotes.py
# DESCRIPCIÓN:
# Módulo embebible para TB$LOTES (CRUD + Buscar + Exportar Excel)
# Corregido con los nombres de columna reales de la DB.
# --------------------------------------------------------------

import threading
import customtkinter as ctk
from tkinter import ttk, messagebox

try:
    from db_config import conectar_firebird
except Exception:
    conectar_firebird = None


def _err(title, exc):
    try:
        msg = f"{exc.__class__.__name__}: {exc}"
        sc = getattr(exc, "sqlcode", None)
        if sc is not None:
            msg += f"\nSQLCODE: {sc}"
    except Exception:
        msg = str(exc)
    messagebox.showerror(title, msg)


class LotesModule(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="white")
        self.app = app

        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._all_rows = []
        self._search_var = ctk.StringVar(value="")
        self._loading = False

        # Definición de columnas reales según tu base de datos
        self.columns = (
            "LOT_CODIGO",
            "LOT_DESCRIPCION",
            "LOT_CUPO_TOTAL",
            "LOT_CUPO_MENSUALES",
            "LOT_DIFERENCIAR",
            "LOT_CONTADOR",
        )

        self._build_ui()
        self._load_async()

    # ======================= UI =======================
    def _build_ui(self):
        # Top bar
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 6))
        top.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            top, text="Lotes — Administración",
            text_color="#111111", font=("Inter", 18, "bold")
        ).grid(row=0, column=0, sticky="w", padx=(6, 8))

        # Buscador
        search_box = ctk.CTkFrame(top, fg_color="white")
        search_box.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        search_box.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(search_box, text="🔍", font=("Inter", 16)).grid(row=0, column=0, padx=(0, 6), sticky="w")

        ent = ctk.CTkEntry(search_box, placeholder_text="Buscar...", textvariable=self._search_var, height=28)
        ent.grid(row=0, column=1, sticky="ew")
        ent.bind("<KeyRelease>", self._apply_filter)

        ctk.CTkButton(
            search_box, text="X", width=34, height=28,
            fg_color="#E5E7EB", hover_color="#D1D5DB", text_color="#111827",
            command=self._clear_search,
        ).grid(row=0, column=2, padx=(8, 0))

        # Botones
        btns = ctk.CTkFrame(top, fg_color="white")
        btns.grid(row=0, column=2, sticky="e")

        def small_btn(text, color, hover, cmd, w=92):
            return ctk.CTkButton(
                btns, text=text, width=w, height=28,
                fg_color=color, hover_color=hover, text_color="white",
                font=("Inter", 11, "bold"), command=cmd,
            )

        small_btn("Refrescar", "#18A558", "#1CCF6F", self._load_async, 92).grid(row=0, column=0, padx=4)
        small_btn("Excel", "#111827", "#374151", self._export_excel, 74).grid(row=0, column=1, padx=4)
        small_btn("Eliminar", "#DC2626", "#EF4444", self._delete, 90).grid(row=0, column=2, padx=4)
        small_btn("Editar", "#7C3AED", "#8B5CF6", self._edit, 82).grid(row=0, column=3, padx=4)
        small_btn("Crear", "#2563EB", "#3B82F6", self._create, 82).grid(row=0, column=4, padx=4)

        # Tabla
        table_frame = ctk.CTkFrame(self, fg_color="white")
        table_frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.tree = ttk.Treeview(table_frame, columns=self.columns, show="headings")
        for c in self.columns:
            self.tree.heading(c, text=c)
            self.tree.column(c, anchor="center", width=120)

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        self.lbl_status = ctk.CTkLabel(self, text="", text_color="#6B7280")
        self.lbl_status.grid(row=2, column=0, sticky="w", padx=18, pady=(0, 10))

    # ======================= DATA =======================
    def _set_status(self, text):
        try:
            if self.lbl_status.winfo_exists():
                self.lbl_status.configure(text=text)
        except Exception: pass

    def _load_async(self):
        if self._loading: return
        self._loading = True
        self._set_status("Cargando...")

        def worker():
            rows = []
            err = None
            try:
                if conectar_firebird is None:
                    raise RuntimeError("No se pudo importar conectar_firebird.")

                conn = conectar_firebird(self.app.current_sede)
                cur = conn.cursor()

                # SQL CORREGIDO: Usando nombres exactos de tu tabla
                cur.execute("""
                    SELECT 
                        LOT_CODIGO, 
                        LOT_DESCRIPCION, 
                        LOT_CUPO_TOTAL, 
                        LOT_CUPO_MENSUALES, 
                        LOT_DIFERENCIAR, 
                        LOT_CONTADOR
                    FROM TB$LOTES
                    ORDER BY LOT_CODIGO
                """)
                rows = cur.fetchall()
                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                self._loading = False
                if err:
                    _err("Lotes — Load", err)
                    return
                self._all_rows = [["" if v is None else str(v) for v in r] for r in (rows or [])]
                self._apply_filter()
                self._set_status(f"Registros: {len(self._all_rows)}")

            self.after(1, done)

        threading.Thread(target=worker, daemon=True).start()

    def _refresh_tree(self, rows):
        for it in self.tree.get_children(): self.tree.delete(it)
        for r in rows: self.tree.insert("", "end", values=r)

    def _apply_filter(self, event=None):
        pattern = self._search_var.get().strip().lower()
        filtered = [r for r in self._all_rows if any(pattern in str(v).lower() for v in r)] if pattern else self._all_rows
        self._refresh_tree(filtered)

    def _clear_search(self):
        self._search_var.set("")
        self._apply_filter()

    def _export_excel(self):
        if hasattr(self.app, "_export_tree_to_excel"):
            self.app._export_tree_to_excel(self.tree, title="Lotes", default_name="lotes.xlsx")

    # ======================= CRUD CORREGIDO =======================
    def _selected_row(self):
        sel = self.tree.selection()
        return self.tree.item(sel[0], "values") if sel else None

    def _create(self): self._open_popup(mode="crear")

    def _edit(self):
        vals = self._selected_row()
        if not vals: 
            messagebox.showinfo("Editar", "Seleccione un lote.")
            return
        self._open_popup(mode="editar", values=dict(zip(self.columns, vals)))

    def _delete(self):
        vals = self._selected_row()
        if not vals: return
        lot_id = vals[0]
        if not messagebox.askyesno("Confirmar", f"¿Eliminar el lote {lot_id}?"): return

        try:
            conn = conectar_firebird(self.app.current_sede)
            cur = conn.cursor()
            cur.execute("DELETE FROM TB$LOTES WHERE LOT_CODIGO = ?", [lot_id])
            conn.commit()
            conn.close()
            self._load_async()
        except Exception as e: _err("Eliminar", e)

    def _open_popup(self, mode="crear", values=None):
        win = ctk.CTkToplevel(self)
        win.title("Lote — " + mode.capitalize())
        win.geometry("500x400")
        win.grab_set()
        win.configure(fg_color="white")

        body = ctk.CTkFrame(win, fg_color="white")
        body.pack(fill="both", expand=True, padx=20, pady=20)
        body.grid_columnconfigure(1, weight=1)

        inputs = {}
        for i, col in enumerate(self.columns):
            ctk.CTkLabel(body, text=col, text_color="#111111").grid(row=i, column=0, sticky="w", pady=5)
            ent = ctk.CTkEntry(body, height=28)
            ent.grid(row=i, column=1, sticky="ew", padx=(10, 0), pady=5)
            if values and col in values:
                ent.insert(0, values[col])
                if col == "LOT_CODIGO": ent.configure(state="disabled")
            inputs[col] = ent

        def guardar():
            try:
                data = {k: v.get().strip() for k, v in inputs.items()}
                if not data["LOT_CODIGO"]: 
                    messagebox.showwarning("Error", "El CODIGO es obligatorio.")
                    return

                conn = conectar_firebird(self.app.current_sede)
                cur = conn.cursor()
                
                if mode == "crear":
                    cur.execute("""
                        INSERT INTO TB$LOTES (LOT_CODIGO, LOT_DESCRIPCION, LOT_CUPO_TOTAL, LOT_CUPO_MENSUALES, LOT_DIFERENCIAR, LOT_CONTADOR)
                        VALUES (?,?,?,?,?,?)
                    """, [data["LOT_CODIGO"], data["LOT_DESCRIPCION"], data["LOT_CUPO_TOTAL"], 
                          data["LOT_CUPO_MENSUALES"], data["LOT_DIFERENCIAR"], data["LOT_CONTADOR"]])
                else:
                    cur.execute("""
                        UPDATE TB$LOTES SET 
                            LOT_DESCRIPCION=?, LOT_CUPO_TOTAL=?, LOT_CUPO_MENSUALES=?, 
                            LOT_DIFERENCIAR=?, LOT_CONTADOR=?
                        WHERE LOT_CODIGO=?
                    """, [data["LOT_DESCRIPCION"], data["LOT_CUPO_TOTAL"], data["LOT_CUPO_MENSUALES"], 
                          data["LOT_DIFERENCIAR"], data["LOT_CONTADOR"], data["LOT_CODIGO"]])

                conn.commit()
                conn.close()
                win.destroy()
                self._load_async()
            except Exception as e: _err("Guardar", e)

        btn_f = ctk.CTkFrame(win, fg_color="white")
        btn_f.pack(pady=15)
        ctk.CTkButton(btn_f, text="Guardar", fg_color="#18A558", command=guardar).pack(side="left", padx=5)
        ctk.CTkButton(btn_f, text="Cerrar", fg_color="#9CA3AF", command=win.destroy).pack(side="left", padx=5)

def build(parent, app):
    return LotesModule(parent, app)