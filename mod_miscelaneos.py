import csv
import threading
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

try:
    from db_config import conectar_firebird
except Exception:
    conectar_firebird = None

def _err(title, exc):
    """Manejo simple de errores."""
    msg = f"{exc.__class__.__name__}: {exc}"
    messagebox.showerror(title, msg)

class MiscelaneosFrame(ctk.CTkFrame):
    """
    Clase Frame independiente que el dashboard puede cargar.
    """
    def __init__(self, parent, app=None, **kwargs):
        super().__init__(parent, fg_color="white", **kwargs)
        self.app = app
        # Intenta obtener la sede desde la app principal
        self.current_sede = getattr(app, "current_sede", None)
        
        # Configuración de layout
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_ui()
        self._mis_load()

    def _build_ui(self):
        # -------- TOP BAR ----------
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))

        ctk.CTkLabel(
            top, text="Misceláneos — Productos",
            text_color="#111111", font=("Inter", 18, "bold")
        ).pack(side="left", padx=(6, 12))

        # Botones de acción
        ctk.CTkButton(top, text="Refrescar", fg_color="#18A558", command=self._mis_load).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Exportar CSV", fg_color="#2B2F3A", command=self._mis_export_csv).pack(side="right", padx=6)
        
        # Botón Excel (usa helper de la app si existe, sino avisa)
        def _export_excel():
            if hasattr(self.app, "_export_tree_to_excel"):
                self.app._export_tree_to_excel(self.tree_mis, title="Misceláneos", default_name="miscelaneos.xlsx")
            else:
                messagebox.showwarning("Exportar", "Función de exportación a Excel no disponible en esta vista.")
        
        ctk.CTkButton(top, text="Exportar Excel", fg_color="#1F2937", command=_export_excel).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Eliminar", fg_color="#DC2626", command=self._mis_delete).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Editar", fg_color="#7C3AED", command=self._mis_edit).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Crear", fg_color="#2563EB", command=self._mis_create).pack(side="right", padx=6)

        # ============ TABLA ============
        table_frame = ctk.CTkFrame(self, fg_color="white")
        table_frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=12)
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        columnas = ("PRO_CODIGO", "PRO_DESCRIPCION", "PRO_CLASE", "PRO_IMP_CODIGO1", 
                    "PRO_IMP_CODIGO2", "PRO_IMP_CODIGO3", "PRO_VALOR_UNITARIO", 
                    "PRO_MODO_IMPUESTO", "PRO_DESCUENTO")

        self.tree_mis = ttk.Treeview(table_frame, columns=columnas, show="headings")

        width_map = {"PRO_CODIGO": 100, "PRO_DESCRIPCION": 220, "PRO_VALOR_UNITARIO": 140}
        for c in columnas:
            self.tree_mis.heading(c, text=c)
            self.tree_mis.column(c, width=width_map.get(c, 110), anchor="center")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_mis.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree_mis.xview)
        self.tree_mis.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree_mis.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

    # --- LÓGICA DE BASE DE DATOS ---
    def _mis_load(self):
        try:
            for it in self.tree_mis.get_children(): self.tree_mis.delete(it)
            if not conectar_firebird: raise RuntimeError("db_config no disponible.")
            
            conn = conectar_firebird(self.current_sede)
            cur = conn.cursor()
            cur.execute("SELECT PRO_CODIGO, PRO_DESCRIPCION, PRO_CLASE, PRO_IMP_CODIGO1, PRO_IMP_CODIGO2, PRO_IMP_CODIGO3, PRO_VALOR_UNITARIO, PRO_MODO_IMPUESTO, PRO_DESCUENTO FROM TB$PRODUCTOS ORDER BY PRO_CODIGO")
            rows = cur.fetchall()
            
            for r in rows:
                pretty = [f"{float(v):.2f}" if i == 6 and v is not None else ("" if v is None else str(v)) for i, v in enumerate(r)]
                self.tree_mis.insert("", "end", values=pretty)
            
            cur.close()
            conn.close()
        except Exception as e: _err("Carga de Datos", e)

    def _mis_export_csv(self):
        try:
            filename = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
            if not filename: return
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(self.tree_mis["columns"])
                for iid in self.tree_mis.get_children():
                    w.writerow(self.tree_mis.item(iid, "values"))
            messagebox.showinfo("Exportar", "CSV guardado.")
        except Exception as e: _err("Exportar CSV", e)

    # --- POPUP CRUD ---
    def _mis_open_popup(self, mode="crear", values=None):
        win = ctk.CTkToplevel(self)
        win.title("Misceláneo — " + ("Crear" if mode == "crear" else "Editar"))
        win.geometry("500x450")
        win.grab_set()

        fields = ["PRO_CODIGO", "PRO_DESCRIPCION", "PRO_CLASE", "PRO_IMP_CODIGO1", 
                  "PRO_IMP_CODIGO2", "PRO_IMP_CODIGO3", "PRO_VALOR_UNITARIO", 
                  "PRO_MODO_IMPUESTO", "PRO_DESCUENTO"]

        inputs = {}
        for i, f in enumerate(fields):
            ctk.CTkLabel(win, text=f).grid(row=i, column=0, padx=10, pady=5, sticky="e")
            ent = ctk.CTkEntry(win, width=250)
            ent.grid(row=i, column=1, padx=10, pady=5)
            inputs[f] = ent
            if values and f in values:
                ent.insert(0, values[f])
                if f == "PRO_CODIGO": ent.configure(state="disabled")

        def _guardar():
            try:
                data = {k: inputs[k].get() for k in fields}
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                if mode == "crear":
                    cur.execute("INSERT INTO TB$PRODUCTOS (PRO_CODIGO, PRO_DESCRIPCION, PRO_CLASE, PRO_IMP_CODIGO1, PRO_IMP_CODIGO2, PRO_IMP_CODIGO3, PRO_VALOR_UNITARIO, PRO_MODO_IMPUESTO, PRO_DESCUENTO) VALUES (?,?,?,?,?,?,?,?,?)", list(data.values()))
                else:
                    cur.execute("UPDATE TB$PRODUCTOS SET PRO_DESCRIPCION=?, PRO_CLASE=?, PRO_IMP_CODIGO1=?, PRO_IMP_CODIGO2=?, PRO_IMP_CODIGO3=?, PRO_VALOR_UNITARIO=?, PRO_MODO_IMPUESTO=?, PRO_DESCUENTO=? WHERE PRO_CODIGO=?", 
                                [data["PRO_DESCRIPCION"], data["PRO_CLASE"], data["PRO_IMP_CODIGO1"], data["PRO_IMP_CODIGO2"], data["PRO_IMP_CODIGO3"], data["PRO_VALOR_UNITARIO"], data["PRO_MODO_IMPUESTO"], data["PRO_DESCUENTO"], data["PRO_CODIGO"]])
                conn.commit()
                self._mis_load()
                win.destroy()
            except Exception as e: _err("Guardar", e)

        ctk.CTkButton(win, text="Guardar", fg_color="#18A558", command=_guardar).grid(row=len(fields), column=0, columnspan=2, pady=20)

    def _mis_create(self): self._mis_open_popup("crear")
    def _mis_edit(self):
        sel = self.tree_mis.selection()
        if not sel: return messagebox.showinfo("Editar", "Seleccione un producto.")
        vals = self.tree_mis.item(sel[0], "values")
        data = dict(zip(["PRO_CODIGO", "PRO_DESCRIPCION", "PRO_CLASE", "PRO_IMP_CODIGO1", "PRO_IMP_CODIGO2", "PRO_IMP_CODIGO3", "PRO_VALOR_UNITARIO", "PRO_MODO_IMPUESTO", "PRO_DESCUENTO"], vals))
        self._mis_open_popup("editar", data)

    def _mis_delete(self):
        sel = self.tree_mis.selection()
        if not sel: return messagebox.showinfo("Eliminar", "Seleccione un producto.")
        codigo = self.tree_mis.item(sel[0], "values")[0]
        if messagebox.askyesno("Confirmar", f"¿Eliminar {codigo}?"):
            try:
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                cur.execute("DELETE FROM TB$PRODUCTOS WHERE PRO_CODIGO = ?", [codigo])
                conn.commit()
                self._mis_load()
            except Exception as e: _err("Eliminar", e)

# ==========================================================
# FUNCIONES DE COMPATIBILIDAD CON EL CARGADOR (LOADER)
# ==========================================================

def build(parent, app=None, **kwargs):
    """Función que espera el Dashboard para instanciar el módulo."""
    return MiscelaneosFrame(parent, app=app, **kwargs)

def open(app):
    """Alternativa de entrada para algunos cargadores."""
    parent = getattr(app, "content", app)
    fr = MiscelaneosFrame(parent, app=app)
    fr.grid(row=0, column=0, sticky="nsew")
    return fr

# Alias para que el cargador encuentre la clase Frame
Frame = MiscelaneosFrame