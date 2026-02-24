import csv
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

try:
    from db_config import conectar_firebird
except Exception as e:
    conectar_firebird = None

def _err(title, exc):
    """Manejo de errores visual."""
    msg = f"{exc.__class__.__name__}: {exc}"
    messagebox.showerror(title, msg)

class mod_impuestos(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color="white", **kwargs)
        
        # 1. LOCALIZACIÓN DE LA SEDE
        self.main_app = master
        self.current_sede = self._get_sede(master)
        
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._setup_ui()
        
        # Pequeño retraso para asegurar que la conexión sea exitosa al abrir
        self.after(200, self._imp_load)

    def _get_sede(self, obj):
        """Busca el atributo current_sede en la jerarquía."""
        if hasattr(obj, "current_sede"):
            return getattr(obj, "current_sede")
        if hasattr(obj, "master") and obj.master is not None:
            return self._get_sede(obj.master)
        return None

    def _setup_ui(self):
        """Interfaz gráfica scannable."""
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))

        ctk.CTkLabel(
            top, text="Impuestos — Administración",
            text_color="#111111", font=("Inter", 18, "bold")
        ).pack(side="left", padx=(6, 12))

        # Botones de control
        ctk.CTkButton(top, text="Refrescar", fg_color="#18A558", width=100, command=self._imp_load).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Eliminar", fg_color="#DC2626", width=100, command=self._imp_delete).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Editar", fg_color="#7C3AED", width=100, command=self._imp_edit).pack(side="right", padx=6)
        ctk.CTkButton(top, text="Crear", fg_color="#2563EB", width=100, command=self._imp_create).pack(side="right", padx=6)

        # Contenedor de la Tabla
        table_container = ctk.CTkFrame(self, fg_color="white")
        table_container.grid(row=1, column=0, sticky="nsew", padx=16, pady=12)
        table_container.grid_rowconfigure(0, weight=1)
        table_container.grid_columnconfigure(0, weight=1)

        columnas = ("IMP_CODIGO", "IMP_NOMBRE", "IMP_PORCENTAJE")
        self.tree_imp = ttk.Treeview(table_container, columns=columnas, show="headings", selectmode="browse")

        for c in columnas:
            self.tree_imp.heading(c, text=c)
            self.tree_imp.column(c, anchor="center", width=150)

        self.tree_imp.grid(row=0, column=0, sticky="nsew")
        
        vsb = ttk.Scrollbar(table_container, orient="vertical", command=self.tree_imp.yview)
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree_imp.configure(yscrollcommand=vsb.set)

    def _imp_load(self):
        """Carga registros con la sintaxis de comillas dobles para Firebird."""
        self.current_sede = self._get_sede(self.main_app)
        if not self.current_sede:
            return

        try:
            for item in self.tree_imp.get_children():
                self.tree_imp.delete(item)

            conn = conectar_firebird(self.current_sede)
            if conn:
                cur = conn.cursor()
                # SQL corregido con comillas dobles obligatorias
                sql = (
                    'SELECT "TB$IMPUESTOS"."IMP_CODIGO", '
                    '"TB$IMPUESTOS"."IMP_NOMBRE", '
                    '"TB$IMPUESTOS"."IMP_PORCENTAJE" '
                    'FROM "TB$IMPUESTOS" '
                    'ORDER BY "TB$IMPUESTOS"."IMP_CODIGO"'
                )
                cur.execute(sql)
                rows = cur.fetchall()
                
                for r in rows:
                    porc = f"{float(r[2]):.2f}" if r[2] is not None else "0.00"
                    self.tree_imp.insert("", "end", values=(r[0], r[1], porc))
                
                cur.close()
                conn.close()
        except Exception as e:
            _err("Error de Carga SQL", e)

    def _open_form(self, mode="crear", data=None):
        """Formulario flotante para Gestión."""
        win = ctk.CTkToplevel(self)
        win.title("Impuesto")
        win.geometry("400x320")
        win.grab_set()
        win.attributes("-topmost", True)

        container = ctk.CTkFrame(win, fg_color="transparent")
        container.pack(fill="both", expand=True, padx=20, pady=20)

        ctk.CTkLabel(container, text="Código:").grid(row=0, column=0, sticky="w", pady=5)
        ent_cod = ctk.CTkEntry(container, width=150)
        ent_cod.grid(row=0, column=1, pady=5, padx=10)

        ctk.CTkLabel(container, text="Nombre:").grid(row=1, column=0, sticky="w", pady=5)
        ent_nom = ctk.CTkEntry(container, width=150)
        ent_nom.grid(row=1, column=1, pady=5, padx=10)

        ctk.CTkLabel(container, text="Porcentaje:").grid(row=2, column=0, sticky="w", pady=5)
        ent_por = ctk.CTkEntry(container, width=150)
        ent_por.grid(row=2, column=1, pady=5, padx=10)

        if data:
            ent_cod.insert(0, data["IMP_CODIGO"])
            ent_cod.configure(state="disabled")
            ent_nom.insert(0, data["IMP_NOMBRE"])
            ent_por.insert(0, data["IMP_PORCENTAJE"])

        def guardar():
            try:
                c, n, p = ent_cod.get(), ent_nom.get(), ent_por.get().replace(",", ".")
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                if mode == "crear":
                    cur.execute(
                        'INSERT INTO "TB$IMPUESTOS" ("IMP_CODIGO", "IMP_NOMBRE", "IMP_PORCENTAJE") VALUES (?, ?, ?)',
                        (c, n, float(p))
                    )
                else:
                    cur.execute(
                        'UPDATE "TB$IMPUESTOS" SET "IMP_NOMBRE" = ?, "IMP_PORCENTAJE" = ? WHERE "IMP_CODIGO" = ?',
                        (n, float(p), c)
                    )
                conn.commit()
                conn.close()
                self._imp_load()
                win.destroy()
            except Exception as e:
                _err("Error al Guardar", e)

        ctk.CTkButton(win, text="Guardar", fg_color="#18A558", command=guardar).pack(pady=10)

    def _imp_create(self): self._open_form(mode="crear")

    def _imp_edit(self):
        sel = self.tree_imp.selection()
        if not sel: return
        vals = self.tree_imp.item(sel[0], "values")
        self._open_form(mode="editar", data=dict(zip(["IMP_CODIGO", "IMP_NOMBRE", "IMP_PORCENTAJE"], vals)))

    def _imp_delete(self):
        sel = self.tree_imp.selection()
        if not sel: return
        codigo = self.tree_imp.item(sel[0], "values")[0]
        if messagebox.askyesno("Confirmar", f"¿Eliminar impuesto {codigo}?"):
            try:
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                cur.execute('DELETE FROM "TB$IMPUESTOS" WHERE "IMP_CODIGO" = ?', [codigo])
                conn.commit()
                conn.close()
                self._imp_load()
            except Exception as e:
                _err("Error al Eliminar", e)

# --- Punto de Entrada ---
def build(container):
    return mod_impuestos(container)