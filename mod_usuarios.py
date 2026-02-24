import csv
import threading
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

try:
    from db_config import conectar_firebird
except Exception:
    conectar_firebird = None

def _err(title, exc):
    """Manejo simple de errores para el módulo de usuarios."""
    msg = f"{exc.__class__.__name__}: {exc}"
    sc = getattr(exc, "sqlcode", None)
    if sc is not None:
        msg += f"\nSQLCODE: {sc}"
    messagebox.showerror(title, msg)

class UsuariosFrame(ctk.CTkFrame):
    def __init__(self, parent, app=None, **kwargs):
        super().__init__(parent, fg_color="white", **kwargs)
        self.app = app if app is not None else parent
        self._usu_all_rows = []
        self._usu_search_var = ctk.StringVar()

        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_ui()
        self.after(50, self._usu_load_async)

    def _build_ui(self):
        # --- TOP BAR ---
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))

        ctk.CTkLabel(
            top, text="👥 Usuarios",
            text_color="#111111", font=("Inter", 22, "bold")
        ).pack(side="left", padx=(6, 20))

        # Buscador
        search_container = ctk.CTkFrame(top, fg_color="#F3F4F6", corner_radius=8)
        search_container.pack(side="left", padx=10)

        ctk.CTkLabel(search_container, text="  🔍 ", font=("Inter", 14)).pack(side="left")
        
        ent = ctk.CTkEntry(
            search_container,
            placeholder_text="Buscar usuario...",
            textvariable=self._usu_search_var,
            width=200,
            border_width=0,
            fg_color="transparent"
        )
        ent.pack(side="left", padx=(0, 5), pady=2)
        ent.bind("<KeyRelease>", self._usu_apply_filter)

        # --- BOTONES DE ACCIÓN (DERECHA) ---
        # El orden de empaquetado side="right" es inverso al visual
        
        # BOTÓN CREAR (Llamativo)
        ctk.CTkButton(
            top, text="➕ Nuevo Usuario",
            font=("Inter", 13, "bold"),
            fg_color="#2563EB", hover_color="#1D4ED8",
            text_color="white", height=35,
            command=self._usu_create
        ).pack(side="right", padx=4)

        ctk.CTkButton(
            top, text="✏️ Editar",
            font=("Inter", 13),
            fg_color="#7C3AED", hover_color="#6D28D9",
            text_color="white", height=35,
            command=self._usu_edit
        ).pack(side="right", padx=4)

        ctk.CTkButton(
            top, text="🗑️ Eliminar",
            font=("Inter", 13),
            fg_color="#DC2626", hover_color="#B91C1C",
            text_color="white", height=35,
            command=self._usu_delete
        ).pack(side="right", padx=4)

        ctk.CTkButton(
            top, text="📊 Excel",
            font=("Inter", 13),
            fg_color="#059669", hover_color="#047857",
            text_color="white", height=35,
            command=self._export_excel_safe
        ).pack(side="right", padx=4)

        ctk.CTkButton(
            top, text="🔄",
            width=40, height=35,
            fg_color="#6B7280", hover_color="#4B5563",
            text_color="white", command=self._usu_load_async
        ).pack(side="right", padx=4)

        # --- TABLA ---
        table_frame = ctk.CTkFrame(self, fg_color="white")
        table_frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=12)
        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self._cols = ("USU_CODIGO", "USU_PASSWORD", "USU_NOMBRE", "USU_TIPO", "USU_BLOQUEO", "USU_ELIMINADO")
        self.tree_usu = ttk.Treeview(table_frame, columns=self._cols, show="headings", style="Modern.Treeview")

        # Configuración de columnas
        width_map = {"USU_CODIGO": 100, "USU_PASSWORD": 120, "USU_NOMBRE": 250, "USU_TIPO": 100, "USU_BLOQUEO": 80, "USU_ELIMINADO": 80}
        for c in self._cols:
            self.tree_usu.heading(c, text=c.replace("USU_", ""))
            self.tree_usu.column(c, width=width_map.get(c, 100), anchor="center")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_usu.yview)
        self.tree_usu.configure(yscrollcommand=vsb.set)
        self.tree_usu.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        self._loading_lbl = ctk.CTkLabel(self, text="", text_color="#6B7280", font=("Inter", 11))
        self._loading_lbl.grid(row=2, column=0, sticky="w", padx=18, pady=(0, 10))

    # ======================= Popup CRUD Mejorado =======================
    def _usu_open_popup(self, mode="crear", values=None):
        win = ctk.CTkToplevel(self)
        win.title("Gestión de Usuario")
        win.geometry("500x450")
        win.attributes("-topmost", True) # Asegura que esté al frente
        win.grab_set()

        header_color = "#2563EB" if mode == "crear" else "#7C3AED"
        
        title_frame = ctk.CTkFrame(win, fg_color=header_color, height=60, corner_radius=0)
        title_frame.pack(fill="x")
        
        icon = "➕" if mode == "crear" else "📝"
        ctk.CTkLabel(title_frame, text=f"{icon} {mode.upper()} USUARIO", 
                     text_color="white", font=("Inter", 16, "bold")).pack(pady=15)

        body = ctk.CTkFrame(win, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=30, pady=20)

        fields = ["USU_CODIGO", "USU_PASSWORD", "USU_NOMBRE", "USU_TIPO", "USU_BLOQUEO", "USU_ELIMINADO"]
        inputs = {}

        for i, f in enumerate(fields):
            ctk.CTkLabel(body, text=f.replace("USU_", "• "), font=("Inter", 12, "bold")).grid(row=i, column=0, sticky="w", pady=8)
            ent = ctk.CTkEntry(body, width=220, height=32)
            ent.grid(row=i, column=1, pady=8, padx=10, sticky="e")
            inputs[f] = ent

        if mode == "crear":
            inputs["USU_BLOQUEO"].insert(0, "N")
            inputs["USU_ELIMINADO"].insert(0, "N")
        
        if values:
            for k, v in values.items():
                if k in inputs and v is not None:
                    inputs[k].insert(0, v)
            inputs["USU_CODIGO"].configure(state="disabled", fg_color="#E5E7EB")

        footer = ctk.CTkFrame(win, fg_color="transparent")
        footer.pack(fill="x", pady=20)

        def _guardar():
            # ... (Toda tu lógica de guardado actual se mantiene igual)
            try:
                data = {k: inputs[k].get() for k in fields}
                if not all([data["USU_CODIGO"], data["USU_PASSWORD"], data["USU_NOMBRE"]]):
                    messagebox.showwarning("Atención", "Por favor llene los campos obligatorios.")
                    return

                # Simulación de guardado (reemplaza con tu lógica de DB real que ya tienes)
                sede = getattr(self.app, "current_sede", None)
                conn = conectar_firebird(sede)
                cur = conn.cursor()
                
                if mode == "crear":
                    cur.execute("INSERT INTO TB$USUARIOS (USU_CODIGO, USU_PASSWORD, USU_NOMBRE, USU_TIPO, USU_BLOQUEO, USU_ELIMINADO) VALUES (?,?,?,?,?,?)",
                                [data["USU_CODIGO"], data["USU_PASSWORD"], data["USU_NOMBRE"], data["USU_TIPO"], data["USU_BLOQUEO"][:1], data["USU_ELIMINADO"][:1]])
                else:
                    cur.execute("UPDATE TB$USUARIOS SET USU_PASSWORD=?, USU_NOMBRE=?, USU_TIPO=?, USU_BLOQUEO=?, USU_ELIMINADO=? WHERE USU_CODIGO=?",
                                [data["USU_PASSWORD"], data["USU_NOMBRE"], data["USU_TIPO"], data["USU_BLOQUEO"][:1], data["USU_ELIMINADO"][:1], data["USU_CODIGO"]])
                
                conn.commit()
                conn.close()
                self._usu_load_async()
                win.destroy()
            except Exception as e:
                _err("Error al guardar", e)

        ctk.CTkButton(
            footer, text="💾 Guardar Cambios",
            fg_color="#10B981", hover_color="#059669",
            text_color="white", width=150, height=40, font=("Inter", 13, "bold"),
            command=_guardar
        ).pack(side="right", padx=30)

        ctk.CTkButton(
            footer, text="Cancelar",
            fg_color="transparent", text_color="#4B5563",
            width=100, command=win.destroy
        ).pack(side="right")

    # (El resto de métodos _usu_load_async, _usu_apply_filter, etc., se mantienen igual que en tu código original)
    def _usu_load_async(self):
        self._set_loading(True)
        def worker():
            try:
                sede = getattr(self.app, "current_sede", None)
                if not sede or not conectar_firebird: return
                conn = conectar_firebird(sede)
                cur = conn.cursor()
                cur.execute("SELECT USU_CODIGO, USU_PASSWORD, USU_NOMBRE, USU_TIPO, USU_BLOQUEO, USU_ELIMINADO FROM TB$USUARIOS ORDER BY USU_CODIGO")
                rows = cur.fetchall()
                all_rows = [[("" if v is None else str(v)) for v in r] for r in rows]
                self.after(0, lambda: [setattr(self, "_usu_all_rows", all_rows), self._usu_apply_filter(), self._set_loading(False)])
                conn.close()
            except Exception as e:
                self.after(0, lambda: [self._set_loading(False), _err("Error DB", e)])
        threading.Thread(target=worker, daemon=True).start()

    def _set_loading(self, on):
        self._loading_lbl.configure(text="⏳ Cargando datos..." if on else "")

    def _usu_refresh_tree(self, rows):
        self.tree_usu.delete(*self.tree_usu.get_children())
        for r in rows: self.tree_usu.insert("", "end", values=r)

    def _usu_apply_filter(self, event=None):
        pattern = self._usu_search_var.get().lower()
        filtered = [r for r in self._usu_all_rows if any(pattern in str(v).lower() for v in r)]
        self._usu_refresh_tree(filtered)

    def _usu_create(self): self._usu_open_popup(mode="crear")
    
    def _usu_edit(self):
        sel = self.tree_usu.selection()
        if not sel: return messagebox.showinfo("Editar", "Seleccione un registro")
        vals = self.tree_usu.item(sel[0], "values")
        self._usu_open_popup(mode="editar", values=dict(zip(self._cols, vals)))

    def _usu_delete(self):
        sel = self.tree_usu.selection()
        if not sel: return
        codigo = self.tree_usu.item(sel[0], "values")[0]
        if messagebox.askyesno("Confirmar", f"¿Eliminar usuario {codigo}?"):
            try:
                conn = conectar_firebird(self.app.current_sede)
                cur = conn.cursor()
                cur.execute("DELETE FROM TB$USUARIOS WHERE USU_CODIGO = ?", [codigo])
                conn.commit()
                conn.close()
                self._usu_load_async()
            except Exception as e: _err("Error", e)

    def _export_excel_safe(self):
        helper = getattr(self.app, "_export_tree_to_excel", None)
        if helper: helper(self.tree_usu, title="Usuarios", default_name="usuarios.xlsx")

def build(parent, app=None, **kwargs): return UsuariosFrame(parent, app=app, **kwargs)