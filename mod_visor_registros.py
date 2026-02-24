import threading
import customtkinter as ctk
from tkinter import ttk, messagebox
from db_config import conectar_firebird

def build(parent, app):
    frame = ctk.CTkFrame(parent, fg_color="transparent")
    frame.pack(fill="both", expand=True, padx=14, pady=14)
    
    # Variables de control
    usu_sel_var = ctk.StringVar()
    filtro_tabla_var = ctk.StringVar()
    
    # --- ENCABEZADO ---
    header = ctk.CTkFrame(frame, fg_color="transparent")
    header.pack(fill="x", pady=(0, 10))
    
    ctk.CTkLabel(header, text="Visor de Actividad por Usuario", 
                 font=("Segoe UI", 20, "bold"), text_color="#1E293B").pack(side="left")

    # --- PANEL SUPERIOR: FILTROS ---
    top_panel = ctk.CTkFrame(frame, fg_color="#F8FAFC", corner_radius=12, border_width=1, border_color="#E2E8F0")
    top_panel.pack(fill="x", pady=5, ipady=8)

    container = ctk.CTkFrame(top_panel, fg_color="transparent")
    container.pack(pady=5)

    ctk.CTkLabel(container, text="Seleccionar Usuario:", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, padx=10)
    cmb_usuario = ctk.CTkComboBox(container, variable=usu_sel_var, width=200, command=lambda _: escanear_usuario())
    cmb_usuario.grid(row=0, column=1, padx=5)

    btn_refresh = ctk.CTkButton(container, text="🔄 Actualizar", width=100, command=lambda: escanear_usuario())
    btn_refresh.grid(row=0, column=2, padx=10)

    # --- CUERPO PRINCIPAL (Split View) ---
    body = ctk.CTkFrame(frame, fg_color="transparent")
    body.pack(fill="both", expand=True, pady=10)

    # Columna Izquierda: Lista de Tablas con registros
    left_col = ctk.CTkFrame(body, width=320, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
    left_col.pack(side="left", fill="y", padx=(0, 12))
    
    ctk.CTkLabel(left_col, text="Tablas con Información", font=("Segoe UI", 12, "bold")).pack(pady=10)
    
    tree_tablas = ttk.Treeview(left_col, columns=("TABLA", "CANT"), show="headings", height=15)
    tree_tablas.heading("TABLA", text="Nombre de Tabla")
    tree_tablas.heading("CANT", text="Registros")
    tree_tablas.column("TABLA", width=200)
    tree_tablas.column("CANT", width=80, anchor="center")
    tree_tablas.pack(fill="both", expand=True, padx=10, pady=5)
    
    # Evento al seleccionar una tabla de la lista
    tree_tablas.bind("<<TreeviewSelect>>", lambda e: cargar_detalle_tabla())

    # Columna Derecha: Vista previa de los datos
    right_col = ctk.CTkFrame(body, fg_color="#FFFFFF", corner_radius=12, border_width=1, border_color="#E2E8F0")
    right_col.pack(side="left", fill="both", expand=True)

    lbl_detalle = ctk.CTkLabel(right_col, text="Seleccione una tabla para ver registros", font=("Segoe UI", 12, "bold"))
    lbl_detalle.pack(pady=10)

    # Grilla de datos dinámica
    tree_data = ttk.Treeview(right_col, show="headings")
    tree_data.pack(fill="both", expand=True, padx=10, pady=(0, 10))
    
    # Scrollbars para la grilla de datos
    scroll_y = ttk.Scrollbar(tree_data, orient="vertical", command=tree_data.yview)
    scroll_x = ttk.Scrollbar(tree_data, orient="horizontal", command=tree_data.xview)
    tree_data.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)

    # --- LÓGICA DE DATOS ---

    def cargar_usuarios():
        try:
            conn = conectar_firebird(getattr(app, "current_sede", None))
            cur = conn.cursor()
            cur.execute("SELECT DISTINCT USU_CODIGO FROM TB$USUARIOS ORDER BY 1")
            usuarios = [str(r[0]).strip() for r in cur.fetchall()]
            cmb_usuario.configure(values=usuarios)
            conn.close()
        except Exception as e:
            print(f"Error cargando usuarios: {e}")

    def escanear_usuario():
        usuario = usu_sel_var.get().strip()
        if not usuario: return

        tree_tablas.delete(*tree_tablas.get_children())
        tree_data.delete(*tree_data.get_children())
        lbl_detalle.configure(text="Escaneando base de datos...")

        def worker():
            sede = getattr(app, "current_sede", None)
            tablas_encontradas = []
            try:
                conn = conectar_firebird(sede)
                cur = conn.cursor()
                
                # Buscar columnas que guarden usuarios en toda la BD
                cur.execute("""
                    SELECT DISTINCT TRIM(r.RDB$RELATION_NAME), TRIM(f.RDB$FIELD_NAME)
                    FROM RDB$RELATION_FIELDS f
                    JOIN RDB$RELATIONS r ON f.RDB$RELATION_NAME = r.RDB$RELATION_NAME
                    WHERE r.RDB$SYSTEM_FLAG = 0 AND r.RDB$VIEW_BLR IS NULL
                      AND (f.RDB$FIELD_NAME LIKE '%USU%' OR f.RDB$FIELD_NAME LIKE '%USER%')
                """)
                columnas = cur.fetchall()

                for tabla, col in columnas:
                    try:
                        cur.execute(f"SELECT COUNT(*) FROM {tabla} WHERE {col} = ?", [usuario])
                        count = cur.fetchone()[0]
                        if count > 0:
                            tablas_encontradas.append((tabla, count, col))
                    except: continue
                
                conn.close()
                app.after(0, lambda: mostrar_tablas(tablas_encontradas))
            except Exception as e:
                app.after(0, lambda: messagebox.showerror("Error", str(e)))

        threading.Thread(target=worker, daemon=True).start()

    def mostrar_tablas(lista):
        for t, c, col in lista:
            tree_tablas.insert("", "end", values=(t, c), tags=(col,))
        lbl_detalle.configure(text=f"Se encontraron registros en {len(lista)} tablas.")

    def cargar_detalle_tabla():
        sel = tree_tablas.selection()
        if not sel: return
        
        item = tree_tablas.item(sel[0])
        tabla = item['values'][0]
        columna = tree_tablas.item(sel[0], "tags")[0]
        usuario = usu_sel_var.get()

        lbl_detalle.configure(text=f"Cargando registros de: {tabla}...")

        def worker():
            try:
                conn = conectar_firebird(getattr(app, "current_sede", None))
                cur = conn.cursor()
                # Consultar los últimos 200 registros de esa tabla
                cur.execute(f"SELECT FIRST 200 * FROM {tabla} WHERE {columna} = ?", [usuario])
                
                column_names = [desc[0] for desc in cur.description]
                rows = cur.fetchall()
                conn.close()
                
                app.after(0, lambda: actualizar_grilla_datos(column_names, rows))
            except Exception as e:
                app.after(0, lambda: messagebox.showerror("Error", f"No se pudo leer la tabla {tabla}: {e}"))

        threading.Thread(target=worker, daemon=True).start()

    def actualizar_grilla_datos(columnas, filas):
        # Limpiar grilla anterior
        tree_data.delete(*tree_data.get_children())
        tree_data["columns"] = columnas
        
        for col in columnas:
            tree_data.heading(col, text=col)
            tree_data.column(col, width=120, anchor="w")

        for row in filas:
            # Formatear valores None para que no se vea feo
            vals = [str(v) if v is not None else "" for v in row]
            tree_data.insert("", "end", values=vals)
        
        lbl_detalle.configure(text=f"Mostrando {len(filas)} registros encontrados.")

    cargar_usuarios()
    return frame