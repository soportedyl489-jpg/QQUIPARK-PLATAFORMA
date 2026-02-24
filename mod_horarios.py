# -*- coding: utf-8 -*-
import threading
import tkinter as tk
from tkinter import ttk, messagebox
import db_config

class HorariosFrame(tk.Frame):
    def __init__(self, parent, app=None):
        super().__init__(parent)
        self.app = app
        self.current_sede = getattr(app, "current_sede", "PRINCIPAL")
        self.configure(bg="#f4f7f6")
        
        self.setup_ui()
        self.after(300, self.cargar_datos)

    def setup_ui(self):
        # --- PANEL SUPERIOR DE ACCIONES (LLAMATIVO) ---
        frame_botones = tk.Frame(self, bg="#f4f7f6")
        frame_botones.pack(fill="x", padx=20, pady=20)

        btn_style = {"font": ("Segoe UI", 12, "bold"), "fg": "white", "relief": "flat", "padx": 30, "pady": 12, "cursor": "hand2"}

        tk.Button(frame_botones, text="➕ Nuevo", bg="#4CAF50", 
                  command=lambda: self.abrir_formulario("nuevo"), **btn_style).pack(side="left", padx=10)

        tk.Button(frame_botones, text="📝 Editar", bg="#2196F3", 
                  command=lambda: self.abrir_formulario("editar"), **btn_style).pack(side="left", padx=10)

        tk.Button(frame_botones, text="🗑️ Eliminar", bg="#F44336", 
                  command=self.eliminar_registro, **btn_style).pack(side="left", padx=10)

        # --- TABLA DE DATOS ---
        tk.Label(self, text="LISTADO DE HORARIOS", font=("Segoe UI", 16, "bold"), 
                 bg="#f4f7f6", fg="#333").pack(anchor="w", padx=30)

        frame_tabla = tk.Frame(self, bg="white")
        frame_tabla.pack(expand=True, fill='both', padx=30, pady=10)

        columns = ("COD", "NOMBRE", "DESDE 1", "HASTA 1", "DESDE 2", "HASTA 2")
        self.tabla = ttk.Treeview(frame_tabla, columns=columns, show='headings', height=15)
        
        for col in columns:
            self.tabla.heading(col, text=col)
            self.tabla.column(col, width=100, anchor="center")
        
        self.tabla.pack(side="left", expand=True, fill='both')
        
        # Botón para refrescar
        self.btn_refrescar = tk.Button(self, text="🔄 Actualizar Tabla", command=self.cargar_datos,
                                      bg="#607D8B", fg="white", relief="flat", padx=10)
        self.btn_refrescar.pack(anchor="e", padx=30, pady=10)

    # --- VENTANA DEL FORMULARIO ---
    def abrir_formulario(self, modo):
        datos = None
        if modo == "editar":
            selected = self.tabla.selection()
            if not selected:
                messagebox.showwarning("Atención", "Seleccione un horario de la lista")
                return
            datos = self.tabla.item(selected)['values']

        # Configuración de ventana flotante
        ventana = tk.Toplevel(self)
        ventana.title("Editor de Horarios")
        ventana.geometry("420x550")
        ventana.configure(bg="white")
        ventana.grab_set()

        tk.Label(ventana, text="GESTIÓN DE REGISTRO", font=("Segoe UI", 14, "bold"), bg="white", fg="#2196F3").pack(pady=15)

        # Mapeo de campos para la BD
        campos = [("Código", "HOR_CODIGO"), ("Nombre", "HOR_NOMBRE"), 
                  ("Desde 1", "HOR_DESDE_1"), ("Hasta 1", "HOR_HASTA_1"), 
                  ("Desde 2", "HOR_DESDE_2"), ("Hasta 2", "HOR_HASTA_2")]
        
        self.entries = {}
        for i, (label_text, db_field) in enumerate(campos):
            tk.Label(ventana, text=label_text, bg="white", font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=45)
            ent = tk.Entry(ventana, font=("Segoe UI", 11), bg="#fcfcfc", relief="solid", bd=1)
            ent.pack(fill="x", padx=45, pady=3)
            
            if datos: # Llenar con info de la BD si es edición
                ent.insert(0, datos[i])
                if i == 0: ent.config(state="disabled") # No dejar cambiar el código en edición
            
            self.entries[db_field] = ent

        def guardar_en_bd():
            # Recolectar datos de los cuadros de texto
            valores = {k: v.get() for k, v in self.entries.items()}
            
            try:
                conn = db_config.conectar_firebird(self.current_sede)
                cursor = conn.cursor()

                if modo == "nuevo":
                    sql = """INSERT INTO "TB$HORARIOS" ("HOR_CODIGO", "HOR_NOMBRE", "HOR_DESDE_1", "HOR_HASTA_1", "HOR_DESDE_2", "HOR_HASTA_2") 
                             VALUES (?, ?, ?, ?, ?, ?)"""
                    cursor.execute(sql, list(valores.values()))
                else:
                    sql = """UPDATE "TB$HORARIOS" SET "HOR_NOMBRE"=?, "HOR_DESDE_1"=?, "HOR_HASTA_1"=?, "HOR_DESDE_2"=?, "HOR_HASTA_2"=? 
                             WHERE "HOR_CODIGO"=?"""
                    # El código va al final para el WHERE
                    params = [valores["HOR_NOMBRE"], valores["HOR_DESDE_1"], valores["HOR_HASTA_1"], 
                              valores["HOR_DESDE_2"], valores["HOR_HASTA_2"], valores["HOR_CODIGO"]]
                    cursor.execute(sql, params)

                conn.commit()
                conn.close()
                messagebox.showinfo("Éxito", "Base de Datos actualizada.")
                ventana.destroy()
                self.cargar_datos() # Refrescar tabla principal
            except Exception as e:
                messagebox.showerror("Error SQL", f"No se pudo guardar:\n{str(e)}")

        tk.Button(ventana, text="💾 GUARDAR CAMBIOS", bg="#4CAF50", fg="white", 
                  font=("Segoe UI", 11, "bold"), relief="flat", pady=12, command=guardar_en_bd).pack(fill="x", padx=45, pady=25)

    def cargar_datos(self):
        for item in self.tabla.get_children(): self.tabla.delete(item)
        threading.Thread(target=self._query_db, daemon=True).start()

    def _query_db(self):
        conn = None
        try:
            conn = db_config.conectar_firebird(self.current_sede)
            cursor = conn.cursor()
            cursor.execute('SELECT "HOR_CODIGO", "HOR_NOMBRE", "HOR_DESDE_1", "HOR_HASTA_1", "HOR_DESDE_2", "HOR_HASTA_2" FROM "TB$HORARIOS" ORDER BY "HOR_CODIGO"')
            rows = cursor.fetchall()
            self.after(0, lambda: [self.tabla.insert("", "end", values=r) for r in rows])
        except Exception as e:
            self.after(0, lambda: messagebox.showerror("Error", str(e)))
        finally:
            if conn: conn.close()

    def eliminar_registro(self):
        selected = self.tabla.selection()
        if not selected: return
        
        codigo = self.tabla.item(selected)['values'][0]
        if messagebox.askyesno("Confirmar", f"¿Eliminar el horario {codigo}?"):
            try:
                conn = db_config.conectar_firebird(self.current_sede)
                cursor = conn.cursor()
                cursor.execute('DELETE FROM "TB$HORARIOS" WHERE "HOR_CODIGO" = ?', (codigo,))
                conn.commit()
                conn.close()
                self.cargar_datos()
            except Exception as e:
                messagebox.showerror("Error", str(e))

def build(parent, app=None):
    return HorariosFrame(parent, app).pack(expand=True, fill='both')