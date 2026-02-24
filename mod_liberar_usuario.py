import threading
import customtkinter as ctk
from tkinter import ttk, messagebox
from db_config import conectar_firebird

def build(parent, app):
    frame = ctk.CTkFrame(parent, fg_color="transparent")
    frame.pack(fill="both", expand=True, padx=14, pady=14)
    
    usu_origen_var = ctk.StringVar()
    usu_destino_var = ctk.StringVar()
    
    # --- UI: ENCABEZADO ---
    ctk.CTkLabel(frame, text="Consola de Eliminación Forzada", font=("Segoe UI", 20, "bold")).pack(pady=(0,10))
    
    # --- PANEL DE CONTROL ---
    ctrl_panel = ctk.CTkFrame(frame, fg_color="#F1F5F9", corner_radius=10)
    ctrl_panel.pack(fill="x", pady=5, ipady=10)

    grid = ctk.CTkFrame(ctrl_panel, fg_color="transparent")
    grid.pack(pady=5)

    ctk.CTkLabel(grid, text="Usuario a BORRAR:").grid(row=0, column=0, padx=5)
    cmb_origen = ctk.CTkComboBox(grid, variable=usu_origen_var, width=160)
    cmb_origen.grid(row=0, column=1, padx=5)

    ctk.CTkLabel(grid, text="Reasignar TODO a:").grid(row=0, column=2, padx=5)
    cmb_destino = ctk.CTkComboBox(grid, variable=usu_destino_var, width=160)
    cmb_destino.grid(row=0, column=3, padx=5)

    # --- ÁREA DE LOGS (Aquí verás todo lo que pasa) ---
    ctk.CTkLabel(frame, text="Registro de Actividad:", font=("Segoe UI", 12, "bold")).pack(pady=(10,0), anchor="w")
    log_txt = ctk.CTkTextbox(frame, height=200, fg_color="#000000", text_color="#00FF00", font=("Consolas", 12))
    log_txt.pack(fill="both", expand=True, pady=5)

    def log(msg):
        log_txt.insert("end", f"> {msg}\n")
        log_txt.see("end")

    # --- BOTÓN PRINCIPAL ---
    def ejecutar_limpieza_total():
        origen = usu_origen_var.get().strip()
        destino = usu_destino_var.get().strip()
        sede = getattr(app, "current_sede", None)

        if not origen or not destino or origen == destino:
            messagebox.showwarning("Atención", "Seleccione usuarios válidos y diferentes.")
            return

        if not messagebox.askyesno("Confirmar Acción", f"¿Iniciar barrido total de '{origen}' hacia '{destino}'?"):
            return

        log_txt.delete("0.0", "end")
        log(f"Iniciando búsqueda de dependencias para: {origen}")

        def worker():
            try:
                conn = conectar_firebird(sede)
                cur = conn.cursor()
                
                # 1. Buscar todas las tablas con columnas de usuario
                cur.execute("""
                    SELECT DISTINCT TRIM(r.RDB$RELATION_NAME), TRIM(f.RDB$FIELD_NAME)
                    FROM RDB$RELATION_FIELDS f
                    JOIN RDB$RELATIONS r ON f.RDB$RELATION_NAME = r.RDB$RELATION_NAME
                    WHERE r.RDB$SYSTEM_FLAG = 0 AND r.RDB$VIEW_BLR IS NULL
                      AND (f.RDB$FIELD_NAME LIKE '%USU%' OR f.RDB$FIELD_NAME LIKE '%USER%')
                """)
                candidatos = cur.fetchall()
                log(f"Analizando {len(candidatos)} columnas potenciales en la BD...")

                exitos = 0
                errores = 0

                for tabla, col in candidatos:
                    try:
                        # Verificar si hay registros
                        cur.execute(f"SELECT COUNT(*) FROM {tabla} WHERE {col} = ?", [origen])
                        count = cur.fetchone()[0]
                        
                        if count > 0:
                            log(f"Tabla [{tabla}]: Encontrados {count} registros. Moviendo...")
                            cur.execute(f"UPDATE {tabla} SET {col} = ? WHERE {col} = ?", [destino, origen])
                            log(f"Tabla [{tabla}]: ¡ÉXITO! Registros reasignados.")
                            exitos += 1
                    except Exception as e_step:
                        log(f"Tabla [{tabla}]: ERROR -> {str(e_step)}")
                        errores += 1
                
                # 2. Intentar borrar el usuario
                log("--- FINALIZANDO BARRIDO ---")
                log(f"Tablas procesadas con éxito: {exitos}")
                log(f"Tablas con error: {errores}")
                log(f"Intentando eliminar usuario '{origen}' de TB$USUARIOS...")

                try:
                    cur.execute("DELETE FROM TB$USUARIOS WHERE USU_CODIGO = ?", [origen])
                    conn.commit()
                    log(">>> ¡USUARIO ELIMINADO EXITOSAMENTE DE LA BASE DE DATOS! <<<")
                    app.after(0, lambda: messagebox.showinfo("Éxito", f"El usuario {origen} fue borrado correctamente."))
                except Exception as e_final:
                    conn.rollback()
                    log(f"FALLLO FINAL: No se pudo borrar el usuario. Aún hay una restricción activa.")
                    log(f"Detalle técnico: {str(e_final)}")
                    app.after(0, lambda: messagebox.showerror("Error de Integridad", 
                        "El barrido terminó pero la BD aún no permite borrar el usuario. Revisa el Log para ver qué tabla falló."))

                conn.close()
            except Exception as e_global:
                app.after(0, lambda: messagebox.showerror("Error Global", str(e_global)))

        threading.Thread(target=worker, daemon=True).start()

    btn_exe = ctk.CTkButton(frame, text="🚀 EJECUTAR BARRIDO Y ELIMINAR", 
                           fg_color="#D32F2F", hover_color="#B71C1C", height=50,
                           font=("Segoe UI", 14, "bold"), command=ejecutar_limpieza_total)
    btn_exe.pack(pady=10, fill="x")

    # Cargar usuarios al inicio
    def cargar():
        try:
            conn = conectar_firebird(getattr(app, "current_sede", None))
            cur = conn.cursor()
            cur.execute("SELECT DISTINCT USU_CODIGO FROM TB$USUARIOS ORDER BY 1")
            res = [str(r[0]).strip() for r in cur.fetchall()]
            cmb_origen.configure(values=res)
            cmb_destino.configure(values=res)
            conn.close()
        except: pass
    
    cargar()
    return frame