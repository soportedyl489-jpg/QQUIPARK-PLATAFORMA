import threading
import os
import customtkinter as ctk
from tkinter import ttk, messagebox
from datetime import datetime
import pandas as pd
from tkcalendar import DateEntry
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill

from db_config import conectar_firebird

def _err(title, exc):
    messagebox.showerror(title, f"Error: {exc}")

class LiquidacionesFrame(ctk.CTkFrame):
    def __init__(self, parent, app=None, **kwargs):
        super().__init__(parent, fg_color="#F3F4F6", **kwargs)
        self.app = app
        # Obtenemos el nombre de la sede/tienda desde el objeto app o un valor por defecto
        self.current_sede = getattr(app, "current_sede", "TIENDA_PRINCIPAL")
        self._liq_loading = False
        self.datos_crudos = []

        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_ui()
        
        # Configuración inicial de fechas (Hoy)
        hoy = datetime.now().strftime("%Y-%m-%d")
        self.liq_desde_var.set(hoy)
        self.liq_hasta_var.set(hoy)
        
        # Consulta automática al abrir el módulo
        self.after(500, self._liq_cargar_tabla)

    def _build_ui(self):
        # BARRA SUPERIOR
        top = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        top.grid(row=0, column=0, sticky="ew", padx=15, pady=15)
        
        ctk.CTkLabel(top, text=f"📊 Reporte Maestro - {self.current_sede}", 
                     font=("Inter", 20, "bold"), text_color="#1E293B").grid(row=0, column=0, padx=20, pady=10, sticky="w")

        ctrls = ctk.CTkFrame(top, fg_color="transparent")
        ctrls.grid(row=1, column=0, padx=15, pady=10, sticky="w")

        # Filtros
        ctk.CTkLabel(ctrls, text="Ticket:", font=("Inter", 12, "bold")).grid(row=0, column=0, padx=5)
        self.liq_veh_id_var = ctk.StringVar()
        ctk.CTkEntry(ctrls, textvariable=self.liq_veh_id_var, width=100).grid(row=0, column=1, padx=5)

        ctk.CTkLabel(ctrls, text="Desde:", font=("Inter", 12, "bold")).grid(row=0, column=2, padx=10)
        self.liq_desde_var = ctk.StringVar()
        DateEntry(ctrls, width=12, date_pattern='yyyy-mm-dd', textvariable=self.liq_desde_var).grid(row=0, column=3, padx=5)

        ctk.CTkLabel(ctrls, text="Hasta:", font=("Inter", 12, "bold")).grid(row=0, column=4, padx=10)
        self.liq_hasta_var = ctk.StringVar()
        DateEntry(ctrls, width=12, date_pattern='yyyy-mm-dd', textvariable=self.liq_hasta_var).grid(row=0, column=5, padx=5)

        self.btn_buscar = ctk.CTkButton(ctrls, text="Buscar", width=90, fg_color="#2563EB", command=self._liq_cargar_tabla)
        self.btn_buscar.grid(row=0, column=6, padx=10)

        self.btn_excel = ctk.CTkButton(ctrls, text="Descargar Excel", width=140, fg_color="#107C10", hover_color="#0E630E", command=self.exportar_excel_organizado)
        self.btn_excel.grid(row=0, column=7, padx=5)

        # TABLA DE VISTA PREVIA
        self.cols_vista = ["TICKET", "ENTRADA", "LIQUIDACIÓN", "TARIFA", "FACTURA", "VALOR", "CAJERO"]
        self.cols_sql = ["LIQ_VEH_ID", "LIQ_VEH_FH_ENTRADA", "LIQ_FH_LIQUIDACION", "LIQ_SES_USUARIO", 
                         "LIQ_SES_ESTACION", "LIQ_TFA_NOMBRE", "LIQ_FAC_NUMERO", "LIQ_VALOR_BRUTO", 
                         "LIQ_MULTA_PERDIDO", "LIQ_TIEMPO_EXTRA", "LIQ_EN_CONTINGENCIA"]

        tabla_frame = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        tabla_frame.grid(row=1, column=0, sticky="nsew", padx=15, pady=(0, 10))
        tabla_frame.grid_rowconfigure(0, weight=1)
        tabla_frame.grid_columnconfigure(0, weight=1)

        self.liq_tree = ttk.Treeview(tabla_frame, columns=self.cols_vista, show="headings")
        for c in self.cols_vista:
            self.liq_tree.heading(c, text=c)
            self.liq_tree.column(c, width=110, anchor="center")
        self.liq_tree.grid(row=0, column=0, sticky="nsew")

        # BARRA DE ESTADO
        self.status_bar = ctk.CTkFrame(self, fg_color="#1E293B", height=35)
        self.status_bar.grid(row=2, column=0, sticky="ew")
        self.liq_total_label = ctk.CTkLabel(self.status_bar, text="Listo", font=("Inter", 13, "bold"), text_color="white")
        self.liq_total_label.pack(side="left", padx=25)

    def _liq_cargar_tabla(self):
        if self._liq_loading: return
        self._liq_loading = True
        self.btn_buscar.configure(text="⌛...")
        veh_id = self.liq_veh_id_var.get().strip()
        f_desde = self.liq_desde_var.get()
        f_hasta = self.liq_hasta_var.get()

        def worker():
            try:
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                # SQL con comillas para manejar el símbolo $ de la tabla
                sql = f'SELECT {", ".join(self.cols_sql)} FROM "TB$LIQUIDACIONES" WHERE CAST(LIQ_FH_LIQUIDACION AS DATE) BETWEEN ? AND ?'
                params = [f_desde, f_hasta]
                if veh_id:
                    sql += " AND LIQ_VEH_ID = ?"
                    params.append(veh_id)
                sql += " ORDER BY LIQ_FH_LIQUIDACION DESC"
                cur.execute(sql, params)
                self.datos_crudos = cur.fetchall()
                self.after(0, self._render_resultados)
                cur.close(); conn.close()
            except Exception as e: self.after(0, lambda: _err("Error en Consulta", e))
            finally: 
                self._liq_loading = False
                self.after(0, lambda: self.btn_buscar.configure(text="Buscar"))
        threading.Thread(target=worker, daemon=True).start()

    def _render_resultados(self):
        for i in self.liq_tree.get_children(): self.liq_tree.delete(i)
        for row in self.datos_crudos:
            valor_fmt = f"${float(row[7]):,.0f}" if row[7] else "$0"
            self.liq_tree.insert("", "end", values=(row[0], row[1], row[2], row[5], row[6], valor_fmt, row[3]))
        self.liq_total_label.configure(text=f"📋 TOTAL REGISTROS: {len(self.datos_crudos)}")

    def exportar_excel_organizado(self):
        if not self.datos_crudos:
            messagebox.showwarning("Sin Datos", "No hay registros para exportar.")
            return

        try:
            # 1. Determinar Disco Destino (E si existe, si no C)
            disco = "E:\\" if os.path.exists("E:\\") else "C:\\"
            ahora = datetime.now()
            
            # 2. Estructura: REPORTES / SEDE / AÑO / MES(Número) / DIA
            mes_num = ahora.strftime("%m") # Formato 01, 02, etc.
            dia_num = ahora.strftime("%d")
            
            ruta_final = os.path.join(disco, "REPORTES", str(self.current_sede), str(ahora.year), mes_num, dia_num)
            
            if not os.path.exists(ruta_final):
                os.makedirs(ruta_final)

            # 3. Nombre del archivo (Hora-Min-Seg)
            filename = f"Liquidaciones_{ahora.strftime('%H%M%S')}.xlsx"
            path_archivo = os.path.join(ruta_final, filename)

            # 4. Procesar con Pandas
            df = pd.DataFrame(self.datos_crudos, columns=self.cols_sql)
            with pd.ExcelWriter(path_archivo, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Reporte')
                ws = writer.sheets['Reporte']
                
                # Estilos Profesionales
                borde_fino = Border(left=Side(style='thin'), right=Side(style='thin'), 
                                    top=Side(style='thin'), bottom=Side(style='thin'))
                header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                header_font = Font(color="FFFFFF", bold=True)

                # Aplicar Formato a Encabezados y Auto-Ajustar Columnas
                for col_idx, col_name in enumerate(df.columns, 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center")
                    
                    # Cálculo de ancho automático
                    max_len = max(df[col_name].astype(str).map(len).max(), len(col_name)) + 4
                    ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = max_len

                # Aplicar Bordes y Centrado a todo el contenido
                for row in ws.iter_rows(min_row=1, max_row=len(self.datos_crudos)+1):
                    for cell in row:
                        cell.border = borde_fino
                        cell.alignment = Alignment(horizontal="center")

            messagebox.showinfo("Éxito", f"Reporte guardado en:\n{path_archivo}")
            os.startfile(ruta_final) # Abrir la carpeta contenedora

        except Exception as e:
            _err("Error al guardar archivo", e)

class Frame(LiquidacionesFrame): pass