import os
import threading
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
import pandas as pd
from openpyxl.styles import Alignment, Border, Side, Font, PatternFill

try:
    from tkcalendar import DateEntry
except ImportError:
    DateEntry = None

from db_config import conectar_firebird

def _err(title, exc):
    messagebox.showerror(title, f"Error: {exc}")

class ReporteDescuentosFrame(ctk.CTkFrame):
    def __init__(self, parent, app=None, **kwargs):
        super().__init__(parent, fg_color="#F3F4F6", **kwargs)
        self.app = app
        self.current_sede = getattr(app, "current_sede", "SEDE_DESCONOCIDA")
        self._desc_loading = False
        self.datos_detalle = []

        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_ui()
        
        # Carga inicial por defecto (Hoy)
        self.after(500, self._desc_apply_filters)

    def _build_ui(self):
        # -------- TOP BAR (Título y Botones de Acción) ----------
        top = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        top.grid(row=0, column=0, sticky="ew", padx=15, pady=15)
        
        ctk.CTkLabel(top, text=f"📊 Reporte de Descuentos - {self.current_sede}", 
                     font=("Inter", 20, "bold"), text_color="#1E293B").pack(side="left", padx=20, pady=15)

        self.btn_descarga = ctk.CTkButton(top, text="📥 Descargar Excel Pro", fg_color="#107C10", 
                                          hover_color="#0E630E", command=self.exportar_excel_profesional)
        self.btn_descarga.pack(side="right", padx=20)

        # -------- PANEL DE FILTROS (Calendarios) ----------
        filtros = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        filtros.grid(row=1, column=0, sticky="ew", padx=15, pady=(0, 15))

        ctk.CTkLabel(filtros, text="Desde:", font=("Inter", 12, "bold")).grid(row=0, column=0, padx=(20, 5), pady=15)
        self.cal_inicio = DateEntry(filtros, width=12, date_pattern='yyyy-mm-dd', background='darkblue')
        self.cal_inicio.grid(row=0, column=1, padx=5)

        ctk.CTkLabel(filtros, text="Hasta:", font=("Inter", 12, "bold")).grid(row=0, column=2, padx=(15, 5))
        self.cal_fin = DateEntry(filtros, width=12, date_pattern='yyyy-mm-dd', background='darkblue')
        self.cal_fin.grid(row=0, column=3, padx=5)

        self.btn_buscar = ctk.CTkButton(filtros, text="🔍 Aplicar Filtros", width=120, command=self._desc_apply_filters)
        self.btn_buscar.grid(row=0, column=4, padx=20)

        # -------- TABLAS (Detalle) ----------
        tabla_frame = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        tabla_frame.grid(row=2, column=0, sticky="nsew", padx=15, pady=(0, 15))
        tabla_frame.grid_rowconfigure(0, weight=1)
        tabla_frame.grid_columnconfigure(0, weight=1)

        self.cols_det = ["FECHA_LIQ", "TICKET", "CONVENIO", "VALOR", "USUARIO", "TARIFA", "FACTURA"]
        self.tree_desc_detalle = ttk.Treeview(tabla_frame, columns=self.cols_det, show="headings")
        
        for c in self.cols_det:
            self.tree_desc_detalle.heading(c, text=c)
            self.tree_desc_detalle.column(c, width=120, anchor="center")

        self.tree_desc_detalle.grid(row=0, column=0, sticky="nsew")
        vsb = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.tree_desc_detalle.yview)
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree_desc_detalle.configure(yscrollcommand=vsb.set)

        # -------- BARRA DE ESTADO ----------
        self.status_bar = ctk.CTkFrame(self, fg_color="#1E293B", height=35)
        self.status_bar.grid(row=3, column=0, sticky="ew")
        self.lbl_status = ctk.CTkLabel(self.status_bar, text="Listo", text_color="white", font=("Inter", 12, "bold"))
        self.lbl_status.pack(side="left", padx=20)

    def _desc_apply_filters(self):
        if self._desc_loading: return
        self._desc_loading = True
        self.btn_buscar.configure(text="⌛...")
        
        f_inicio = self.cal_inicio.get_date().strftime('%Y-%m-%d')
        f_fin = self.cal_fin.get_date().strftime('%Y-%m-%d')

        def worker():
            try:
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                
                sql = """
                    SELECT 
                        D.LDS_LIQ_FH_LIQUIDACION, L.LIQ_VEH_ID, D.LDS_COM_NOMBRE, 
                        D.LDS_VALOR, L.LIQ_SES_USUARIO, L.LIQ_TFA_NOMBRE, D.LDS_DOCUMENTO
                    FROM TB$LIQ_DESCUENTOS D
                    JOIN TB$LIQUIDACIONES L ON (L.LIQ_VEH_ID = D.LDS_LIQ_VEH_ID AND L.LIQ_FH_LIQUIDACION = D.LDS_LIQ_FH_LIQUIDACION)
                    WHERE CAST(D.LDS_LIQ_FH_LIQUIDACION AS DATE) BETWEEN ? AND ?
                    ORDER BY D.LDS_LIQ_FH_LIQUIDACION DESC
                """
                cur.execute(sql, [f_inicio, f_fin])
                self.datos_detalle = cur.fetchall()
                
                self.after(0, self._render_resultados)
                cur.close(); conn.close()
            except Exception as e:
                self.after(0, lambda: _err("Consulta Fallida", e))
            finally:
                self._desc_loading = False
                self.after(0, lambda: self.btn_buscar.configure(text="🔍 Aplicar Filtros"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_resultados(self):
        for i in self.tree_desc_detalle.get_children(): self.tree_desc_detalle.delete(i)
        total_monto = 0
        for r in self.datos_detalle:
            total_monto += float(r[3] or 0)
            valor_fmt = f"${float(r[3]):,.0f}" if r[3] else "$0"
            self.tree_desc_detalle.insert("", "end", values=(r[0], r[1], r[2], valor_fmt, r[4], r[5], r[6]))
        
        self.lbl_status.configure(text=f"📋 {len(self.datos_detalle)} descuentos encontrados  |  Total: ${total_monto:,.0f}")

    def exportar_excel_profesional(self):
        if not self.datos_detalle:
            messagebox.showwarning("Atención", "No hay datos para exportar.")
            return

        try:
            # 1. Ruta inteligente (E:\ si existe, sino C:\)
            disco = "E:\\" if os.path.exists("E:\\") else "C:\\"
            ahora = datetime.now()
            ruta_final = os.path.join(disco, "REPORTES", str(self.current_sede), str(ahora.year), ahora.strftime("%m"), ahora.strftime("%d"))
            
            if not os.path.exists(ruta_final): os.makedirs(ruta_final)
            
            path_archivo = os.path.join(ruta_final, f"Descuentos_{ahora.strftime('%H%M%S')}.xlsx")

            # 2. Crear Excel con Pandas
            df = pd.DataFrame(self.datos_detalle, columns=self.cols_det)
            with pd.ExcelWriter(path_archivo, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Descuentos')
                ws = writer.sheets['Descuentos']
                
                # Estilos
                azul_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                fuente_blanca = Font(color="FFFFFF", bold=True)
                borde_fino = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

                # Ajuste de columnas y formato
                for col_idx, col_name in enumerate(df.columns, 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.fill = azul_header
                    cell.font = fuente_blanca
                    cell.alignment = Alignment(horizontal="center")
                    
                    # Auto-ajuste de ancho
                    max_len = max(df[col_name].astype(str).map(len).max(), len(col_name)) + 5
                    ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = max_len

                for row in ws.iter_rows(min_row=1, max_row=len(self.datos_detalle)+1):
                    for cell in row:
                        cell.border = borde_fino
                        cell.alignment = Alignment(horizontal="center")

            messagebox.showinfo("Éxito", f"Excel guardado en:\n{path_archivo}")
            os.startfile(ruta_final)

        except Exception as e:
            _err("Error al Exportar", e)

# --- Funciones de compatibilidad para el Cargador ---
def build(parent, app=None, **kwargs):
    return ReporteDescuentosFrame(parent, app=app, **kwargs)

def open(app):
    parent = getattr(app, "content", app)
    fr = ReporteDescuentosFrame(parent, app=app)
    fr.grid(row=0, column=0, sticky="nsew")
    return fr

Frame = ReporteDescuentosFrame