import os
import threading
import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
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

class ConsolidadoDiarioFrame(ctk.CTkFrame):
    def __init__(self, parent, app=None, **kwargs):
        super().__init__(parent, fg_color="#F3F4F6", **kwargs)
        self.app = app
        self.current_sede = getattr(app, "current_sede", "local")
        self._loading = False
        self.datos_crudos = []

        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_ui()
        self.after(500, self._cargar_datos)

    def _build_ui(self):
        # --- TOP BAR ---
        top = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        top.grid(row=0, column=0, sticky="ew", padx=15, pady=15)
        
        ctk.CTkLabel(top, text="📊 Consolidado Diario de Caja", 
                     font=("Segoe UI", 20, "bold"), text_color="#1E293B").pack(side="left", padx=20, pady=15)

        self.btn_excel = ctk.CTkButton(top, text="📥 Descargar Excel Pro", fg_color="#107C10", 
                                        hover_color="#0E630E", command=self.exportar_excel_organizado)
        self.btn_excel.pack(side="right", padx=20)

        # --- FILTROS ---
        filtros = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        filtros.grid(row=1, column=0, sticky="ew", padx=15, pady=(0, 15))

        ctk.CTkLabel(filtros, text="Fecha del Reporte:", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, padx=(20, 5), pady=15)
        
        self.cal = DateEntry(filtros, width=12, date_pattern='yyyy-mm-dd', background='darkblue', foreground='white')
        self.cal.grid(row=0, column=1, padx=5)

        self.btn_query = ctk.CTkButton(filtros, text="🔍 Consultar", width=100, command=self._cargar_datos)
        self.btn_query.grid(row=0, column=2, padx=20)

        # --- TABLA ---
        tabla_frame = ctk.CTkFrame(self, fg_color="white", corner_radius=12)
        tabla_frame.grid(row=2, column=0, sticky="nsew", padx=15, pady=(0, 10))
        tabla_frame.grid_rowconfigure(0, weight=1)
        tabla_frame.grid_columnconfigure(0, weight=1)

        self.cols = ["ESTACION", "USUARIO", "NOMBRE", "TRANSACC.", "FACTURAS", "RECAUDO", "BASE", "MANUAL", "PERDIDO", "CANCEL."]
        
        self.tree = ttk.Treeview(tabla_frame, columns=self.cols, show="headings")
        for c in self.cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=100, anchor="center")

        self.tree.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        vsb = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.tree.yview)
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=vsb.set)

        # --- BARRA DE ESTADO ---
        self.status_bar = ctk.CTkFrame(self, fg_color="#1E293B", height=35)
        self.status_bar.grid(row=3, column=0, sticky="ew")
        self.lbl_total = ctk.CTkLabel(self.status_bar, text="Listo", font=("Segoe UI", 13, "bold"), text_color="white")
        self.lbl_total.pack(side="left", padx=25)

    def _cargar_datos(self):
        if self._loading: return
        self._loading = True
        self.btn_query.configure(text="⌛...")
        fecha_str = self.cal.get_date().strftime('%Y-%m-%d')
        
        for i in self.tree.get_children(): self.tree.delete(i)

        def worker():
            try:
                conn = conectar_firebird(self.current_sede)
                cur = conn.cursor()
                sql = """
                SELECT 
                    S.SES_ESTACION, S.SES_USUARIO, U.USU_NOMBRE, 
                    (SELECT COUNT(*) FROM TB$CAJA C WHERE C.CAJ_SES_USUARIO=S.SES_USUARIO AND C.CAJ_SES_ESTACION=S.SES_ESTACION AND C.CAJ_SES_FH_INICIO=S.SES_FH_INICIO) as TRANS,
                    (SELECT COUNT(*) FROM TB$FACTURAS F WHERE F.FAC_SES_USUARIO=S.SES_USUARIO AND F.FAC_SES_ESTACION=S.SES_ESTACION AND F.FAC_SES_FH_INICIO=S.SES_FH_INICIO) as FACS,
                    (SELECT SUM(CAJ_VALOR) FROM TB$CAJA C2 WHERE C2.CAJ_SES_USUARIO=S.SES_USUARIO AND C2.CAJ_SES_ESTACION=S.SES_ESTACION AND C2.CAJ_SES_FH_INICIO=S.SES_FH_INICIO AND C2.CAJ_TIPO_MOVIMIENTO='P') as RECAUDO,
                    (SELECT SUM(CAJ_VALOR) FROM TB$CAJA C3 WHERE C3.CAJ_SES_USUARIO=S.SES_USUARIO AND C3.CAJ_SES_ESTACION=S.SES_ESTACION AND C3.CAJ_SES_FH_INICIO=S.SES_FH_INICIO AND C3.CAJ_TIPO_MOVIMIENTO='B') as BASE,
                    (SELECT COUNT(*) FROM TB$LIQUIDACIONES L WHERE L.LIQ_SES_USUARIO=S.SES_USUARIO AND L.LIQ_SES_ESTACION=S.SES_ESTACION AND L.LIQ_SES_FH_INICIO=S.SES_FH_INICIO AND L.LIQ_TIPO='Manual') as MANUAL,
                    (SELECT COUNT(*) FROM TB$LIQUIDACIONES L2 WHERE L2.LIQ_SES_USUARIO=S.SES_USUARIO AND L2.LIQ_SES_ESTACION=S.SES_ESTACION AND L2.LIQ_SES_FH_INICIO=S.SES_FH_INICIO AND L2.LIQ_TIPO='Perdido') as PERDIDO,
                    S.SES_LIQ_CANCELADAS
                FROM TB$SESIONES S
                JOIN TB$USUARIOS U ON S.SES_USUARIO = U.USU_CODIGO
                WHERE CAST(S.SES_FE_INICIO AS DATE) = ?
                ORDER BY S.SES_ESTACION, S.SES_USUARIO
                """
                cur.execute(sql, [fecha_str])
                self.datos_crudos = cur.fetchall()
                self.after(0, self._render_resultados)
                conn.close()
            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Error SQL", f"{e}"))
            finally:
                self._loading = False
                self.after(0, lambda: self.btn_query.configure(text="🔍 Consultar"))

        threading.Thread(target=worker, daemon=True).start()

    def _render_resultados(self):
        for r in self.datos_crudos:
            vals = list(r)
            vals[5] = f"${float(r[5] or 0):,.0f}" 
            vals[6] = f"${float(r[6] or 0):,.0f}"
            self.tree.insert("", "end", values=vals)
        self.lbl_total.configure(text=f"✅ {len(self.datos_crudos)} REGISTROS EN EL CONSOLIDADO")

    def exportar_excel_organizado(self):
        if not self.datos_crudos:
            messagebox.showwarning("Sin datos", "Realice una consulta primero.")
            return
        try:
            disco = "E:\\" if os.path.exists("E:\\") else "C:\\"
            ahora = datetime.now()
            ruta_final = os.path.join(disco, "REPORTES", str(self.current_sede), str(ahora.year), ahora.strftime("%m"), ahora.strftime("%d"))
            
            if not os.path.exists(ruta_final): os.makedirs(ruta_final)
            
            # Nombre del archivo actualizado
            nombre_archivo = f"ConsolidadoDiario_{ahora.strftime('%Y%m%d_%H%M%S')}.xlsx"
            path_completo = os.path.join(ruta_final, nombre_archivo)

            df = pd.DataFrame(self.datos_crudos, columns=self.cols)
            with pd.ExcelWriter(path_completo, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Consolidado Diario')
                ws = writer.sheets['Consolidado Diario']
                
                header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                header_font = Font(color="FFFFFF", bold=True)
                thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

                for col_idx, col_name in enumerate(df.columns, 1):
                    cell = ws.cell(row=1, column=col_idx)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center")
                    
                    max_len = max(df[col_name].astype(str).map(len).max(), len(col_name)) + 4
                    ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = max_len

                for row in ws.iter_rows(min_row=1, max_row=len(df)+1):
                    for cell in row:
                        cell.border = thin_border
                        cell.alignment = Alignment(horizontal="center")
                        if cell.column in [6, 7] and cell.row > 1:
                            cell.number_format = '"$"#,##0'

            messagebox.showinfo("Éxito", f"Reporte guardado en:\n{path_completo}")
            os.startfile(ruta_final)
        except Exception as e:
            _err("Error al exportar Excel", e)

def build(parent, app=None, **kwargs):
    return ConsolidadoDiarioFrame(parent, app=app, **kwargs)

def open(app):
    parent = getattr(app, "content", app)
    fr = ConsolidadoDiarioFrame(parent, app=app)
    fr.grid(row=0, column=0, sticky="nsew")
    return fr

Frame = ConsolidadoDiarioFrame