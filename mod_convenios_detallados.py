import os
from datetime import datetime
import customtkinter as ctk
from tkinter import ttk, messagebox

# Exportación XLSX real
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

try:
    from db_config import conectar_firebird
except Exception:
    conectar_firebird = None


class mod_convenios_detallados(ctk.CTkFrame):
    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color="white", **kwargs)
        self.main_app = master
        self._conv_map = {}

        # Configuración de Layout
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._setup_header()
        self._setup_toolbar()
        self._setup_table()

        # Carga automática reforzada
        self.intentos_carga = 0
        self.after(500, self._intentar_inicio_automatico)

    def _get_sede_segura(self):
        """Busca la sede activa escalando en los niveles del dashboard."""
        obj = self.main_app
        for _ in range(3):
            sede = getattr(obj, "current_sede", None)
            if sede:
                return sede
            if hasattr(obj, "master"):
                obj = obj.master
            else:
                break
        return None

    def _intentar_inicio_automatico(self):
        """Verifica sede, carga lista de convenios y luego los datos."""
        sede = self._get_sede_segura()
        if sede:
            self._cargar_lista_convenios(sede)
            self._conv_load()
        elif self.intentos_carga < 5:
            self.intentos_carga += 1
            self.after(600, self._intentar_inicio_automatico)

    def _setup_header(self):
        header = ctk.CTkFrame(self, fg_color="white")
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 5))
        ctk.CTkLabel(
            header,
            text="Reporte de Convenios Detallados",
            text_color="#111111",
            font=("Inter", 20, "bold"),
        ).pack(side="left")

    def _setup_toolbar(self):
        toolbar = ctk.CTkFrame(self, fg_color="#F3F4F6", corner_radius=8)
        toolbar.grid(row=1, column=0, sticky="ew", padx=16, pady=5)

        # Filtros de Fecha
        ctk.CTkLabel(toolbar, text="Desde:", text_color="black").pack(
            side="left", padx=(10, 2), pady=10
        )
        self.ent_conv_fini = ctk.CTkEntry(toolbar, width=95)
        self.ent_conv_fini.pack(side="left", padx=5)

        ctk.CTkLabel(toolbar, text="Hasta:", text_color="black").pack(
            side="left", padx=(10, 2)
        )
        self.ent_conv_ffin = ctk.CTkEntry(toolbar, width=95)
        self.ent_conv_ffin.pack(side="left", padx=5)

        # Filtro de Convenio
        ctk.CTkLabel(toolbar, text="Convenio:", text_color="black").pack(
            side="left", padx=(10, 2)
        )
        self.cmb_conv = ctk.CTkComboBox(toolbar, width=180, values=["Todos"], state="readonly")
        self.cmb_conv.set("Todos")
        self.cmb_conv.pack(side="left", padx=5)

        hoy = datetime.now().strftime("%Y-%m-%d")
        self.ent_conv_fini.insert(0, hoy)
        self.ent_conv_ffin.insert(0, hoy)

        # Botones de Acción
        ctk.CTkButton(
            toolbar,
            text="Actualizar",
            fg_color="#2563EB",
            width=90,
            command=self._conv_load,
        ).pack(side="left", padx=10)

        ctk.CTkButton(
            toolbar,
            text="Exportar Excel",
            fg_color="#18A558",
            width=110,
            command=self._exportar_a_ruta_dinamica,
        ).pack(side="right", padx=10)

    def _setup_table(self):
        container = ctk.CTkFrame(self, fg_color="white")
        container.grid(row=2, column=0, sticky="nsew", padx=16, pady=10)
        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)

        columnas = (
            "FechaEntrada",
            "FechaSalida",
            "Ticket",
            "Convenio",
            "Monto",
            "Cajero",
            "Tarifa",
            "F.Liquidación",
        )
        self.tree_conv = ttk.Treeview(container, columns=columnas, show="headings")
        for c in columnas:
            self.tree_conv.heading(c, text=c)
            self.tree_conv.column(c, width=110, anchor="center")
        self.tree_conv.grid(row=0, column=0, sticky="nsew")

        vsb = ttk.Scrollbar(container, orient="vertical", command=self.tree_conv.yview)
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree_conv.configure(yscrollcommand=vsb.set)

    def _cargar_lista_convenios(self, sede):
        """Llena el ComboBox con los convenios de la base de datos."""
        if not conectar_firebird:
            return
        try:
            conn = conectar_firebird(sede)
            cur = conn.cursor()
            cur.execute(
                'SELECT DISTINCT "LDS_COM_CODIGO", "LDS_COM_NOMBRE" '
                'FROM "TB$LIQ_DESCUENTOS" WHERE "LDS_COM_CODIGO" IS NOT NULL'
            )
            rows = cur.fetchall()

            values = ["Todos"]
            self._conv_map = {}
            for cod, nom in rows:
                nombre = f"{cod.strip()} - {nom.strip()}"
                values.append(nombre)
                self._conv_map[nombre] = cod.strip()

            self.cmb_conv.configure(values=values)
            cur.close()
            conn.close()
        except Exception:
            pass

    def _conv_load(self):
        sede = self._get_sede_segura()
        if not sede or not conectar_firebird:
            return

        try:
            for it in self.tree_conv.get_children():
                self.tree_conv.delete(it)

            conn = conectar_firebird(sede)
            cur = conn.cursor()

            sql = """
                SELECT "LIQ_VEH_FH_ENTRADA", "LIQ_FH_HASTA", "LIQ_VEH_ID", "LDS_COM_NOMBRE",
                       "LDS_VALOR", "LIQ_SES_USUARIO", "LIQ_TFA_NOMBRE", "LDS_LIQ_FH_LIQUIDACION"
                FROM "TB$LIQUIDACIONES"
                INNER JOIN "TB$LIQ_DESCUENTOS" ON ("LIQ_VEH_ID" = "LDS_LIQ_VEH_ID")
                    AND ("LIQ_FH_LIQUIDACION" = "LDS_LIQ_FH_LIQUIDACION")
                WHERE "LIQ_FH_LIQUIDACION" BETWEEN ? AND ?
            """
            params = [
                f"{self.ent_conv_fini.get()} 00:00:00",
                f"{self.ent_conv_ffin.get()} 23:59:59",
            ]

            sel_conv = self.cmb_conv.get()
            if sel_conv != "Todos" and sel_conv in self._conv_map:
                sql += ' AND "LDS_COM_CODIGO" = ?'
                params.append(self._conv_map[sel_conv])

            sql += ' ORDER BY "LDS_LIQ_FH_LIQUIDACION" DESC'

            cur.execute(sql, params)
            for r in cur.fetchall():
                v = list(r)
                # Monto formateado como texto con $
                v[4] = f"${float(r[4] or 0):,.0f}"
                self.tree_conv.insert("", "end", values=v)

            cur.close()
            conn.close()

        except Exception as e:
            print(f"Error en carga: {e}")

    # -------------------- EXPORTACIÓN LOCAL XLSX (SIN DASHBOARD) --------------------
    def _export_tree_to_excel_local(self, tree: ttk.Treeview, filepath: str, sheet_name: str = "Convenios"):
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name

        headers = [tree.heading(col)["text"] for col in tree["columns"]]
        ws.append(headers)

        header_font = Font(bold=True)
        for col_idx, _ in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for item in tree.get_children():
            ws.append(list(tree.item(item, "values")))

        # Auto ancho columnas
        for col_idx, header in enumerate(headers, start=1):
            max_len = len(str(header))
            for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                val = row[0].value
                if val is None:
                    continue
                max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 2, 60)

        # Congelar encabezado y activar filtro
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        wb.save(filepath)

    def _exportar_a_ruta_dinamica(self):
        """Exporta a E:\\EQUIPARK\\AÑO\\MES\\DIA automáticamente."""
        try:
            if not os.path.exists(r"E:\\"):
                raise RuntimeError("El disco E: no está disponible.")

            ahora = datetime.now()
            ruta = os.path.join(r"E:\EQUIPARK", ahora.strftime("%Y"), ahora.strftime("%m"), ahora.strftime("%d"))
            os.makedirs(ruta, exist_ok=True)

            archivo = os.path.join(ruta, f"Reporte_Convenios_{ahora.strftime('%H-%M-%S')}.xlsx")

            # Exporta directamente (ya no depende del Dashboard)
            self._export_tree_to_excel_local(self.tree_conv, archivo, sheet_name="Convenios")

            messagebox.showinfo("Éxito", f"Reporte guardado en:\n{archivo}")

        except Exception as e:
            messagebox.showerror("Error", f"Verifique el disco E: o permisos.\n{e}")


# --- ESTA FUNCIÓN ES LA QUE EVITA EL ERROR DE LAS IMÁGENES ---
def build(container):
    """Punto de entrada para el cargador de módulos."""
    return mod_convenios_detallados(container)
