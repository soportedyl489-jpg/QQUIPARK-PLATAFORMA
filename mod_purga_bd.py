# === INICIO DEL CÓDIGO COMPLETO mod_purga_bd.py ===
"""
mod_purga_bd.py

Módulo para PURGA de tablas de la base de datos por rango de fechas.
Aquí se ELIMINAN registros de la tabla seleccionada para liberar espacio.

Funciones:
- Combobox de tablas (todas las tablas de usuario).
- Opción "TODAS LAS TABLAS" para purga global (excepto tablas excluidas).
- Combobox de columna de fecha (DATE/TIMESTAMP) de la tabla.
- Opción "TODAS LAS COLUMNAS" para usar la primera columna fecha y ver todas las columnas.
- Rango de fechas (DateEntry).
- Botón "Actualizar": muestra registros de ese rango en un Treeview.
- Resalta en el calendario los días que tienen registros.
- Botón "Purgar BD (rango)": hace DELETE definitivo sobre la tabla/rango.
- LOG en Excel con los registros eliminados (EQUIPARK SAS, cabecera, filtros, etc.).
- Restaurar registros desde Excel.
- Botones de BACKUP y RESTORE (compactar) de la BD con gbak.
"""

import threading
from datetime import datetime, date, timedelta

import customtkinter as ctk
from tkinter import messagebox
from tkinter import ttk

from tkcalendar import DateEntry

from db_config import conectar_firebird

import os
import subprocess
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from tkinter import filedialog

# =====================================================================
#  CONFIGURACIONES GENERALES
# =====================================================================

# Nombre de la empresa para los reportes de purga
EMPRESA_NOMBRE = "EQUIPARK SAS"

# Tablas que NUNCA se purgan cuando se elige "TODAS LAS TABLAS"
EXCLUDE_TABLES = ["TB$USUARIOS"]  # Ajustar si la tabla de usuarios tiene otro nombre

# Configuración de rutas para BACKUP y RESTORE de la BD.
# IMPORTANTE: Ajustar estas rutas antes de usar los botones de backup/restore.
FIREBIRD_GBAK = r"C:\Firebird\bin\gbak.exe"              # Ruta real a gbak.exe
FIREBIRD_BACKUP_PATH = r"C:\Firebird\Data\EvoPARK.FDB"  # <-- AJUSTAR
FIREBIRD_RESTORED_DB_PATH = r"C:\Firebird\Data\Equipark.FDB"  # <-- AJUSTAR
FIREBIRD_USER = "SYSDBA"         # <-- AJUSTAR
FIREBIRD_PASSWORD = "2ACCESS4"  # <-- AJUSTAR


def _err(title, exc):
    """Muestra un error en messagebox y consola."""
    msg = f"{exc.__class__.__name__}: {exc}"
    try:
        messagebox.showerror(title, msg)
    except Exception:
        print(f"[ERROR][{title}] {msg}")


class PurgaBDMixin:
    """
    Mixin que muestra una pantalla para purgar tablas de la BD por rango de fechas.
    Se asume que la clase principal tiene:
    - self.current_sede para saber a qué BD conectarse.
    - self como ventana CTk que permite usar 'after', etc.
    """

    # ------------------------------------------------------------------
    #  UI PRINCIPAL
    # ------------------------------------------------------------------
    def _open_mod_purga_bd(self):
        """Pantalla principal de purga de BD."""
        try:
            if hasattr(self, "content") and self.content.winfo_exists():
                self.content.destroy()

            self.content = ctk.CTkFrame(self, fg_color="white")
            self.content.grid(row=0, column=1, sticky="nsew", pady=(78, 0))
            self.content.grid_rowconfigure(2, weight=1)
            self.content.grid_columnconfigure(0, weight=1)

            # ---------- TÍTULO ----------
            top = ctk.CTkFrame(self.content, fg_color="white")
            top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 4))

            ctk.CTkLabel(
                top,
                text="Purga de Base de Datos (eliminar registros por rango de fechas)",
                text_color="#111111",
                font=("Inter", 18, "bold"),
            ).pack(side="left", padx=(6, 12), pady=4)

            # ---------- CUERPO ----------
            body = ctk.CTkFrame(self.content, fg_color="#F9FAFB", corner_radius=10)
            body.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
            body.grid_columnconfigure(0, weight=1)
            body.grid_columnconfigure(1, weight=1)
            body.grid_rowconfigure(3, weight=1)

            # ---- Selección de tabla ----
            ctk.CTkLabel(
                body,
                text="Tabla a purgar:",
                text_color="#111111",
                font=("Inter", 13, "bold"),
            ).grid(row=0, column=0, padx=10, pady=(14, 4), sticky="w")

            self.purga_tabla_var = ctk.StringVar(value="")
            self.purga_tabla_combo = ctk.CTkComboBox(
                body,
                variable=self.purga_tabla_var,
                values=[""],
                width=260,
                state="readonly",
                command=lambda _: self._purga_bd_on_tabla_change(),
            )
            self.purga_tabla_combo.grid(
                row=0, column=1, padx=(0, 10), pady=(14, 4), sticky="w"
            )

            # ---- Selección de columna fecha ----
            ctk.CTkLabel(
                body,
                text="Columna de fecha (WHERE entre fechas):",
                text_color="#111111",
                font=("Inter", 13, "bold"),
            ).grid(row=1, column=0, padx=10, pady=4, sticky="w")

            self.purga_campo_fecha_var = ctk.StringVar(value="")
            self.purga_campo_fecha_combo = ctk.CTkComboBox(
                body,
                variable=self.purga_campo_fecha_var,
                values=[""],
                width=260,
                state="readonly",
            )
            self.purga_campo_fecha_combo.grid(
                row=1, column=1, padx=(0, 10), pady=4, sticky="w"
            )

            # Columna de fecha por defecto (para opción "TODAS LAS COLUMNAS")
            self.purga_campo_fecha_default = ""

            # ---------- Filtros de fecha ----------
            fechas = ctk.CTkFrame(body, fg_color="#F9FAFB")
            fechas.grid(row=2, column=0, columnspan=2,
                        sticky="w", padx=10, pady=(8, 4))

            ctk.CTkLabel(
                fechas,
                text="Fecha inicial:",
                text_color="#111111",
                font=("Inter", 12),
            ).grid(row=0, column=0, padx=(0, 4), pady=4, sticky="w")

            self.purga_fecha_ini = DateEntry(
                fechas,
                date_pattern="dd/mm/yyyy",
                width=12,
            )
            self.purga_fecha_ini.grid(row=0, column=1,
                                      padx=(0, 16), pady=4, sticky="w")

            ctk.CTkLabel(
                fechas,
                text="Fecha final:",
                text_color="#111111",
                font=("Inter", 12),
            ).grid(row=0, column=2, padx=(0, 4), pady=4, sticky="w")

            self.purga_fecha_fin = DateEntry(
                fechas,
                date_pattern="dd/mm/yyyy",
                width=12,
            )
            self.purga_fecha_fin.grid(row=0, column=3,
                                      padx=(0, 16), pady=4, sticky="w")

            btn_hoy = ctk.CTkButton(
                fechas,
                text="Hoy",
                fg_color="#E5E7EB",
                hover_color="#D1D5DB",
                text_color="#111111",
                command=self._purga_bd_set_hoy,
            )
            btn_hoy.grid(row=0, column=4, padx=(0, 10), pady=4, sticky="w")

            btn_actualizar = ctk.CTkButton(
                fechas,
                text="Actualizar",
                fg_color="#2563EB",
                hover_color="#1D4ED8",
                text_color="white",
                command=self._purga_bd_actualizar,
            )
            btn_actualizar.grid(row=0, column=5,
                                padx=(0, 10), pady=4, sticky="w")

            btn_purgar = ctk.CTkButton(
                fechas,
                text="Purgar BD (rango)",
                fg_color="#DC2626",
                hover_color="#B91C1C",
                text_color="white",
                command=self._purga_bd_confirmar,
            )
            btn_purgar.grid(row=0, column=6,
                            padx=(0, 10), pady=4, sticky="w")

            btn_restaurar = ctk.CTkButton(
                fechas,
                text="Restaurar desde Excel",
                fg_color="#16A34A",
                hover_color="#15803D",
                text_color="white",
                command=self._purga_bd_restaurar_desde_excel,
            )
            btn_restaurar.grid(row=0, column=7,
                               padx=(0, 10), pady=4, sticky="w")

            # Botones de BACKUP/RESTORE de BD
            btn_backup_bd = ctk.CTkButton(
                fechas,
                text="Backup BD",
                fg_color="#0EA5E9",
                hover_color="#0284C7",
                text_color="white",
                command=self._purga_bd_backup_bd,
            )
            btn_backup_bd.grid(row=1, column=5,
                               padx=(0, 10), pady=(4, 4), sticky="w")

            btn_restore_bd = ctk.CTkButton(
                fechas,
                text="Restore BD (compactar)",
                fg_color="#4B5563",
                hover_color="#374151",
                text_color="white",
                command=self._purga_bd_restore_bd,
            )
            btn_restore_bd.grid(row=1, column=6,
                                padx=(0, 10), pady=(4, 4), sticky="w")

            # ---------- Tabla de resultados ----------
            tabla_frame = ctk.CTkFrame(body, fg_color="#F3F4F6")
            tabla_frame.grid(row=3, column=0, columnspan=2,
                             padx=10, pady=(8, 4), sticky="nsew")
            tabla_frame.grid_columnconfigure(0, weight=1)
            tabla_frame.grid_rowconfigure(0, weight=1)

            self.purga_tree = ttk.Treeview(
                tabla_frame,
                columns=[],
                show="headings",
                height=12,
            )
            vsb = ttk.Scrollbar(
                tabla_frame, orient="vertical", command=self.purga_tree.yview
            )
            hsb = ttk.Scrollbar(
                tabla_frame, orient="horizontal", command=self.purga_tree.xview
            )
            self.purga_tree.configure(
                yscrollcommand=vsb.set,
                xscrollcommand=hsb.set,
            )
            self.purga_tree.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")

            # ---------- Área de mensajes / progreso ----------
            self.purga_info_label = ctk.CTkLabel(
                body,
                text=(
                    "Seleccione una tabla, una columna de fecha y un rango de fechas.\n"
                    "Use 'Actualizar' para ver registros; 'Purgar BD (rango)' "
                    "para ELIMINAR definitivamente esos registros."
                ),
                text_color="#444444",
                font=("Inter", 11),
                justify="left",
                anchor="nw",
            )
            self.purga_info_label.grid(
                row=4, column=0, columnspan=2,
                padx=10, pady=(8, 4), sticky="nsew"
            )

            self.purga_progress = ctk.CTkProgressBar(
                body, height=10, progress_color="#16A34A"
            )
            self.purga_progress.grid(
                row=5, column=0, columnspan=2,
                padx=10, pady=(4, 10), sticky="ew"
            )
            self.purga_progress.set(0)

            # Cargar tablas al abrir
            self._purga_bd_cargar_tablas()

        except Exception as e:
            _err("Purga BD", e)

    # ------------------------------------------------------------------
    #  AUXILIARES UI
    # ------------------------------------------------------------------
    def _purga_bd_set_hoy(self):
        """Coloca la fecha de hoy en ambos DateEntry."""
        try:
            hoy = datetime.now()
            for widget in (self.purga_fecha_ini, self.purga_fecha_fin):
                widget.set_date(hoy)
        except Exception as e:
            _err("Purga BD — hoy", e)

    def _purga_bd_cargar_tablas(self):
        """Obtiene la lista de tablas de usuario desde el diccionario de Firebird."""
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            # Tablas de usuario (no vistas, no system)
            sql = """
                SELECT TRIM(RDB$RELATION_NAME)
                FROM RDB$RELATIONS
                WHERE RDB$SYSTEM_FLAG = 0
                  AND (RDB$VIEW_BLR IS NULL OR RDB$VIEW_BLR = '')
                ORDER BY 1
            """
            cur.execute(sql)
            tablas = [row[0] for row in cur.fetchall()]

            cur.close()
            conn.close()

            # Excluir tablas protegidas (por ejemplo, usuarios)
            tablas_filtradas = [
                t for t in tablas
                if t not in EXCLUDE_TABLES
            ]

            if not tablas_filtradas:
                self.purga_tabla_combo.configure(values=[""])
                self.purga_tabla_var.set("")
                self.purga_info_label.configure(
                    text="No se encontraron tablas de usuario en la base de datos."
                )
                return

            # Agregamos la opción global
            valores_combo = ["TODAS LAS TABLAS"] + tablas_filtradas

            self.purga_tabla_combo.configure(values=valores_combo)
            self.purga_tabla_var.set(tablas_filtradas[0])  # por defecto, la primera tabla real
            self._purga_bd_on_tabla_change()

        except Exception as e:
            _err("Purga BD — cargar tablas", e)

    # ------------------------------------------------------------------
    #  CUANDO CAMBIA LA TABLA
    # ------------------------------------------------------------------
    def _purga_bd_on_tabla_change(self):
        """
        Cuando cambia la tabla:
        - Si es una tabla concreta: carga columnas DATE/TIMESTAMP y 'TODAS LAS COLUMNAS'.
        - Si es 'TODAS LAS TABLAS': se indica que la fecha se tomará automáticamente
          por cada tabla (primer campo DATE/TIMESTAMP).
        """
        try:
            tabla = (self.purga_tabla_var.get() or "").strip()
            if not tabla:
                return

            # Caso especial: purgar TODAS LAS TABLAS
            if tabla == "TODAS LAS TABLAS":
                self.purga_campo_fecha_default = ""
                self.purga_campo_fecha_combo.configure(
                    values=["FECHA AUTOMÁTICA POR TABLA"]
                )
                self.purga_campo_fecha_var.set("FECHA AUTOMÁTICA POR TABLA")
                self.purga_info_label.configure(
                    text=(
                        "Modo: PURGA GLOBAL.\n"
                        "- Se purgarán TODAS LAS TABLAS de usuario (excepto las excluidas).\n"
                        "- En cada tabla se usará automáticamente la PRIMERA columna DATE/TIMESTAMP.\n"
                        "- El rango de fechas es el que seleccione en los filtros."
                    )
                )
                return

            # Modo normal: una sola tabla
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            sql = """
                SELECT TRIM(RF.RDB$FIELD_NAME)
                FROM RDB$RELATION_FIELDS RF
                JOIN RDB$FIELDS F
                  ON RF.RDB$FIELD_SOURCE = F.RDB$FIELD_NAME
                WHERE TRIM(RF.RDB$RELATION_NAME) = ?
                  AND F.RDB$FIELD_TYPE IN (12, 35) -- DATE o TIMESTAMP
                ORDER BY RF.RDB$FIELD_POSITION
            """
            cur.execute(sql, (tabla,))
            campos = [row[0] for row in cur.fetchall()]

            cur.close()
            conn.close()

            if not campos:
                self.purga_campo_fecha_combo.configure(values=[""])
                self.purga_campo_fecha_var.set("")
                self.purga_campo_fecha_default = ""
                self.purga_info_label.configure(
                    text=(
                        f"La tabla {tabla} no tiene columnas DATE/TIMESTAMP.\n"
                        "No se puede purgar por rango de fechas."
                    )
                )
                return

            # Guardar primera columna fecha como por defecto (para 'TODAS LAS COLUMNAS')
            self.purga_campo_fecha_default = campos[0]

            valores_combo = ["TODAS LAS COLUMNAS"] + campos

            self.purga_campo_fecha_combo.configure(values=valores_combo)
            self.purga_campo_fecha_var.set("TODAS LAS COLUMNAS")
            self.purga_info_label.configure(
                text=(
                    "Modo: PURGA POR TABLA.\n"
                    "Seleccione una tabla, una columna de fecha y un rango de fechas.\n"
                    "Puede elegir 'TODAS LAS COLUMNAS' para usar la columna de fecha "
                    "por defecto y mostrar todas las columnas en el listado."
                )
            )

        except Exception as e:
            _err("Purga BD — columnas fecha", e)

    # ------------------------------------------------------------------
    #  MOSTRAR REGISTROS Y MARCAR CALENDARIO
    # ------------------------------------------------------------------
    def _purga_bd_actualizar(self):
        """Carga registros de la tabla/fecha seleccionada y marca días en el calendario."""
        try:
            tabla = (self.purga_tabla_var.get() or "").strip()
            campo_sel = (self.purga_campo_fecha_var.get() or "").strip()
            if not tabla:
                messagebox.showinfo("Purga BD", "Seleccione una tabla.")
                return
            if tabla == "TODAS LAS TABLAS":
                messagebox.showinfo(
                    "Purga BD",
                    "En modo 'TODAS LAS TABLAS' no se muestra vista previa.\n"
                    "Use la purga directamente.",
                )
                return
            if not campo_sel:
                messagebox.showinfo(
                    "Purga BD",
                    "Seleccione una columna de fecha antes de actualizar.",
                )
                return

            fi = self.purga_fecha_ini.get_date()
            ff = self.purga_fecha_fin.get_date()
            if fi is None or ff is None:
                messagebox.showinfo("Purga BD", "Seleccione fecha inicial y fecha final.")
                return
            if fi > ff:
                messagebox.showwarning(
                    "Purga BD",
                    "La fecha inicial no puede ser mayor que la fecha final.",
                )
                return

            ff_incl = ff + timedelta(days=1)  # incluir todo el día final

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            # Obtener todas las columnas de la tabla (para mostrarlas en el Treeview)
            sql_cols = """
                SELECT TRIM(RF.RDB$FIELD_NAME)
                FROM RDB$RELATION_FIELDS RF
                WHERE TRIM(RF.RDB$RELATION_NAME) = ?
                ORDER BY RF.RDB$FIELD_POSITION
            """
            cur.execute(sql_cols, (tabla,))
            columnas = [row[0] for row in cur.fetchall()]

            if not columnas:
                cur.close()
                conn.close()
                self.purga_info_label.configure(
                    text=f"No se pudieron obtener columnas de la tabla {tabla}."
                )
                return

            cols_sql = ", ".join(f'"{c}"' for c in columnas)

            # Resolver qué columna de fecha se usará realmente en el WHERE
            if campo_sel == "TODAS LAS COLUMNAS":
                campo_fecha = (self.purga_campo_fecha_default or "").strip()
                if not campo_fecha:
                    cur.close()
                    conn.close()
                    messagebox.showinfo(
                        "Purga BD",
                        "La tabla seleccionada no tiene columnas DATE/TIMESTAMP.\n"
                        "No se puede aplicar el filtro por rango de fechas.",
                    )
                    return
            else:
                campo_fecha = campo_sel

            # Consultar registros (limitamos a FIRST 500 para no matar la UI)
            sql_sel = (
                f'SELECT FIRST 500 {cols_sql} '
                f'FROM "{tabla}" '
                f'WHERE "{campo_fecha}" >= ? AND "{campo_fecha}" < ? '
                f'ORDER BY "{campo_fecha}"'
            )
            cur.execute(sql_sel, (fi, ff_incl))
            filas = cur.fetchall()

            # Limpiar Treeview y configurar columnas
            self.purga_tree.delete(*self.purga_tree.get_children())
            self.purga_tree["columns"] = columnas
            for c in columnas:
                self.purga_tree.heading(c, text=c)
                self.purga_tree.column(c, width=120, anchor="w")

            fechas_con_registros = set()
            try:
                idx_fecha = columnas.index(campo_fecha)
            except ValueError:
                idx_fecha = None

            for row in filas:
                valores = []
                for val in row:
                    if isinstance(val, datetime):
                        valores.append(val.strftime("%Y-%m-%d %H:%M:%S"))
                    elif isinstance(val, date):
                        valores.append(val.strftime("%Y-%m-%d"))
                    else:
                        valores.append("" if val is None else str(val))
                self.purga_tree.insert("", "end", values=valores)

                if idx_fecha is not None:
                    v = row[idx_fecha]
                    if isinstance(v, datetime):
                        fechas_con_registros.add(v.date())
                    elif isinstance(v, date):
                        fechas_con_registros.add(v)

            cur.close()
            conn.close()

            # Marcar días en calendarios
            self._purga_bd_marcar_calendario(fechas_con_registros)

            total_mostrados = len(filas)
            info_txt = (
                f"Tabla: {tabla}  |  Columna fecha usada: {campo_fecha}"
            )
            if campo_sel == "TODAS LAS COLUMNAS":
                info_txt += " (selección: TODAS LAS COLUMNAS)\n"
            else:
                info_txt += "\n"
            info_txt += (
                f"Rango: {fi:%Y-%m-%d} a {ff:%Y-%m-%d}\n"
                f"Registros mostrados: {total_mostrados} (máximo 500)."
            )
            self.purga_info_label.configure(text=info_txt)

        except Exception as e:
            _err("Purga BD — actualizar", e)

    def _purga_bd_marcar_calendario(self, fechas):
        """Colorea los días con registros en los calendarios de los DateEntry."""
        try:
            if not fechas:
                return

            for entry in (self.purga_fecha_ini, self.purga_fecha_fin):
                cal = getattr(entry, "calendar", None) or getattr(
                    entry, "_calendar", None
                )
                if not cal:
                    continue
                try:
                    cal.calevent_remove(tag="has_data")
                except Exception:
                    try:
                        cal.calevent_remove("all")
                    except Exception:
                        pass

                for d in fechas:
                    try:
                        cal.calevent_create(d, "registros", "has_data")
                    except Exception:
                        continue

                try:
                    cal.tag_config("has_data",
                                   background="#F97316",
                                   foreground="black")
                except Exception:
                    pass

        except Exception as e:
            _err("Purga BD — marcar calendario", e)

    # ------------------------------------------------------------------
    #  LÓGICA DE PURGA Y LOG EXCEL
    # ------------------------------------------------------------------
    def _purga_bd_log_excel_detallado(self, tabla, campo_fecha, fi, ff, columnas, filas):
        """
        Crea un archivo Excel con TODOS los registros eliminados,
        listo para poder ser reimportado a la BD.
        - Encabezado con datos de la purga en las primeras filas.
        - Hoja DATOS_PURGADOS: encabezado rojo, filtros, bordes, auto-ajuste.
        - Hoja RESUMEN: información de la purga.
        """
        try:
            carpeta = "logs_purga"
            if not os.path.exists(carpeta):
                os.makedirs(carpeta)

            ahora = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
            filename = f"PURGA_{tabla}_{ahora}.xlsx"
            filepath = os.path.join(carpeta, filename)

            wb = Workbook()
            ws_datos = wb.active
            ws_datos.title = "DATOS_PURGADOS"

            thin_border = Border(
                left=Side(border_style="thin", color="000000"),
                right=Side(border_style="thin", color="000000"),
                top=Side(border_style="thin", color="000000"),
                bottom=Side(border_style="thin", color="000000"),
            )

            # ==============================
            #  RESUMEN ARRIBA DE LA TABLA
            # ==============================
            empresa = EMPRESA_NOMBRE

            resumen = [
                ["Empresa", empresa],
                ["Tabla", tabla],
                ["Columna fecha utilizada", campo_fecha],
                ["Fecha inicial", fi.strftime("%Y-%m-%d")],
                ["Fecha final", ff.strftime("%Y-%m-%d")],
                ["Registros eliminados", len(filas)],
                ["Fecha y hora del proceso", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ]

            for fila in resumen:
                ws_datos.append(fila)

            # Fila en blanco antes del encabezado de la tabla
            ws_datos.append([])

            # ==============================
            #  ENCABEZADO DE LA TABLA
            # ==============================
            ws_datos.append(list(columnas))
            header_row = ws_datos.max_row

            for col_idx in range(1, len(columnas) + 1):
                cell = ws_datos.cell(row=header_row, column=col_idx)
                cell.fill = PatternFill(start_color="CC0000", end_color="CC0000", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = thin_border

            # ==============================
            #          DATOS
            # ==============================
            for fila in filas:
                valores = []
                for valor in fila:
                    if isinstance(valor, datetime):
                        valores.append(valor.strftime("%Y-%m-%d %H:%M:%S"))
                    elif isinstance(valor, date):
                        valores.append(valor.strftime("%Y-%m-%d"))
                    else:
                        valores.append("" if valor is None else str(valor))
                ws_datos.append(valores)

            # Bordes a todo (resumen + encabezado + datos)
            for row in ws_datos.iter_rows(
                min_row=1,
                max_row=ws_datos.max_row,
                min_col=1,
                max_col=len(columnas),
            ):
                for cell in row:
                    cell.border = thin_border

            # Autofiltro sólo en la tabla de datos
            ultima_col = get_column_letter(len(columnas))
            ws_datos.auto_filter.ref = f"A{header_row}:{ultima_col}{ws_datos.max_row}"

            # Auto ancho de columnas
            for col_cells in ws_datos.columns:
                max_length = 0
                col_letter = col_cells[0].column_letter
                for cell in col_cells:
                    val = str(cell.value) if cell.value is not None else ""
                    if len(val) > max_length:
                        max_length = len(val)
                ws_datos.column_dimensions[col_letter].width = max_length + 2

            # Hoja resumen aparte
            ws_res = wb.create_sheet("RESUMEN")
            ws_res.append(["Empresa", empresa])
            ws_res.append(["Tabla", tabla])
            ws_res.append(["Columna fecha utilizada", campo_fecha])
            ws_res.append(["Fecha inicial", fi.strftime("%Y-%m-%d")])
            ws_res.append(["Fecha final", ff.strftime("%Y-%m-%d")])
            ws_res.append(["Registros eliminados", len(filas)])
            ws_res.append(["Fecha y hora del proceso", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])

            wb.save(filepath)
            print(f"[LOG PURGA] Archivo creado: {filepath}")

        except Exception as e:
            print(f"[ERROR LOG PURGA] No se pudo crear el Excel de log: {e}")

    def _purga_bd_restaurar_desde_excel(self):
        """
        Permite seleccionar un archivo Excel de log (DATOS_PURGADOS)
        y reinsertar TODOS los registros en la tabla seleccionada.
        """
        try:
            tabla = (self.purga_tabla_var.get() or "").strip()
            if not tabla or tabla == "TODAS LAS TABLAS":
                messagebox.showinfo(
                    "Restaurar purga",
                    "Seleccione primero una tabla específica en el combo (no 'TODAS LAS TABLAS').",
                )
                return

            filepath = filedialog.askopenfilename(
                title="Seleccione archivo de LOG de purga",
                filetypes=[("Archivos Excel", "*.xlsx")],
            )
            if not filepath:
                return

            wb = load_workbook(filepath, data_only=True)
            if "DATOS_PURGADOS" in wb.sheetnames:
                ws = wb["DATOS_PURGADOS"]
            else:
                ws = wb.active

            header_row = 9  # según formato que generamos en el log

            columnas = []
            for cell in ws[header_row]:
                if cell.value is None:
                    break
                columnas.append(str(cell.value).strip())

            if not columnas:
                messagebox.showerror("Restaurar purga", "El archivo no tiene encabezado de columnas válido.")
                return

            filas_datos = []
            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                if all(v is None for v in row):
                    continue
                filas_datos.append(list(row[:len(columnas)]))

            if not filas_datos:
                messagebox.showinfo("Restaurar purga", "El archivo no contiene registros para restaurar.")
                return

            if not messagebox.askyesno(
                "Confirmar restauración",
                (
                    f"Tabla destino: {tabla}\n"
                    f"Archivo: {filepath}\n"
                    f"Columnas: {', '.join(columnas)}\n"
                    f"Registros a insertar: {len(filas_datos)}\n\n"
                    "Se intentarán INSERTAR todos estos registros en la tabla.\n"
                    "Si ya existen claves duplicadas u otras restricciones,\n"
                    "podrían generarse errores en algunos registros.\n\n"
                    "¿Desea continuar?"
                ),
            ):
                return

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            campos_sql = ", ".join(f'"{c}"' for c in columnas)
            placeholders = ", ".join("?" for _ in columnas)
            sql_insert = f'INSERT INTO "{tabla}" ({campos_sql}) VALUES ({placeholders})'

            insertados = 0
            errores = 0

            for fila in filas_datos:
                try:
                    params = list(fila[:len(columnas)])
                    cur.execute(sql_insert, params)
                    insertados += 1
                except Exception as e:
                    errores += 1
                    print(f"[ERROR RESTAURAR] Fila no insertada: {fila}  -> {e}")

            conn.commit()
            cur.close()
            conn.close()

            messagebox.showinfo(
                "Restaurar purga",
                (
                    f"Proceso de restauración finalizado.\n\n"
                    f"Tabla: {tabla}\n"
                    f"Archivo: {filepath}\n"
                    f"Registros leídos: {len(filas_datos)}\n"
                    f"Insertados OK: {insertados}\n"
                    f"Con error: {errores}"
                ),
            )

        except Exception as e:
            _err("Restaurar purga", e)

    # ------------------------------------------------------------------
    #  CONFIRMAR PURGA
    # ------------------------------------------------------------------
    def _purga_bd_confirmar(self):
        """Valida datos y lanza la purga en un hilo."""
        try:
            tabla_sel = (self.purga_tabla_var.get() or "").strip()
            campo_sel = (self.purga_campo_fecha_var.get() or "").strip()

            if not tabla_sel:
                messagebox.showinfo("Purga BD", "Seleccione una tabla.")
                return

            fi = self.purga_fecha_ini.get_date()
            ff = self.purga_fecha_fin.get_date()
            if fi is None or ff is None:
                messagebox.showinfo(
                    "Purga BD",
                    "Seleccione fecha inicial y fecha final.",
                )
                return

            if fi > ff:
                messagebox.showwarning(
                    "Purga BD",
                    "La fecha inicial no puede ser mayor que la fecha final.",
                )
                return

            fi_txt = fi.strftime("%Y-%m-%d")
            ff_txt = ff.strftime("%Y-%m-%d")

            # --------------------------------------------------
            # CASO 1: PURGA GLOBAL (TODAS LAS TABLAS)
            # --------------------------------------------------
            if tabla_sel == "TODAS LAS TABLAS":
                texto = (
                    "Modo: PURGA GLOBAL.\n\n"
                    f"Rango de fechas (incl.): {fi_txt}  a  {ff_txt}\n\n"
                    "- Se purgarán TODAS LAS TABLAS de usuario (excepto las excluidas).\n"
                    "- En cada tabla se usará la PRIMERA columna DATE/TIMESTAMP.\n"
                    "- Se generará un archivo Excel de LOG por cada tabla purgada.\n\n"
                    "Esta acción NO se puede deshacer.\n\n"
                    "¿Desea continuar?"
                )
                if not messagebox.askyesno("Confirmar purga global", texto):
                    return

                hilo = threading.Thread(
                    target=self._purga_bd_worker_todas,
                    args=(fi, ff),
                    daemon=True,
                )
                hilo.start()
                return

            # --------------------------------------------------
            # CASO 2: PURGA DE UNA SOLA TABLA
            # --------------------------------------------------
            if not campo_sel:
                messagebox.showinfo(
                    "Purga BD",
                    "Seleccione una columna de fecha antes de purgar.",
                )
                return

            # Resolver columna de fecha REAL a usar en el DELETE
            if campo_sel == "TODAS LAS COLUMNAS":
                campo_fecha = (self.purga_campo_fecha_default or "").strip()
                if not campo_fecha:
                    messagebox.showinfo(
                        "Purga BD",
                        "La tabla seleccionada no tiene columnas DATE/TIMESTAMP.\n"
                        "No se puede purgar por rango de fechas.",
                    )
                    return
            else:
                campo_fecha = campo_sel

            # Mensaje de confirmación
            if not messagebox.askyesno(
                "Confirmar purga",
                (
                    f"Tabla: {tabla_sel}\n"
                    f"Columna fecha seleccionada: {campo_sel}\n"
                    f"Columna fecha usada en SQL: {campo_fecha}\n"
                    f"Rango (incl.): {fi_txt}  a  {ff_txt}\n\n"
                    "Se ELIMINARÁN definitivamente los registros que estén en ese rango.\n"
                    "Esta acción no se puede deshacer.\n\n"
                    "¿Desea continuar?"
                ),
            ):
                return

            # Lanzar hilo usando la columna de fecha REAL (campo_fecha)
            hilo = threading.Thread(
                target=self._purga_bd_worker,
                args=(tabla_sel, campo_fecha, fi, ff),
                daemon=True,
            )
            hilo.start()

        except Exception as e:
            _err("Purga BD — confirmar", e)

    def _purga_bd_notificar_fin(self, tabla, campo_fecha, fi, ff, total):
        """Actualiza UI y muestra mensaje al finalizar la purga."""
        try:
            self.purga_progress.set(1.0)
            self.purga_info_label.configure(
                text=(
                    f"Purga finalizada.\n"
                    f"Se eliminaron {total} registro(s) de la tabla {tabla} "
                    f"con {campo_fecha} entre {fi:%Y-%m-%d} y {ff:%Y-%m-%d}."
                )
            )

            # Recargar datos
            if tabla != "TODAS LAS TABLAS":
                self._purga_bd_actualizar()

            msg = (
                "Fecha purgada.\n\n"
                f"Tabla: {tabla}\n"
                f"Columna fecha: {campo_fecha}\n"
                f"Rango: {fi:%Y-%m-%d} a {ff:%Y-%m-%d}\n"
                f"Registros eliminados: {total}"
            )
            messagebox.showinfo("Purga BD", msg)

        except Exception as e:
            _err("Purga BD — notificar fin", e)

    def _purga_bd_worker(self, tabla, campo_fecha, fi, ff):
        """Ejecuta la purga real en la BD (en un hilo en segundo plano), guardando log detallado en Excel."""
        conn = None
        try:
            self.purga_progress.set(0)
            self.purga_info_label.configure(
                text=(
                    f"Conectando a la base de datos para purgar tabla {tabla}...\n"
                    "Por favor espere."
                )
            )

            ff_incl = ff + timedelta(days=1)

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            sql_cols = """
                SELECT TRIM(RF.RDB$FIELD_NAME)
                FROM RDB$RELATION_FIELDS RF
                WHERE TRIM(RF.RDB$RELATION_NAME) = ?
                ORDER BY RF.RDB$FIELD_POSITION
            """
            cur.execute(sql_cols, (tabla,))
            columnas = [row[0] for row in cur.fetchall()]

            if not columnas:
                cur.close()
                conn.close()
                self.purga_progress.set(0)
                self.purga_info_label.configure(
                    text=f"No se pudieron obtener columnas de la tabla {tabla}."
                )
                return

            cols_sql = ", ".join(f'"{c}"' for c in columnas)

            sql_sel_log = (
                f'SELECT {cols_sql} '
                f'FROM "{tabla}" '
                f'WHERE "{campo_fecha}" >= ? AND "{campo_fecha}" < ?'
            )
            cur.execute(sql_sel_log, (fi, ff_incl))
            filas_eliminadas = cur.fetchall()
            total = len(filas_eliminadas)

            if total == 0:
                cur.close()
                conn.close()
                self.purga_progress.set(0)
                self.purga_info_label.configure(
                    text=(
                        f"No se encontraron registros en {tabla} con {campo_fecha} "
                        f"entre {fi:%Y-%m-%d} y {ff:%Y-%m-%d}."
                    )
                )
                return

            self.purga_info_label.configure(
                text=(
                    f"Se eliminarán {total} registro(s) de la tabla {tabla}.\n"
                    "Ejecutando purga..."
                )
            )
            self.purga_progress.set(0.1)

            sql_delete = (
                f'DELETE FROM "{tabla}" '
                f'WHERE "{campo_fecha}" >= ? AND "{campo_fecha}" < ?'
            )
            cur.execute(sql_delete, (fi, ff_incl))
            conn.commit()

            cur.close()
            conn.close()
            conn = None

            try:
                self._purga_bd_log_excel_detallado(
                    tabla, campo_fecha, fi, ff, columnas, filas_eliminadas
                )
            except Exception as e:
                _err("Purga BD — log Excel", e)

            try:
                self.after(
                    0,
                    lambda: self._purga_bd_notificar_fin(
                        tabla, campo_fecha, fi, ff, total
                    ),
                )
            except Exception:
                self._purga_bd_notificar_fin(tabla, campo_fecha, fi, ff, total)

        except Exception as e:
            _err("Purga BD — ejecutar", e)
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    def _purga_bd_worker_todas(self, fi, ff):
        """
        Purga TODAS LAS TABLAS de usuario (excepto EXCLUDE_TABLES)
        usando, en cada tabla, la PRIMERA columna DATE/TIMESTAMP
        como campo de filtro por fecha.
        Genera un Excel de LOG por cada tabla con registros eliminados.
        """
        conn = None
        try:
            self.purga_progress.set(0)
            self.purga_info_label.configure(
                text=(
                    "Iniciando purga GLOBAL de todas las tablas...\n"
                    "Por favor espere."
                )
            )

            ff_incl = ff + timedelta(days=1)

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            # Obtener todas las tablas de usuario
            sql_tablas = """
                SELECT TRIM(RDB$RELATION_NAME)
                FROM RDB$RELATIONS
                WHERE RDB$SYSTEM_FLAG = 0
                  AND (RDB$VIEW_BLR IS NULL OR RDB$VIEW_BLR = '')
                ORDER BY 1
            """
            cur.execute(sql_tablas)
            tablas_all = [row[0] for row in cur.fetchall()]

            # Filtrar excluidas
            tablas = [t for t in tablas_all if t not in EXCLUDE_TABLES]

            total_global = 0
            tablas_purgadas = []
            errores = []

            for idx, tabla in enumerate(tablas, start=1):
                try:
                    # 1) Buscar PRIMERA columna DATE/TIMESTAMP
                    sql_fecha = """
                        SELECT TRIM(RF.RDB$FIELD_NAME)
                        FROM RDB$RELATION_FIELDS RF
                        JOIN RDB$FIELDS F
                          ON RF.RDB$FIELD_SOURCE = F.RDB$FIELD_NAME
                        WHERE TRIM(RF.RDB$RELATION_NAME) = ?
                          AND F.RDB$FIELD_TYPE IN (12, 35)
                        ORDER BY RF.RDB$FIELD_POSITION
                    """
                    cur.execute(sql_fecha, (tabla,))
                    row_fecha = cur.fetchone()
                    if not row_fecha:
                        # Esta tabla no tiene columna fecha -> se salta
                        continue
                    campo_fecha = row_fecha[0]

                    # 2) Obtener todas las columnas de la tabla
                    sql_cols = """
                        SELECT TRIM(RF.RDB$FIELD_NAME)
                        FROM RDB$RELATION_FIELDS RF
                        WHERE TRIM(RF.RDB$RELATION_NAME) = ?
                        ORDER BY RF.RDB$FIELD_POSITION
                    """
                    cur.execute(sql_cols, (tabla,))
                    columnas = [r[0] for r in cur.fetchall()]
                    if not columnas:
                        continue

                    cols_sql = ", ".join(f'"{c}"' for c in columnas)

                    # 3) Seleccionar registros a eliminar (para log)
                    sql_sel = (
                        f'SELECT {cols_sql} '
                        f'FROM "{tabla}" '
                        f'WHERE "{campo_fecha}" >= ? AND "{campo_fecha}" < ?'
                    )
                    cur.execute(sql_sel, (fi, ff_incl))
                    filas = cur.fetchall()
                    if not filas:
                        continue

                    total = len(filas)

                    # 4) DELETE real
                    sql_del = (
                        f'DELETE FROM "{tabla}" '
                        f'WHERE "{campo_fecha}" >= ? AND "{campo_fecha}" < ?'
                    )
                    cur.execute(sql_del, (fi, ff_incl))
                    conn.commit()

                    total_global += total
                    tablas_purgadas.append((tabla, campo_fecha, total))

                    # 5) Log Excel por cada tabla
                    try:
                        self._purga_bd_log_excel_detallado(
                            tabla, campo_fecha, fi, ff, columnas, filas
                        )
                    except Exception as e_log:
                        errores.append(f"Log tabla {tabla}: {e_log}")

                    # Actualizar progreso aproximado
                    self.purga_progress.set(idx / max(len(tablas), 1))

                except Exception as e_tabla:
                    errores.append(f"Tabla {tabla}: {e_tabla}")
                    continue

            cur.close()
            conn.close()
            conn = None

            def _fin():
                txt = (
                    "Purga GLOBAL finalizada.\n\n"
                    f"Tablas procesadas: {len(tablas)} (excluidas: {', '.join(EXCLUDE_TABLES) or 'ninguna'})\n"
                    f"Tablas con registros eliminados: {len(tablas_purgadas)}\n"
                    f"Registros totales eliminados: {total_global}\n"
                )
                if errores:
                    txt += "\nSe produjeron algunos errores (ver consola para más detalle)."

                self.purga_info_label.configure(text=txt)
                messagebox.showinfo("Purga BD — todas las tablas", txt)

            try:
                self.after(0, _fin)
            except Exception:
                _fin()

        except Exception as e:
            _err("Purga BD — ejecutar (todas las tablas)", e)
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    # ------------------------------------------------------------------
    #  BACKUP Y RESTORE DE LA BASE DE DATOS (GBAK)
    # ------------------------------------------------------------------
    def _purga_bd_backup_bd(self):
        """
        Ejecuta un BACKUP de la base de datos usando gbak.
        Toma la BD ACTUAL desde conectar_firebird(self.current_sede),
        sin usar FIREBIRD_DB_PATH.
        """
        try:
            if not os.path.exists(FIREBIRD_GBAK):
                messagebox.showerror(
                    "Backup BD",
                    f"No se encontró gbak en la ruta configurada:\n{FIREBIRD_GBAK}\n\n"
                    "Ajuste la ruta FIREBIRD_GBAK en mod_purga_bd.py antes de continuar."
                )
                return

            # Abrimos conexión para obtener el DSN/ruta real de la BD actual
            conn = conectar_firebird(self.current_sede)
            if not conn:
                messagebox.showerror(
                    "Backup BD",
                    "No se pudo conectar a la base de datos actual.\n"
                    "Revise la configuración de conexión."
                )
                return

            db_dsn = getattr(conn, "dsn", None) \
                     or getattr(conn, "database_name", None) \
                     or getattr(conn, "database", None)

            conn.close()

            if not db_dsn:
                messagebox.showerror(
                    "Backup BD",
                    "No se pudo determinar la ruta/DSN de la base de datos actual.\n"
                    "Revise el driver de Firebird o ajuste manualmente el comando de gbak."
                )
                return

            if not messagebox.askyesno(
                "Backup BD",
                (
                    "Se realizará un BACKUP de la base de datos ACTUAL.\n\n"
                    f"gbak:   {FIREBIRD_GBAK}\n"
                    f"Origen (DSN): {db_dsn}\n"
                    f"Backup: {FIREBIRD_BACKUP_PATH}\n\n"
                    "Durante el backup, la base debe tener la menor actividad posible.\n\n"
                    "¿Desea continuar?"
                ),
            ):
                return

            # IMPORTANTE: opciones ANTES de origen/destino
            cmd = [
                FIREBIRD_GBAK,
                "-b",
                "-g",
                "-user", FIREBIRD_USER,
                "-password", FIREBIRD_PASSWORD,
                db_dsn,                # origen
                FIREBIRD_BACKUP_PATH,  # destino
            ]

            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
            )

            if proc.returncode != 0:
                messagebox.showerror(
                    "Backup BD",
                    f"Error al ejecutar gbak (código {proc.returncode}).\n\n"
                    f"STDOUT:\n{proc.stdout}\n\nSTDERR:\n{proc.stderr}"
                )
                return

            messagebox.showinfo(
                "Backup BD",
                (
                    "Backup finalizado correctamente.\n\n"
                    f"Archivo generado:\n{FIREBIRD_BACKUP_PATH}"
                ),
            )

        except Exception as e:
            _err("Backup BD", e)

    def _purga_bd_restore_bd(self):
        """
        Ejecuta un RESTORE de la base de datos desde el backup usando gbak.
        NO sobrescribe la base actual, sino que crea un archivo FDB nuevo
        en FIREBIRD_RESTORED_DB_PATH, el cual deberá configurarse luego
        en el sistema para usarlo como base de datos compactada.
        """
        try:
            if not os.path.exists(FIREBIRD_GBAK):
                messagebox.showerror(
                    "Restore BD",
                    f"No se encontró gbak en la ruta configurada:\n{FIREBIRD_GBAK}\n\n"
                    "Ajuste la ruta FIREBIRD_GBAK en mod_purga_bd.py antes de continuar."
                )
                return

            if not os.path.exists(FIREBIRD_BACKUP_PATH):
                messagebox.showerror(
                    "Restore BD",
                    f"No se encontró el archivo de backup:\n{FIREBIRD_BACKUP_PATH}\n\n"
                    "Genere primero un backup antes de intentar el restore."
                )
                return

            if not messagebox.askyesno(
                "Restore BD (compactar)",
                (
                    "Se realizará un RESTORE de la base de datos desde el backup.\n\n"
                    f"gbak:    {FIREBIRD_GBAK}\n"
                    f"Backup:  {FIREBIRD_BACKUP_PATH}\n"
                    f"Destino: {FIREBIRD_RESTORED_DB_PATH}\n\n"
                    "Esto creará una NUEVA base de datos compactada, pero su sistema\n"
                    "seguirá apuntando a la base actual hasta que cambie la ruta\n"
                    "en la configuración de conexión.\n\n"
                    "Asegúrese de que NADIE esté usando el backup ni el archivo destino.\n\n"
                    "¿Desea continuar?"
                ),
            ):
                return

            cmd = [
                FIREBIRD_GBAK,
                "-c",
                "-user", FIREBIRD_USER,
                "-password", FIREBIRD_PASSWORD,
                FIREBIRD_BACKUP_PATH,
                FIREBIRD_RESTORED_DB_PATH,
                "-page_size", "8192",
            ]

            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
            )

            if proc.returncode != 0:
                messagebox.showerror(
                    "Restore BD",
                    f"Error al ejecutar gbak (código {proc.returncode}).\n\n"
                    f"STDOUT:\n{proc.stdout}\n\nSTDERR:\n{proc.stderr}"
                )
                return

            messagebox.showinfo(
                "Restore BD",
                (
                    "Restore finalizado correctamente.\n\n"
                    f"Base de datos compactada creada en:\n{FIREBIRD_RESTORED_DB_PATH}\n\n"
                    "Ahora puede apuntar su sistema a este archivo para usar la BD compactada."
                ),
            )

        except Exception as e:
            _err("Restore BD", e)


# === FIN DEL CÓDIGO COMPLETO mod_purga_bd.py ===
