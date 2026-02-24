# mensuales_module.py
# Módulo de Mensuales (VIP / No VIP)
import csv
from datetime import datetime, date
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

try:
    from tkcalendar import DateEntry
except Exception:
    DateEntry = None

# Intentar importar pandas para la carga masiva
try:
    import pandas as pd
except Exception:
    pd = None

import fdb
from db_config import conectar_firebird

# Intentamos tomar el nombre de la tabla desde db_config; si no existe, usar default
try:
    from db_config import TABLA_MENSUALES
except Exception:
    TABLA_MENSUALES = "TB$MENSUALES"  # ajusta si tu tabla real es otra

TXT_DK = "#111111"
TXT_MD = "#444444"
ACCENT = "#18A558"
ACCENT_HOVER = "#1CCF6F"


def _err(title, exc):
    msg = f"{exc.__class__.__name__}: {exc}"
    try:
        sc = getattr(exc, "sqlcode", None)
        if sc is not None:
            msg += f"\nSQLCODE: {sc}"
    except Exception:
        pass
    messagebox.showerror(title, msg)


class MensualesModule(ctk.CTkToplevel):
    """
    Ventana flotante para administrar MENSUALES (VIP / No VIP)
    Se integra al dashboard llamando: MensualesModule(master, current_sede="SEDE", user_code="USR")
    """
    def __init__(self, master, current_sede: str, user_code: str):
        super().__init__(master)
        self.title("Mensuales — VIP / No VIP")
        self.geometry("1100x660")
        self.minsize(980, 580)
        self.configure(fg_color="white")
        self.current_sede = current_sede
        self.user_code = user_code

        # Layout
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_top()
        self._build_filters()
        self._build_table()

        self._set_today()
        self._apply_filters()

    # ---------------- UI ----------------
    def _build_top(self):
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 4))
        top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            top,
            text="Mensuales — Registros",
            text_color=TXT_DK,
            font=("Inter", 20, "bold")
        ).grid(row=0, column=0, sticky="w", padx=6, pady=2)

        btns = ctk.CTkFrame(top, fg_color="white")
        btns.grid(row=0, column=1, sticky="e")

        # 🔹 Botón Importar Masivo (reemplaza al Exportar CSV en la barra)
        ctk.CTkButton(
            btns,
            text="Importar Masivo",
            fg_color="#0077CC",
            hover_color="#3399FF",
            text_color="white",
            command=self._carga_masiva
        ).pack(side="right", padx=6)

        # Botón Refrescar
        ctk.CTkButton(
            btns,
            text="Refrescar",
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            text_color="white",
            command=self._apply_filters
        ).pack(side="right", padx=6)

        # (Si quieres volver a mostrar Exportar CSV en la barra, se podría añadir aquí de nuevo)

    def _build_filters(self):
        f = ctk.CTkFrame(self, fg_color="white")
        f.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 8))
        for i in range(10):
            f.grid_columnconfigure(i, weight=0)
        f.grid_columnconfigure(9, weight=1)

        # Tipo (VIP/Mensuales)
        ctk.CTkLabel(f, text="Tipo:", text_color=TXT_DK).grid(
            row=0, column=0, padx=(6, 6), pady=6, sticky="w"
        )
        self.tipo_var = ctk.StringVar(value="Todos")
        ctk.CTkComboBox(
            f,
            values=["Todos", "Solo VIP", "Solo Mensuales"],
            variable=self.tipo_var,
            width=180
        ).grid(row=0, column=1, padx=(0, 12), pady=6, sticky="w")

        # Texto libre (placa, nombre, documento)
        ctk.CTkLabel(f, text="Buscar:", text_color=TXT_DK).grid(
            row=0, column=2, padx=(6, 6), pady=6, sticky="w"
        )
        self.search_var = ctk.StringVar(value="")
        ctk.CTkEntry(
            f,
            textvariable=self.search_var,
            width=240
        ).grid(row=0, column=3, padx=(0, 12), pady=6, sticky="w")

        # Fechas (opcionales)
        if DateEntry is None:
            ctk.CTkLabel(
                f,
                text="tkcalendar no instalado (pip install tkcalendar) — filtros de fecha opcionales",
                text_color="#a94442"
            ).grid(row=0, column=4, padx=(6, 6), pady=6, sticky="w")
            self.cal_desde = None
            self.cal_hasta = None
        else:
            ctk.CTkLabel(f, text="Desde:", text_color=TXT_DK).grid(
                row=0, column=4, padx=(6, 6), pady=6, sticky="w"
            )
            self.cal_desde = DateEntry(f, width=12, date_pattern='dd/mm/yyyy')
            self.cal_desde.grid(row=0, column=5, padx=(0, 12), pady=6, sticky="w")

            ctk.CTkLabel(f, text="Hasta:", text_color=TXT_DK).grid(
                row=0, column=6, padx=(6, 6), pady=6, sticky="w"
            )
            self.cal_hasta = DateEntry(f, width=12, date_pattern='dd/mm/yyyy')
            self.cal_hasta.grid(row=0, column=7, padx=(0, 12), pady=6, sticky="w")

            ctk.CTkButton(
                f,
                text="Hoy",
                fg_color="#DFE6EB",
                hover_color="#CBD5DC",
                text_color=TXT_DK,
                command=self._set_today
            ).grid(row=0, column=8, padx=(0, 8), pady=6, sticky="w")

        ctk.CTkButton(
            f,
            text="Aplicar Filtros 🔎",
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            text_color="white",
            command=self._apply_filters
        ).grid(row=0, column=9, padx=(6, 0), pady=6, sticky="e")

        self.info_label = ctk.CTkLabel(
            self,
            text="",
            text_color=TXT_MD,
            font=("Inter", 12)
        )
        self.info_label.grid(row=3, column=0, padx=16, pady=(0, 8), sticky="w")

    def _build_table(self):
        frm = ctk.CTkFrame(self, fg_color="white")
        frm.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 12))
        frm.grid_rowconfigure(0, weight=1)
        frm.grid_columnconfigure(0, weight=1)

        columnas = (
            'MEN_ID', 'MEN_NOMBRE', 'MEN_PLACA', 'MEN_PLACA2',
            'MEN_VIP', 'MEN_DESDE', 'MEN_HASTA', 'MEN_VALOR',
            'MEN_TELEFONO', 'MEN_DOCUMENTO', 'MEN_EMAIL'
        )
        self.tree = ttk.Treeview(frm, columns=columnas, show='headings')
        width_map = {
            'MEN_ID': 110, 'MEN_NOMBRE': 180, 'MEN_PLACA': 110, 'MEN_PLACA2': 110,
            'MEN_VIP': 80, 'MEN_DESDE': 170, 'MEN_HASTA': 170, 'MEN_VALOR': 120,
            'MEN_TELEFONO': 130, 'MEN_DOCUMENTO': 150, 'MEN_EMAIL': 220
        }
        for c in columnas:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=width_map.get(c, 120), anchor="center")

        vsb = ttk.Scrollbar(frm, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frm, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

    # ---------------- LÓGICA ----------------
    def _set_today(self):
        if self.cal_desde and self.cal_hasta:
            hoy = date.today()
            try:
                self.cal_desde.set_date(hoy)
                self.cal_hasta.set_date(hoy)
            except Exception:
                pass

    def _apply_filters(self):
        try:
            # limpiar tabla
            for it in self.tree.get_children():
                self.tree.delete(it)

            # Armar WHERE
            where = []
            params = []

            # Filtro VIP / No VIP
            tipo = self.tipo_var.get()
            if tipo == "Solo VIP":
                where.append("COALESCE(MEN_VIP,'N') = 'S'")
            elif tipo == "Solo Mensuales":
                where.append("COALESCE(MEN_VIP,'N') = 'N'")

            # Texto libre (placa, nombre, documento)
            q = (self.search_var.get() or "").strip()
            if q:
                like = f"%{q.upper()}%"
                where.append(
                    "(UPPER(COALESCE(MEN_PLACA,'')) LIKE ? "
                    "OR UPPER(COALESCE(MEN_NOMBRE,'')) LIKE ? "
                    "OR UPPER(COALESCE(MEN_DOCUMENTO,'')) LIKE ?)"
                )
                params.extend([like, like, like])

            # Fechas (opcional)
            # Interpretación: mostrar los mensuales cuyo rango [MEN_DESDE, MEN_HASTA] intersecta el día seleccionado.
            if self.cal_desde and self.cal_hasta:
                d1 = self.cal_desde.get_date()
                d2 = self.cal_hasta.get_date()
                fi = f"{d1.year:04d}-{d1.month:02d}-{d1.day:02d}"
                ff = f"{d2.year:04d}-{d2.month:02d}-{d2.day:02d}"
                where.append(
                    "(CAST(MEN_DESDE AS DATE) <= CAST(? AS DATE) "
                     "AND CAST(MEN_HASTA AS DATE) >= CAST(? AS DATE))"
                )
                params.extend([ff, fi])  # intersecta en el rango

            where_sql = (" WHERE " + " AND ".join(where)) if where else ""

            sql = f"""
                SELECT
                    COALESCE(MEN_ID,''), COALESCE(MEN_NOMBRE,''), COALESCE(MEN_PLACA,''),
                    COALESCE(MEN_PLACA2,''), COALESCE(MEN_VIP,'N'),
                    MEN_DESDE, MEN_HASTA, COALESCE(MEN_VALOR, 0),
                    COALESCE(MEN_TELEFONO,''), COALESCE(MEN_DOCUMENTO,''), COALESCE(MEN_EMAIL,'')
                FROM {TABLA_MENSUALES}
                {where_sql}
                ORDER BY MEN_DESDE DESC
            """

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(sql, params)
            rows = cur.fetchall()
            cur.close()
            conn.close()

            # Cargar filas
            for r in rows:
                pretty = []
                for idx, v in enumerate(r):
                    if isinstance(v, datetime):
                        pretty.append(v.strftime("%Y-%m-%d %H:%M:%S"))
                    else:
                        pretty.append("" if v is None else str(v))
                # pintar VIP
                tags = ("vip",) if (r[4] or "").upper() == "S" else ("no_vip",)
                self.tree.insert("", "end", values=pretty, tags=tags)

            # colores
            self.tree.tag_configure('vip', background='#FFF4E5')     # ámbar suave para VIP
            self.tree.tag_configure('no_vip', background='#F7F7F7')  # gris claro para no VIP

            self.info_label.configure(
                text=f"Registros: {len(rows)} • Filtro: {tipo} • Búsqueda: {q or '-'}"
            )

        except Exception as e:
            _err("BD — Mensuales", e)

    def _export_csv(self):
        """Sigue existiendo, aunque ya no haya botón en la barra."""
        try:
            if not self.tree.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return
            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Guardar como"
            )
            if not filename:
                return
            cols = self.tree["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree.get_children():
                    w.writerow(self.tree.item(iid, "values"))
            messagebox.showinfo("Exportar", f"Archivo guardado:\n{filename}")
        except Exception as e:
            _err("Exportar CSV (mensuales)", e)

    # ---------------- CARGA MASIVA ----------------
    def _carga_masiva(self):
        """
        Carga masiva de registros de mensuales desde un archivo Excel (.xlsx) o CSV.
        Espera columnas:
        MEN_NOMBRE, MEN_PLACA, MEN_PLACA2, MEN_VIP, MEN_DESDE, MEN_HASTA,
        MEN_VALOR, MEN_TELEFONO, MEN_DOCUMENTO, MEN_EMAIL
        """
        try:
            if pd is None:
                messagebox.showerror(
                    "Importar Masivo",
                    "No se encontró la librería 'pandas'.\n\n"
                    "Instálala con:\n\npip install pandas openpyxl"
                )
                return

            filename = filedialog.askopenfilename(
                title="Seleccionar archivo para importar masivo",
                filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")]
            )
            if not filename:
                return

            # Leer archivo
            if filename.lower().endswith(".xlsx"):
                df = pd.read_excel(filename)
            else:
                df = pd.read_csv(filename)

            # Columnas requeridas
            columnas_requeridas = [
                "MEN_NOMBRE", "MEN_PLACA", "MEN_PLACA2", "MEN_VIP",
                "MEN_DESDE", "MEN_HASTA", "MEN_VALOR", "MEN_TELEFONO",
                "MEN_DOCUMENTO", "MEN_EMAIL"
            ]

            for col in columnas_requeridas:
                if col not in df.columns:
                    messagebox.showerror("Error en Importar Masivo", f"Falta la columna: {col}")
                    return

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()

            sql = f"""
                INSERT INTO {TABLA_MENSUALES} (
                    MEN_NOMBRE, MEN_PLACA, MEN_PLACA2, MEN_VIP,
                    MEN_DESDE, MEN_HASTA, MEN_VALOR, MEN_TELEFONO,
                    MEN_DOCUMENTO, MEN_EMAIL
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """

            insertados = 0

            def _parse_fecha(valor):
                """Acepta string dd/mm/yyyy, datetime, Timestamp o NaT."""
                if pd.isna(valor):
                    return None
                if isinstance(valor, (datetime, date)):
                    return valor
                if isinstance(valor, pd.Timestamp):
                    return valor.to_pydatetime()
                if isinstance(valor, str):
                    valor = valor.strip()
                    if not valor:
                        return None
                    # intentar varios formatos
                    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
                        try:
                            return datetime.strptime(valor, fmt)
                        except Exception:
                            continue
                return None

            for _, row in df.iterrows():
                f_desde = _parse_fecha(row["MEN_DESDE"])
                f_hasta = _parse_fecha(row["MEN_HASTA"])

                cur.execute(sql, (
                    (row["MEN_NOMBRE"] if not pd.isna(row["MEN_NOMBRE"]) else ""),
                    (row["MEN_PLACA"] if not pd.isna(row["MEN_PLACA"]) else ""),
                    (row["MEN_PLACA2"] if not pd.isna(row["MEN_PLACA2"]) else ""),
                    (row["MEN_VIP"] if not pd.isna(row["MEN_VIP"]) else "N"),
                    f_desde,
                    f_hasta,
                    float(row["MEN_VALOR"]) if not pd.isna(row["MEN_VALOR"]) else 0.0,
                    (row["MEN_TELEFONO"] if not pd.isna(row["MEN_TELEFONO"]) else ""),
                    (row["MEN_DOCUMENTO"] if not pd.isna(row["MEN_DOCUMENTO"]) else ""),
                    (row["MEN_EMAIL"] if not pd.isna(row["MEN_EMAIL"]) else "")
                ))
                insertados += 1

            conn.commit()
            cur.close()
            conn.close()

            messagebox.showinfo("Importar Masivo", f"Registros insertados: {insertados}")
            self._apply_filters()

        except Exception as e:
            _err("Error en Importar Masivo", e)
