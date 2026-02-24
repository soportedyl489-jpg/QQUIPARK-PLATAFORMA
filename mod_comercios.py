import csv
import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox
from db_config import conectar_firebird

ACCENT       = "#18A558"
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


class ComerciosMixin:
    """
    Mixin de Comercios (embebible vía wrapper).
    Requisitos:
      - Debe existir current_sede en algún nivel del árbol (self/master/master...)
      - Opcional: método _export_tree_to_excel(tree, title, default_name) en el Dashboard
    """

    # ---------- Sede segura (igual que el módulo anterior) ----------
    def _get_sede_segura(self):
        """Busca current_sede escalando en los niveles del dashboard/container."""
        obj = self
        for _ in range(8):
            sede = getattr(obj, "current_sede", None)
            if sede:
                return sede
            obj = getattr(obj, "master", None)
            if obj is None:
                break
        return None

    # ---------- Export Excel (usa dashboard si existe) ----------
    def _com_export_excel(self):
        try:
            if not hasattr(self, "tree_com") or not self.tree_com.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return

            export_func = getattr(self, "_export_tree_to_excel", None)
            if callable(export_func):
                export_func(self.tree_com, title="Comercios", default_name="comercios.xlsx")
            else:
                messagebox.showwarning(
                    "Exportar Excel",
                    "No se encontró _export_tree_to_excel en el Dashboard.\n"
                    "Agrega esa función en la clase principal o implementa exportación local."
                )
        except Exception as e:
            _err("Exportar Excel Comercios", e)

    # ================== UI principal (EMBEBIBLE) ==================
    def _open_mod_comercios(self):
        """
        Construye la UI *dentro del propio frame* (self),
        sin asumir grid row=0 col=1 del dashboard.
        """
        try:
            # Limpia contenido previo del frame
            for w in self.winfo_children():
                w.destroy()

            self.grid_rowconfigure(1, weight=1)
            self.grid_columnconfigure(0, weight=1)

            top = ctk.CTkFrame(self, fg_color="white")
            top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))

            ctk.CTkLabel(
                top,
                text="Comercios — Administración",
                text_color="#111111",
                font=("Inter", 18, "bold")
            ).pack(side="left", padx=(6, 12))

            # Botones toolbar
            ctk.CTkButton(
                top, text="Refrescar",
                fg_color=ACCENT, hover_color=ACCENT_HOVER,
                text_color="white", command=self._com_load
            ).pack(side="right", padx=6)

            ctk.CTkButton(
                top, text="Exportar CSV",
                fg_color="#2B2F3A", hover_color="#3A4352",
                text_color="white", command=self._com_export_csv
            ).pack(side="right", padx=6)

            ctk.CTkButton(
                top, text="Exportar Excel",
                fg_color="#1F2937", hover_color="#374151",
                text_color="white", command=self._com_export_excel
            ).pack(side="right", padx=6)

            ctk.CTkButton(
                top, text="Bloquear",
                fg_color="#DC2626", hover_color="#EF4444",
                text_color="white", command=self._com_delete
            ).pack(side="right", padx=6)

            ctk.CTkButton(
                top, text="Editar",
                fg_color="#7C3AED", hover_color="#8B5CF6",
                text_color="white", command=self._com_edit
            ).pack(side="right", padx=6)

            ctk.CTkButton(
                top, text="Crear",
                fg_color="#2563EB", hover_color="#3B82F6",
                text_color="white", command=self._com_create
            ).pack(side="right", padx=6)

            # Tabla
            table_frame = ctk.CTkFrame(self, fg_color="white")
            table_frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=12)
            table_frame.grid_rowconfigure(0, weight=1)
            table_frame.grid_columnconfigure(0, weight=1)

            columnas = (
                "COM_CODIGO",
                "COM_NOMBRE",
                "COM_DIRECCION",
                "COM_TELEFONO",
                "COM_RESPONSABLE",
                "COM_TIPO_DESCUENTO",
                "COM_BLOQUEO",
                "COM_VALOR_DESCUENTO",
                "COM_TARIFA",
                "COM_SUMA",
                "COM_NOCAJA",
                "COM_TARIFA_MOTO",
                "COM_TARIFA_CAMION",
                "COM_TARIFA_BICICLETA",
                "COM_TARIFA_TRACTOMULA"
            )

            self.tree_com = ttk.Treeview(table_frame, columns=columnas, show="headings")

            width_map = {
                "COM_CODIGO": 80,
                "COM_NOMBRE": 160,
                "COM_DIRECCION": 220,
                "COM_TELEFONO": 120,
                "COM_RESPONSABLE": 180,
                "COM_TIPO_DESCUENTO": 120,
                "COM_BLOQUEO": 80,
                "COM_VALOR_DESCUENTO": 140,
                "COM_TARIFA": 80,
                "COM_SUMA": 80,
                "COM_NOCAJA": 80,
                "COM_TARIFA_MOTO": 110,
                "COM_TARIFA_CAMION": 120,
                "COM_TARIFA_BICICLETA": 130,
                "COM_TARIFA_TRACTOMULA": 140,
            }

            for c in columnas:
                self.tree_com.heading(c, text=c)
                self.tree_com.column(c, width=width_map.get(c, 120), anchor="center")

            vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_com.yview)
            hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree_com.xview)
            self.tree_com.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

            self.tree_com.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")

            self._com_load()

        except Exception as e:
            _err("Comercios", e)

    # ================== Carga de datos ==================
    def _com_load(self):
        """Carga filas de TB$COMERCIOS en el Treeview (solo activos)."""
        try:
            if not hasattr(self, "tree_com"):
                return

            sede = self._get_sede_segura()
            if not sede:
                raise RuntimeError("No se pudo detectar la sede (current_sede).")

            for it in self.tree_com.get_children():
                self.tree_com.delete(it)

            sql = """
                SELECT
                    COM_CODIGO,
                    COM_NOMBRE,
                    COM_DIRECCION,
                    COM_TELEFONO,
                    COM_RESPONSABLE,
                    COM_TIPO_DESCUENTO,
                    COM_BLOQUEO,
                    COM_VALOR_DESCUENTO,
                    COM_TARIFA,
                    COM_SUMA,
                    COM_NOCAJA,
                    COM_TARIFA_MOTO,
                    COM_TARIFA_CAMION,
                    COM_TARIFA_BICICLETA,
                    COM_TARIFA_TRACTOMULA
                FROM TB$COMERCIOS
                WHERE COALESCE(COM_BLOQUEO, 'N') <> 'S'
                ORDER BY COM_CODIGO
            """

            conn = conectar_firebird(sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(sql)
            rows = cur.fetchall()
            cur.close()
            conn.close()

            for r in rows:
                pretty = [("" if v is None else str(v)) for v in r]
                self.tree_com.insert("", "end", values=pretty)

        except Exception as e:
            _err("BD — Comercios Load", e)

    # ================== Export CSV ==================
    def _com_export_csv(self):
        """Exporta a CSV los comercios mostrados."""
        try:
            if not hasattr(self, "tree_com") or not self.tree_com.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return

            filename = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Guardar como"
            )
            if not filename:
                return

            cols = self.tree_com["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree_com.get_children():
                    w.writerow(self.tree_com.item(iid, "values"))

            messagebox.showinfo("Comercios", "Archivo CSV guardado.")
        except Exception as e:
            _err("Exportar CSV Comercios", e)

    # ================== Popup Crear / Editar ==================
    def _com_open_popup(self, mode="crear", values=None):
        """Popup para crear o editar un comercio."""
        win = ctk.CTkToplevel(self)
        win.title("Comercio — " + ("Crear" if mode == "crear" else "Editar"))
        win.geometry("600x720")
        win.minsize(600, 720)
        win.grab_set()

        body = ctk.CTkFrame(win)
        body.pack(fill="both", expand=True, padx=10, pady=10)

        fields = [
            "COM_CODIGO",
            "COM_NOMBRE",
            "COM_DIRECCION",
            "COM_TELEFONO",
            "COM_RESPONSABLE",
            "COM_TIPO_DESCUENTO",
            "COM_BLOQUEO",
            "COM_VALOR_DESCUENTO",
            "COM_TARIFA",
            "COM_SUMA",
            "COM_NOCAJA",
            "COM_TARIFA_MOTO",
            "COM_TARIFA_CAMION",
            "COM_TARIFA_BICICLETA",
            "COM_TARIFA_TRACTOMULA",
        ]

        self._com_inputs = {}
        row = 0
        for f in fields:
            ctk.CTkLabel(body, text=f).grid(row=row, column=0, sticky="w", pady=4, padx=(4, 4))
            ent = ctk.CTkEntry(body, width=260)
            ent.grid(row=row, column=1, pady=4, padx=(0, 8))
            self._com_inputs[f] = ent
            row += 1

        if mode == "crear":
            self._com_inputs["COM_BLOQUEO"].insert(0, "N")
            self._com_inputs["COM_SUMA"].insert(0, "N")
            self._com_inputs["COM_NOCAJA"].insert(0, "N")
            self._com_inputs["COM_VALOR_DESCUENTO"].insert(0, "0")

        if values:
            for k, v in values.items():
                if k in self._com_inputs and v is not None:
                    self._com_inputs[k].insert(0, str(v))

        footer = ctk.CTkFrame(win)
        footer.pack(side="bottom", fill="x", pady=(0, 10))

        def _normaliza_flags(texto, default="N"):
            t = (texto or "").strip().upper()
            if t not in ("S", "N"):
                t = default
            return t[:1]

        def _guardar():
            try:
                data = {k: self._com_inputs[k].get().strip() for k in fields}

                if not data["COM_CODIGO"]:
                    messagebox.showwarning("Validación", "COM_CODIGO es obligatorio.")
                    return
                if not data["COM_NOMBRE"]:
                    messagebox.showwarning("Validación", "COM_NOMBRE es obligatorio.")
                    return

                data["COM_BLOQUEO"] = _normaliza_flags(data.get("COM_BLOQUEO"), "N")
                data["COM_SUMA"] = _normaliza_flags(data.get("COM_SUMA"), "N")
                data["COM_NOCAJA"] = _normaliza_flags(data.get("COM_NOCAJA"), "N")

                vd = data.get("COM_VALOR_DESCUENTO") or "0"
                try:
                    data["COM_VALOR_DESCUENTO"] = float(vd.replace(",", "."))
                except Exception:
                    messagebox.showwarning("Validación", "COM_VALOR_DESCUENTO debe ser numérico.")
                    return

                sede = self._get_sede_segura()
                if not sede:
                    raise RuntimeError("No se pudo detectar la sede (current_sede).")

                conn = conectar_firebird(sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                if mode == "crear":
                    cur.execute(
                        """
                        INSERT INTO TB$COMERCIOS (
                            COM_CODIGO,
                            COM_NOMBRE,
                            COM_DIRECCION,
                            COM_TELEFONO,
                            COM_RESPONSABLE,
                            COM_TIPO_DESCUENTO,
                            COM_BLOQUEO,
                            COM_VALOR_DESCUENTO,
                            COM_TARIFA,
                            COM_SUMA,
                            COM_NOCAJA,
                            COM_TARIFA_MOTO,
                            COM_TARIFA_CAMION,
                            COM_TARIFA_BICICLETA,
                            COM_TARIFA_TRACTOMULA
                        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                        """,
                        [
                            data["COM_CODIGO"],
                            data["COM_NOMBRE"],
                            data["COM_DIRECCION"] or None,
                            data["COM_TELEFONO"] or None,
                            data["COM_RESPONSABLE"] or None,
                            data["COM_TIPO_DESCUENTO"] or None,
                            data["COM_BLOQUEO"],
                            data["COM_VALOR_DESCUENTO"],
                            data["COM_TARIFA"] or None,
                            data["COM_SUMA"],
                            data["COM_NOCAJA"],
                            data["COM_TARIFA_MOTO"] or None,
                            data["COM_TARIFA_CAMION"] or None,
                            data["COM_TARIFA_BICICLETA"] or None,
                            data["COM_TARIFA_TRACTOMULA"] or None,
                        ],
                    )
                else:
                    old_codigo = values.get("COM_CODIGO") if values else data["COM_CODIGO"]
                    cur.execute(
                        """
                        UPDATE TB$COMERCIOS SET
                            COM_CODIGO = ?,
                            COM_NOMBRE = ?,
                            COM_DIRECCION = ?,
                            COM_TELEFONO = ?,
                            COM_RESPONSABLE = ?,
                            COM_TIPO_DESCUENTO = ?,
                            COM_BLOQUEO = ?,
                            COM_VALOR_DESCUENTO = ?,
                            COM_TARIFA = ?,
                            COM_SUMA = ?,
                            COM_NOCAJA = ?,
                            COM_TARIFA_MOTO = ?,
                            COM_TARIFA_CAMION = ?,
                            COM_TARIFA_BICICLETA = ?,
                            COM_TARIFA_TRACTOMULA = ?
                        WHERE COM_CODIGO = ?
                        """,
                        [
                            data["COM_CODIGO"],
                            data["COM_NOMBRE"],
                            data["COM_DIRECCION"] or None,
                            data["COM_TELEFONO"] or None,
                            data["COM_RESPONSABLE"] or None,
                            data["COM_TIPO_DESCUENTO"] or None,
                            data["COM_BLOQUEO"],
                            data["COM_VALOR_DESCUENTO"],
                            data["COM_TARIFA"] or None,
                            data["COM_SUMA"],
                            data["COM_NOCAJA"],
                            data["COM_TARIFA_MOTO"] or None,
                            data["COM_TARIFA_CAMION"] or None,
                            data["COM_TARIFA_BICICLETA"] or None,
                            data["COM_TARIFA_TRACTOMULA"] or None,
                            old_codigo,
                        ],
                    )

                conn.commit()
                cur.close()
                conn.close()

                self._com_load()
                win.destroy()
            except Exception as e:
                _err("Guardar Comercio", e)

        ctk.CTkButton(
            footer, text="Guardar",
            fg_color=ACCENT, hover_color=ACCENT_HOVER,
            text_color="white", command=_guardar
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            footer, text="Cancelar",
            fg_color="#9CA3AF", hover_color="#6B7280",
            text_color="white", command=win.destroy
        ).pack(side="left", padx=6)

    # ================== Acciones CRUD ==================
    def _com_create(self):
        self._com_open_popup(mode="crear", values=None)

    def _com_edit(self):
        if not hasattr(self, "tree_com"):
            return
        sel = self.tree_com.selection()
        if not sel:
            messagebox.showinfo("Editar", "Seleccione un comercio.")
            return
        vals = self.tree_com.item(sel[0], "values")
        keys = [
            "COM_CODIGO",
            "COM_NOMBRE",
            "COM_DIRECCION",
            "COM_TELEFONO",
            "COM_RESPONSABLE",
            "COM_TIPO_DESCUENTO",
            "COM_BLOQUEO",
            "COM_VALOR_DESCUENTO",
            "COM_TARIFA",
            "COM_SUMA",
            "COM_NOCAJA",
            "COM_TARIFA_MOTO",
            "COM_TARIFA_CAMION",
            "COM_TARIFA_BICICLETA",
            "COM_TARIFA_TRACTOMULA",
        ]
        data = dict(zip(keys, vals))
        self._com_open_popup(mode="editar", values=data)

    def _com_delete(self):
        """Bloqueo lógico: marca COM_BLOQUEO='S' y recarga lista."""
        if not hasattr(self, "tree_com"):
            return
        sel = self.tree_com.selection()
        if not sel:
            messagebox.showinfo("Bloquear", "Seleccione un comercio.")
            return
        vals = self.tree_com.item(sel[0], "values")
        codigo = vals[0]

        if not messagebox.askyesno(
            "Confirmar",
            f"¿Deseas bloquear el comercio {codigo}?\n"
            "Ya no aparecerá en la lista de comercios activos."
        ):
            return

        try:
            sede = self._get_sede_segura()
            if not sede:
                raise RuntimeError("No se pudo detectar la sede (current_sede).")

            conn = conectar_firebird(sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(
                "UPDATE TB$COMERCIOS SET COM_BLOQUEO = 'S' WHERE COM_CODIGO = ?",
                [codigo],
            )
            conn.commit()
            cur.close()
            conn.close()
            self._com_load()
        except Exception as e:
            _err("Bloquear Comercio", e)


# ======================================================================
#  WRAPPER EMBEBIBLE (LO QUE EL LOADER NECESITA)
# ======================================================================

class ModComerciosFrame(ctk.CTkFrame, ComerciosMixin):
    """
    Frame embebible para que el Dashboard pueda cargar este módulo,
    aunque el container sea un frame intermedio.
    """
    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color="white", **kwargs)

        # Si el exportador vive en un padre (dashboard), lo buscamos arriba
        obj = self
        export_func = None
        for _ in range(8):
            export_func = getattr(obj, "_export_tree_to_excel", None)
            if callable(export_func):
                break
            obj = getattr(obj, "master", None)
            if obj is None:
                break
        if callable(export_func):
            self._export_tree_to_excel = export_func

        # Construye UI dentro de este frame
        self._open_mod_comercios()


def build(container):
    """Punto de entrada requerido por el cargador de módulos."""
    return ModComerciosFrame(container)
