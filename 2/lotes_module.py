# lotes_module.py — Administración de TB$LOTES

import csv
from tkinter import ttk, filedialog, messagebox
import customtkinter as ctk

try:
    from openpyxl import Workbook
except Exception:
    Workbook = None

from db_config import conectar_firebird


class LotesModule(ctk.CTkToplevel):
    """
    Ventana de administración de LOTES:
    Tabla TB$LOTES con CRUD básico y exportación.
    """

    def __init__(self, parent, current_sede: str):
        super().__init__(parent)

        self.current_sede = current_sede
        self.title("Lotes — Administración")
        self.geometry("780x480")
        self.minsize(720, 420)
        self.configure(fg_color="white")

        # Para que la ventana quede modal respecto al dashboard
        self.grab_set()

        # Layout
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_topbar()
        self._build_table()
        self._load_lotes()

    # ---------------- TOP BAR ----------------
    def _build_topbar(self):
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))

        ctk.CTkLabel(
            top,
            text="Lotes — Administración",
            text_color="#111111",
            font=("Inter", 18, "bold")
        ).pack(side="left", padx=(6, 12))

        ctk.CTkButton(
            top, text="Refrescar",
            fg_color="#16A34A", hover_color="#22C55E",
            text_color="white", command=self._load_lotes
        ).pack(side="right", padx=6)

        ctk.CTkButton(
            top, text="Exportar CSV",
            fg_color="#2B2F3A", hover_color="#3A4352",
            text_color="white", command=self._export_csv
        ).pack(side="right", padx=6)

        ctk.CTkButton(
            top, text="Exportar Excel",
            fg_color="#1F2937", hover_color="#374151",
            text_color="white", command=self._export_excel
        ).pack(side="right", padx=6)

        ctk.CTkButton(
            top, text="Eliminar",
            fg_color="#DC2626", hover_color="#EF4444",
            text_color="white", command=self._delete_lote
        ).pack(side="right", padx=6)

        ctk.CTkButton(
            top, text="Editar",
            fg_color="#7C3AED", hover_color="#8B5CF6",
            text_color="white", command=self._edit_lote
        ).pack(side="right", padx=6)

        ctk.CTkButton(
            top, text="Crear",
            fg_color="#2563EB", hover_color="#3B82F6",
            text_color="white", command=self._create_lote
        ).pack(side="right", padx=6)

    # ---------------- TABLA ----------------
    def _build_table(self):
        frame = ctk.CTkFrame(self, fg_color="white")
        frame.grid(row=1, column=0, sticky="nsew", padx=16, pady=(4, 12))
        frame.grid_rowconfigure(0, weight=1)
        frame.grid_columnconfigure(0, weight=1)

        columnas = (
            "LOT_CODIGO",
            "LOT_DESCRIPCION",
            "LOT_CUPO_TOTAL",
            "LOT_CUPO_MENSUALES",
            "LOT_DIFERENCIAR",
            "LOT_CONTADOR"
        )

        self.tree = ttk.Treeview(frame, columns=columnas, show="headings")

        width_map = {
            "LOT_CODIGO": 110,
            "LOT_DESCRIPCION": 220,
            "LOT_CUPO_TOTAL": 130,
            "LOT_CUPO_MENSUALES": 150,
            "LOT_DIFERENCIAR": 130,
            "LOT_CONTADOR": 130,
        }

        for c in columnas:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=width_map.get(c, 120), anchor="center")

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

    # ---------------- CARGA DE DATOS ----------------
    def _load_lotes(self):
        try:
            for it in self.tree.get_children():
                self.tree.delete(it)

            sql = """
                SELECT LOT_CODIGO, LOT_DESCRIPCION, LOT_CUPO_TOTAL,
                       LOT_CUPO_MENSUALES, LOT_DIFERENCIAR, LOT_CONTADOR
                FROM TB$LOTES
                ORDER BY LOT_CODIGO
            """

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(sql)
            rows = cur.fetchall()
            cur.close()
            conn.close()

            for r in rows:
                pretty = [("" if v is None else str(v)) for v in r]
                self.tree.insert("", "end", values=pretty)

        except Exception as e:
            messagebox.showerror("Lotes — BD", f"{e.__class__.__name__}: {e}")

    # ---------------- EXPORTAR CSV ----------------
    def _export_csv(self):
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

            messagebox.showinfo("Lotes", "Archivo CSV guardado.")
        except Exception as e:
            messagebox.showerror("Exportar CSV", f"{e.__class__.__name__}: {e}")

    # ---------------- EXPORTAR EXCEL ----------------
    def _export_excel(self):
        try:
            if not self.tree.get_children():
                messagebox.showinfo("Exportar", "No hay datos para exportar.")
                return
            if Workbook is None:
                messagebox.showwarning(
                    "Falta dependencia",
                    "Para exportar a Excel necesitas instalar openpyxl.\n\n"
                    "Ejecuta:\n  pip install openpyxl"
                )
                return

            filename = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")],
                title="Guardar como"
            )
            if not filename:
                return

            wb = Workbook()
            ws = wb.active
            ws.title = "Lotes"

            cols = list(self.tree["columns"])
            ws.append(cols)
            for iid in self.tree.get_children():
                ws.append(list(self.tree.item(iid, "values")))

            wb.save(filename)
            messagebox.showinfo("Lotes", "Archivo Excel guardado.")
        except Exception as e:
            messagebox.showerror("Exportar Excel", f"{e.__class__.__name__}: {e}")

    # ---------------- POPUP CREAR/EDITAR ----------------
    def _open_popup(self, mode="crear"):
        win = ctk.CTkToplevel(self)
        win.title("Lote — " + ("Crear" if mode == "crear" else "Editar"))
        win.geometry("420x380")
        win.grab_set()

        body = ctk.CTkFrame(win)
        body.pack(fill="both", expand=True, padx=10, pady=10)

        fields = [
            "LOT_CODIGO",
            "LOT_DESCRIPCION",
            "LOT_CUPO_TOTAL",
            "LOT_CUPO_MENSUALES",
            "LOT_DIFERENCIAR",
            "LOT_CONTADOR"
        ]

        self._inputs = {}
        row = 0
        for f in fields:
            ctk.CTkLabel(body, text=f).grid(row=row, column=0, sticky="w", pady=4)
            ent = ctk.CTkEntry(body, width=200)
            ent.grid(row=row, column=1, pady=4)
            self._inputs[f] = ent
            row += 1

        # Defaults si es crear
        if mode == "crear":
            self._inputs["LOT_DIFERENCIAR"].insert(0, "N")
            self._inputs["LOT_CUPO_TOTAL"].insert(0, "0")
            self._inputs["LOT_CUPO_MENSUALES"].insert(0, "0")
            self._inputs["LOT_CONTADOR"].insert(0, "0")
        else:
            # modo editar: precargar selección
            sel = self.tree.selection()
            if not sel:
                messagebox.showinfo("Editar", "Seleccione un lote.")
                win.destroy()
                return
            vals = self.tree.item(sel[0], "values")
            for k, v in zip(fields, vals):
                self._inputs[k].insert(0, v)

            # LOT_CODIGO no se debe cambiar en edición
            self._inputs["LOT_CODIGO"].configure(state="disabled")

        # Footer botones
        footer = ctk.CTkFrame(win)
        footer.pack(pady=10)

        def _guardar():
            try:
                data = {k: self._inputs[k].get() for k in fields}
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                if mode == "crear":
                    cur.execute("""
                        INSERT INTO TB$LOTES
                        (LOT_CODIGO, LOT_DESCRIPCION, LOT_CUPO_TOTAL,
                         LOT_CUPO_MENSUALES, LOT_DIFERENCIAR, LOT_CONTADOR)
                        VALUES (?,?,?,?,?,?)
                    """, [
                        data["LOT_CODIGO"],
                        data["LOT_DESCRIPCION"],
                        int(data["LOT_CUPO_TOTAL"] or 0),
                        int(data["LOT_CUPO_MENSUALES"] or 0),
                        (data["LOT_DIFERENCIAR"] or "N")[:1],
                        int(data["LOT_CONTADOR"] or 0)
                    ])
                else:
                    cur.execute("""
                        UPDATE TB$LOTES SET
                            LOT_DESCRIPCION=?,
                            LOT_CUPO_TOTAL=?,
                            LOT_CUPO_MENSUALES=?,
                            LOT_DIFERENCIAR=?,
                            LOT_CONTADOR=?
                        WHERE LOT_CODIGO=?
                    """, [
                        data["LOT_DESCRIPCION"],
                        int(data["LOT_CUPO_TOTAL"] or 0),
                        int(data["LOT_CUPO_MENSUALES"] or 0),
                        (data["LOT_DIFERENCIAR"] or "N")[:1],
                        int(data["LOT_CONTADOR"] or 0),
                        data["LOT_CODIGO"]
                    ])

                conn.commit()
                cur.close()
                conn.close()
                self._load_lotes()
                win.destroy()
            except Exception as e:
                messagebox.showerror("Guardar Lote", f"{e.__class__.__name__}: {e}")

        ctk.CTkButton(
            footer, text="Guardar",
            fg_color="#16A34A", hover_color="#22C55E",
            text_color="white", command=_guardar
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            footer, text="Cancelar",
            fg_color="#9CA3AF", hover_color="#6B7280",
            text_color="white", command=win.destroy
        ).pack(side="left", padx=6)

    # ---------------- CRUD HANDLERS ----------------
    def _create_lote(self):
        self._open_popup(mode="crear")

    def _edit_lote(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Editar", "Seleccione un lote.")
            return
        self._open_popup(mode="editar")

    def _delete_lote(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Eliminar", "Seleccione un lote.")
            return

        vals = self.tree.item(sel[0], "values")
        codigo = vals[0]

        if not messagebox.askyesno("Confirmar", f"¿Eliminar el lote {codigo}?"):
            return

        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute("DELETE FROM TB$LOTES WHERE LOT_CODIGO = ?", [codigo])
            conn.commit()
            cur.close()
            conn.close()
            self._load_lotes()
        except Exception as e:
            messagebox.showerror("Eliminar Lote", f"{e.__class__.__name__}: {e}")
