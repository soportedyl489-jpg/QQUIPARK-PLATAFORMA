import csv
from datetime import datetime

import customtkinter as ctk
from tkinter import ttk, filedialog, messagebox

try:
    from db_config import conectar_firebird
except Exception:
    conectar_firebird = None


def _err(title, exc):
    """Manejo simple de errores para el módulo de cajeros."""
    try:
        msg = f"{exc.__class__.__name__}: {exc}"
        sc = getattr(exc, "sqlcode", None)
        if sc is not None:
            msg += f"\nSQLCODE: {sc}"
    except Exception:
        msg = str(exc)
    messagebox.showerror(title, msg)


class CajerosMixin:
    def _open_mod_cajeros(self):
        try:
            if hasattr(self, "content") and self.content.winfo_exists():
                self.content.destroy()

            self.content = ctk.CTkFrame(self, fg_color="white")
            self.content.grid(row=0, column=1, sticky="nsew", pady=(78, 0))
            self.content.grid_rowconfigure(2, weight=1)
            self.content.grid_columnconfigure(0, weight=1)

            top = ctk.CTkFrame(self.content, fg_color="white")
            top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))
            ctk.CTkLabel(top, text="Informe de Cajeros",
                         text_color="#111111", font=("Inter", 18, "bold")).pack(side="left", padx=(6, 12))

            filtros = ctk.CTkFrame(self.content, fg_color="white")
            filtros.grid(row=1, column=0, sticky="ew", padx=16, pady=(2, 6))
            filtros.grid_columnconfigure(6, weight=1)

            ctk.CTkLabel(filtros, text="Fecha inicio:").grid(row=0, column=0, padx=(4, 4), pady=4)
            self.ent_caj_fini = ctk.CTkEntry(filtros, width=120, placeholder_text="YYYY-MM-DD")
            self.ent_caj_fini.grid(row=0, column=1, padx=(0, 12), pady=4)

            ctk.CTkLabel(filtros, text="Fecha fin:").grid(row=0, column=2, padx=(4, 4), pady=4)
            self.ent_caj_ffin = ctk.CTkEntry(filtros, width=120, placeholder_text="YYYY-MM-DD")
            self.ent_caj_ffin.grid(row=0, column=3, padx=(0, 12), pady=4)

            hoy = datetime.now().strftime("%Y-%m-%d")
            self.ent_caj_fini.insert(0, hoy)
            self.ent_caj_ffin.insert(0, hoy)

            ctk.CTkButton(filtros, text="Aplicar filtro",
                          fg_color="#2563EB", hover_color="#3B82F6",
                          text_color="white", command=self._caj_load).grid(row=0, column=4, padx=(4, 4), pady=4)

            table_frame = ctk.CTkFrame(self.content, fg_color="white")
            table_frame.grid(row=2, column=0, sticky="nsew", padx=16, pady=6)
            table_frame.grid_rowconfigure(0, weight=1)
            table_frame.grid_columnconfigure(0, weight=1)

            columnas = ("Usuario", "Estacion", "InicioSesion", "FinSesion",
                        "Tiempo", "DineroCaja", "DineroReportado", "Diferencia")

            self.tree_caj = ttk.Treeview(table_frame, columns=columnas, show="headings")

            width_map = {
                "Usuario": 140, "Estacion": 120, "InicioSesion": 150, "FinSesion": 150,
                "Tiempo": 120, "DineroCaja": 130, "DineroReportado": 140, "Diferencia": 130,
            }

            for c in columnas:
                self.tree_caj.heading(c, text=c)
                self.tree_caj.column(c, width=width_map.get(c, 120), anchor="center")

            vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_caj.yview)
            hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree_caj.xview)
            self.tree_caj.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

            self.tree_caj.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")

            bottom = ctk.CTkFrame(self.content, fg_color="white")
            bottom.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 8))

            ctk.CTkButton(bottom, text="Refrescar",
                          fg_color="#18A558", hover_color="#1CCF6F",
                          text_color="white", command=self._caj_load).pack(side="left", padx=4)

            ctk.CTkButton(bottom, text="Exportar CSV",
                          fg_color="#2B2F3A", hover_color="#3A4352",
                          text_color="white", command=self._caj_export_csv).pack(side="left", padx=4)

            ctk.CTkButton(bottom, text="Exportar Excel",
                          fg_color="#1F2937", hover_color="#374151",
                          text_color="white",
                          command=lambda: self._export_tree_to_excel(
                              self.tree_caj, title="Informe de Cajeros", default_name="cajeros.xlsx"
                          )).pack(side="left", padx=4)

            self._caj_load()

        except Exception as e:
            _err("Cajeros", e)

    def _caj_load(self):
        try:
            if not hasattr(self, "tree_caj"):
                return

            for it in self.tree_caj.get_children():
                self.tree_caj.delete(it)

            fini = self.ent_caj_fini.get().strip()
            ffin = self.ent_caj_ffin.get().strip()

            fini_ts = f"{fini} 00:00:00"
            ffin_ts = f"{ffin} 23:59:59"

            conn = conectar_firebird(self.current_sede)
            cur = conn.cursor()

            cur.execute("""
                SELECT
                    SES_USUARIO,
                    SES_ESTACION,
                    SES_FH_INICIO,
                    SES_FH_FINAL,
                    SES_DINERO_EN_CAJA,
                    SES_DINERO_REPORTADO
                FROM TB$SESIONES
                WHERE SES_FH_INICIO BETWEEN ? AND ?
                ORDER BY SES_USUARIO, SES_ESTACION, SES_FH_INICIO
            """, [fini_ts, ffin_ts])

            rows = cur.fetchall()
            cur.close()
            conn.close()

            def fmt(v):
                try: return f"${float(v):,.0f}".replace(",", ".")
                except: return str(v)

            for r in rows:
                usu, est, ini, fin, caj, rep = r
                caj = caj or 0
                rep = rep or 0
                dif = rep - caj

                tiempo = ""
                if ini and fin:
                    dt = fin - ini
                    m = int(dt.total_seconds()) // 60
                    tiempo = f"{m//60:02d}:{m%60:02d}"

                self.tree_caj.insert("", "end", values=(
                    usu, est, ini, fin, tiempo,
                    fmt(caj), fmt(rep), fmt(dif)
                ))

        except Exception as e:
            _err("Cargar Cajeros", e)

    def _caj_export_csv(self):
        try:
            filename = filedialog.asksaveasfilename(defaultextension=".csv")
            if not filename:
                return

            cols = self.tree_caj["columns"]
            with open(filename, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(cols)
                for iid in self.tree_caj.get_children():
                    w.writerow(self.tree_caj.item(iid, "values"))
        except Exception as e:
            _err("Exportar CSV Cajeros", e)
