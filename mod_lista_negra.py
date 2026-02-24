# --------------------------------------------------------------
# NOMBRE DEL ARCHIVO: mod_lista_negra.py
# DESCRIPCIÓN:
# Módulo Lista Negra (TB$LISTA_NEGRA)
# - CRUD: Agregar / Actualizar observación / Eliminar
# - Tabla con placas + búsqueda
# - Embebible en dashboard_app.py vía app._open_module_in_dashboard("mod_lista_negra")
# --------------------------------------------------------------

import threading
import customtkinter as ctk
from tkinter import ttk, messagebox

from db_config import conectar_firebird

# Tabla / campos
TABLA_LISTA_NEGRA = '"TB$LISTA_NEGRA"'
COL_PLACA = '"LTN_PLACA"'
COL_OBS = '"LTN_OBSERVACION"'


def build(parent, app):
    """Entry point estándar para dashboard_app._open_module_in_dashboard()."""
    return ListaNegraFrame(parent=parent, app=app)


class ListaNegraFrame(ctk.CTkFrame):
    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self.app = app

        # Estilos (usar los del dashboard si existen)
        self.APP_BG = getattr(app, "APP_BG", "#F4F6FA")
        self.CARD_BG = getattr(app, "CARD_BG", "#FFFFFF")
        self.BORDER = getattr(app, "BORDER", "#E6EAF2")
        self.TXT = getattr(app, "TXT", "#0F172A")
        self.MUTED = getattr(app, "MUTED", "#64748B")
        self.PRIMARY = getattr(app, "PRIMARY", "#2563EB")
        self.PRIMARY_HOV = getattr(app, "PRIMARY_HOV", "#1D4ED8")
        self.SUCCESS = getattr(app, "SUCCESS", "#16A34A")
        self.DANGER = getattr(app, "DANGER", "#DC2626")
        self.DANGER_HOV = getattr(app, "DANGER_HOV", "#B91C1C")

        self._loading = False
        self._build_ui()
        self._load_async()

    # ---------------- UI ----------------
    def _build_ui(self):
        # Contenedor tipo "card"
        card = ctk.CTkFrame(self, fg_color=self.CARD_BG, corner_radius=14, border_width=1, border_color=self.BORDER)
        card.pack(fill="both", expand=True, padx=14, pady=14)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure(3, weight=1)

        # Header
        ctk.CTkLabel(card, text="Lista Negra de Placas", text_color=self.TXT, font=("Segoe UI", 16, "bold")) \
            .grid(row=0, column=0, sticky="w", padx=14, pady=(14, 0))
        ctk.CTkLabel(
            card,
            text='Tabla: TB$LISTA_NEGRA  •  Campos: LTN_PLACA, LTN_OBSERVACION',
            text_color=self.MUTED,
            font=("Segoe UI", 11)
        ).grid(row=1, column=0, sticky="w", padx=14, pady=(4, 12))

        # Form
        form = ctk.CTkFrame(card, fg_color="transparent")
        form.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 12))
        form.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(form, text="Placa", text_color=self.TXT, font=("Segoe UI", 11)).grid(row=0, column=0, sticky="w")
        self.ent_placa = ctk.CTkEntry(form, width=160, placeholder_text="ABC123")
        self.ent_placa.grid(row=1, column=0, sticky="w", pady=(4, 0))

        ctk.CTkLabel(form, text="Observación", text_color=self.TXT, font=("Segoe UI", 11)).grid(row=0, column=1, sticky="w", padx=(14, 0))
        self.ent_obs = ctk.CTkEntry(form, width=420, placeholder_text="Motivo / nota…")
        self.ent_obs.grid(row=1, column=1, sticky="w", padx=(14, 0), pady=(4, 0))

        # Búsqueda
        ctk.CTkLabel(form, text="Buscar", text_color=self.TXT, font=("Segoe UI", 11)).grid(row=0, column=2, sticky="w", padx=(14, 0))
        self.search_var = ctk.StringVar(value="")
        self.ent_buscar = ctk.CTkEntry(form, textvariable=self.search_var, width=220, placeholder_text="Placa u observación…")
        self.ent_buscar.grid(row=1, column=2, sticky="w", padx=(14, 0), pady=(4, 0))
        self.ent_buscar.bind("<KeyRelease>", lambda e: self._apply_filter())

        # Botones
        btns = ctk.CTkFrame(form, fg_color="transparent")
        btns.grid(row=1, column=3, sticky="e", padx=(14, 0), pady=(4, 0))

        ctk.CTkButton(
            btns, text="Guardar / Actualizar",
            fg_color=self.SUCCESS, hover_color="#15803D",
            command=self._save_clicked, width=170
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            btns, text="Eliminar",
            fg_color=self.DANGER, hover_color=self.DANGER_HOV,
            command=self._delete_clicked, width=110
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            btns, text="Refrescar",
            fg_color=self.PRIMARY, hover_color=self.PRIMARY_HOV,
            command=self._load_async, width=110
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            btns, text="Exportar Excel",
            fg_color="#334155", hover_color="#475569",
            command=self._export_excel, width=130
        ).pack(side="left", padx=6)

        # Tabla
        table_wrap = ctk.CTkFrame(card, fg_color="transparent")
        table_wrap.grid(row=3, column=0, sticky="nsew", padx=14, pady=(0, 14))
        table_wrap.grid_columnconfigure(0, weight=1)
        table_wrap.grid_rowconfigure(0, weight=1)

        cols = ("PLACA", "OBSERVACION")
        self.tree = ttk.Treeview(table_wrap, columns=cols, show="headings")
        self.tree.heading("PLACA", text="PLACA")
        self.tree.heading("OBSERVACION", text="OBSERVACIÓN")
        self.tree.column("PLACA", anchor="center", width=160)
        self.tree.column("OBSERVACION", anchor="w", width=520)

        vsb = ttk.Scrollbar(table_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        # Usa auto-fit del dashboard si existe
        try:
            self.app._bind_tree_autofit(self.tree)
        except Exception:
            pass

        # Estado
        self.lbl_info = ctk.CTkLabel(card, text="—", text_color=self.MUTED, font=("Segoe UI", 10))
        self.lbl_info.grid(row=4, column=0, sticky="w", padx=14, pady=(0, 12))

        # Cache para filtro
        self._all_rows = []

    # --------------- Helpers ---------------
    def _norm_placa(self, s: str) -> str:
        s = (s or "").strip().upper()
        # opcional: limpiar espacios internos
        s = " ".join(s.split())
        return s

    def _set_info(self, txt):
        try:
            self.lbl_info.configure(text=txt)
        except Exception:
            pass

    def _clear_form(self):
        self.ent_placa.delete(0, "end")
        self.ent_obs.delete(0, "end")

    def _export_excel(self):
        try:
            if hasattr(self.app, "_export_tree_to_excel"):
                self.app._export_tree_to_excel(self.tree, title="Lista negra", default_name="lista_negra.xlsx")
            else:
                messagebox.showwarning("Exportar", "No existe el exportador en el dashboard.")
        except Exception as e:
            messagebox.showerror("Exportar", str(e))

    # --------------- Load / Filter ---------------
    def _load_async(self):
        if self._loading:
            return
        self._loading = True
        self._set_info("Cargando…")

        def worker():
            rows = []
            err = None
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # Tu query base (order por placa)
                cur.execute(f"""
                    SELECT {COL_PLACA}, {COL_OBS}
                    FROM {TABLA_LISTA_NEGRA}
                    ORDER BY {COL_PLACA}
                """)
                rows = cur.fetchall() or []

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                self._loading = False
                if err:
                    messagebox.showerror("Lista Negra", f"{err.__class__.__name__}: {err}")
                    self._set_info("Error cargando datos.")
                    return

                self._all_rows = [(("" if r[0] is None else str(r[0])), ("" if r[1] is None else str(r[1]))) for r in rows]
                self._render_rows(self._all_rows)
                self._apply_filter()
                self._set_info(f"Registros: {len(self._all_rows)}")

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _render_rows(self, rows):
        for it in self.tree.get_children():
            self.tree.delete(it)
        for placa, obs in rows:
            self.tree.insert("", "end", values=(placa, obs))

    def _apply_filter(self):
        q = (self.search_var.get() or "").strip().lower()
        if not q:
            self._render_rows(self._all_rows)
            self._set_info(f"Registros: {len(self._all_rows)}")
            return
        filt = []
        for placa, obs in self._all_rows:
            if (q in (placa or "").lower()) or (q in (obs or "").lower()):
                filt.append((placa, obs))
        self._render_rows(filt)
        self._set_info(f"Mostrando: {len(filt)} (de {len(self._all_rows)})")

    # --------------- CRUD ---------------
    def _on_select(self, _evt=None):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], "values")
        placa = vals[0] if len(vals) > 0 else ""
        obs = vals[1] if len(vals) > 1 else ""

        self.ent_placa.delete(0, "end")
        self.ent_placa.insert(0, placa)
        self.ent_obs.delete(0, "end")
        self.ent_obs.insert(0, obs)

    def _save_clicked(self):
        placa = self._norm_placa(self.ent_placa.get())
        obs = (self.ent_obs.get() or "").strip()

        if not placa:
            messagebox.showwarning("Validación", "La placa es obligatoria.")
            return

        def worker():
            err = None
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                # UPSERT manual: si existe -> UPDATE, si no -> INSERT
                cur.execute(f"SELECT COUNT(*) FROM {TABLA_LISTA_NEGRA} WHERE {COL_PLACA} = ?", [placa])
                exists = int(cur.fetchone()[0] or 0) > 0

                if exists:
                    cur.execute(
                        f"UPDATE {TABLA_LISTA_NEGRA} SET {COL_OBS} = ? WHERE {COL_PLACA} = ?",
                        [obs, placa]
                    )
                else:
                    cur.execute(
                        f"INSERT INTO {TABLA_LISTA_NEGRA} ({COL_PLACA}, {COL_OBS}) VALUES (?, ?)",
                        [placa, obs]
                    )

                conn.commit()
                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("Guardar", f"{err.__class__.__name__}: {err}")
                    return
                self._clear_form()
                self._load_async()

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _delete_clicked(self):
        placa = self._norm_placa(self.ent_placa.get())
        if not placa:
            messagebox.showinfo("Eliminar", "Seleccione una placa o escriba una para eliminar.")
            return

        if not messagebox.askyesno("Confirmar", f"¿Eliminar la placa '{placa}' de la lista negra?"):
            return

        def worker():
            err = None
            try:
                conn = conectar_firebird(self.app.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                cur.execute(f"DELETE FROM {TABLA_LISTA_NEGRA} WHERE {COL_PLACA} = ?", [placa])
                conn.commit()

                cur.close()
                conn.close()
            except Exception as e:
                err = e

            def done():
                if err:
                    messagebox.showerror("Eliminar", f"{err.__class__.__name__}: {err}")
                    return
                self._clear_form()
                self._load_async()

            try:
                self.after(1, done)
            except Exception:
                pass

        threading.Thread(target=worker, daemon=True).start()
