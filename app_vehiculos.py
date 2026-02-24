# ----------------------------------------------------
# NOMBRE DEL ARCHIVO: app_vehiculos.py
# DESCRIPCIÓN:
#   Interfaz gráfica (Tkinter/ttk) para gestión de vehículos con Firebird.
#   - Diseño moderno (sidebar + menú/submenú)
#   - Filtros: Activos / Todos
#   - CRUD Producción: Crear / Editar / Eliminar
#   - PERMITE EDITAR Y CAMBIAR LA FECHA/HORA DE INGRESO (VEH_FH_ENTRADA)
#   - No usa "demo": opera directo en Firebird
# ----------------------------------------------------

import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import fdb

from db_config import conectar_firebird, TABLA_VEHICULOS


# ===================== Modelo =====================
class Vehiculo:
    """
    Modelo adaptado de SELECT *.
    OJO: esto depende del orden real de la tabla.
    Se mantiene tu lógica original para visualización.
    """
    def __init__(self, data):
        self.VEH_ID = data[0]
        self.VEH_FH_ENTRADA = data[1]
        self.VEH_FH_SALIDA = data[7]
        self.VEH_TIPO = data[6]
        self.VEH_PLACA = data[22]
        self.VEH_NOMBRE = data[24]

    def get_estado(self):
        return "PARQUEADO" if self.VEH_FH_SALIDA is None else "SALIO"

    def to_tuple_for_treeview(self):
        return (
            self.VEH_ID,
            self.VEH_PLACA,
            self.VEH_TIPO,
            self.VEH_FH_ENTRADA,
            self.VEH_FH_SALIDA if self.VEH_FH_SALIDA else "N/A",
            self.get_estado(),
            self.VEH_NOMBRE if self.VEH_NOMBRE else "N/A"
        )


# ===================== Sistema / BD =====================
class SistemaVehiculos:
    def __init__(self):
        self.conn = conectar_firebird()
        self.conexion_exitosa = self.conn is not None
        self.vehiculos = []

    def _cargar_datos_desde_bd(self):
        if not self.conexion_exitosa:
            return []

        cur = self.conn.cursor()
        vehiculos_cargados = []
        try:
            cur.execute(f"SELECT * FROM {TABLA_VEHICULOS}")
            for row in cur.fetchall():
                try:
                    vehiculos_cargados.append(Vehiculo(row))
                except IndexError:
                    # mapeo no coincide
                    continue
        except fdb.Error as e:
            messagebox.showerror(
                "Error de Consulta",
                f"Ocurrió un error al consultar {TABLA_VEHICULOS}.\n\n{e}"
            )
        finally:
            try:
                cur.close()
            except Exception:
                pass

        return vehiculos_cargados

    def get_vehiculos(self, activos_solo=False):
        self.vehiculos = self._cargar_datos_desde_bd()
        if activos_solo:
            return [v for v in self.vehiculos if v.VEH_FH_SALIDA is None]
        return self.vehiculos

    # ----------- CRUD Producción (por nombre de columnas) -----------
    def crear_vehiculo(self, placa, tipo, propietario=None, usuario=None, estacion=None, fh_entrada=None):
        """
        Inserta vehículo activo.
        - Si fh_entrada es None, usa CURRENT_TIMESTAMP.
        - Si fh_entrada tiene datetime, inserta ese valor.
        """
        cur = self.conn.cursor()
        try:
            if fh_entrada is None:
                cur.execute(f"""
                    INSERT INTO {TABLA_VEHICULOS}
                        (VEH_PLACA, VEH_TIPO, VEH_NOMBRE,
                         VEH_FH_ENTRADA, VEH_FE_ENTRADA,
                         VEH_ROBADO, VEH_PURGADO,
                         VEH_USUARIO, VEH_ESTACION)
                    VALUES
                        (?, ?, ?,
                         CURRENT_TIMESTAMP, CURRENT_DATE,
                         'N', 'N',
                         ?, ?)
                """, [
                    (placa or "").strip().upper(),
                    (tipo or "").strip(),
                    (propietario or "").strip(),
                    (usuario or "").strip() if usuario else "",
                    (estacion or "").strip() if estacion else ""
                ])
            else:
                # Si guardas VEH_FE_ENTRADA como DATE, derivamos la fecha del datetime:
                fe_entrada = fh_entrada.date()
                cur.execute(f"""
                    INSERT INTO {TABLA_VEHICULOS}
                        (VEH_PLACA, VEH_TIPO, VEH_NOMBRE,
                         VEH_FH_ENTRADA, VEH_FE_ENTRADA,
                         VEH_ROBADO, VEH_PURGADO,
                         VEH_USUARIO, VEH_ESTACION)
                    VALUES
                        (?, ?, ?,
                         ?, ?,
                         'N', 'N',
                         ?, ?)
                """, [
                    (placa or "").strip().upper(),
                    (tipo or "").strip(),
                    (propietario or "").strip(),
                    fh_entrada,
                    fe_entrada,
                    (usuario or "").strip() if usuario else "",
                    (estacion or "").strip() if estacion else ""
                ])

            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise
        finally:
            cur.close()

    def editar_vehiculo(self, veh_id, placa, tipo, propietario=None, usuario=None, estacion=None, fh_entrada=None):
        """
        Edita campos y permite cambiar VEH_FH_ENTRADA.
        fh_entrada debe ser datetime (no None) si quieres actualizarlo.
        """
        cur = self.conn.cursor()
        try:
            # Si no te pasan fh_entrada, NO lo tocamos
            if fh_entrada is None:
                cur.execute(f"""
                    UPDATE {TABLA_VEHICULOS}
                       SET VEH_PLACA=?,
                           VEH_TIPO=?,
                           VEH_NOMBRE=?,
                           VEH_USUARIO=?,
                           VEH_ESTACION=?
                     WHERE VEH_ID=?
                """, [
                    (placa or "").strip().upper(),
                    (tipo or "").strip(),
                    (propietario or "").strip(),
                    (usuario or "").strip() if usuario else "",
                    (estacion or "").strip() if estacion else "",
                    int(veh_id)
                ])
            else:
                cur.execute(f"""
                    UPDATE {TABLA_VEHICULOS}
                       SET VEH_PLACA=?,
                           VEH_TIPO=?,
                           VEH_NOMBRE=?,
                           VEH_USUARIO=?,
                           VEH_ESTACION=?,
                           VEH_FH_ENTRADA=?
                     WHERE VEH_ID=?
                """, [
                    (placa or "").strip().upper(),
                    (tipo or "").strip(),
                    (propietario or "").strip(),
                    (usuario or "").strip() if usuario else "",
                    (estacion or "").strip() if estacion else "",
                    fh_entrada,
                    int(veh_id)
                ])

            self.conn.commit()

            # si no actualizó nada, probablemente VEH_ID no existe
            if getattr(cur, "rowcount", None) == 0:
                raise Exception(f"No se encontró VEH_ID {veh_id} para editar.")
        except Exception:
            self.conn.rollback()
            raise
        finally:
            cur.close()

    def eliminar_vehiculo(self, veh_id):
        cur = self.conn.cursor()
        try:
            cur.execute(f"DELETE FROM {TABLA_VEHICULOS} WHERE VEH_ID=?", [int(veh_id)])
            self.conn.commit()

            if getattr(cur, "rowcount", None) == 0:
                raise Exception(f"No se encontró VEH_ID {veh_id} para eliminar.")
        except fdb.Error as e:
            self.conn.rollback()
            # Típico: violación de FK / dependencia en otras tablas
            raise Exception(f"No se pudo eliminar (posible dependencia/FK).\n\nDetalle: {e}")
        except Exception:
            self.conn.rollback()
            raise
        finally:
            cur.close()

    def cerrar_conexion(self):
        if self.conn:
            try:
                self.conn.close()
            except Exception:
                pass


# ===================== UI (Producción + Menú/Submenú) =====================
class AppVehiculos(tk.Tk):
    def __init__(self, sistema: SistemaVehiculos):
        super().__init__()
        self.sistema = sistema

        self.title("Equipark • Vehículos")
        self.geometry("1100x620")
        self.minsize(980, 560)

        if not self.sistema.conexion_exitosa:
            messagebox.showerror("Fallo de Inicio", "No se pudo iniciar la aplicación. Revise 'db_config.py'.")
            self.destroy()
            return

        self.activos_solo = True

        self._apply_style()
        self._build_layout()
        self._bind_events()

        self.cargar_datos_treeview(activos_solo=True)
        self.protocol("WM_DELETE_WINDOW", self.on_cerrar)

    # ---------- Estilo ----------
    def _apply_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("TFrame", background="#F5F7FB")
        style.configure("TLabel", background="#F5F7FB", foreground="#0F172A", font=("Segoe UI", 10))
        style.configure("Header.TLabel", background="#F5F7FB", foreground="#0F172A", font=("Segoe UI", 16, "bold"))

        style.configure("Treeview",
                        background="#FFFFFF",
                        fieldbackground="#FFFFFF",
                        foreground="#111827",
                        rowheight=28,
                        borderwidth=1,
                        font=("Segoe UI", 10))
        style.configure("Treeview.Heading",
                        background="#EEF2FF",
                        foreground="#111827",
                        font=("Segoe UI", 10, "bold"))

        style.map("Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", "#0F172A")])

    # ---------- Layout ----------
    def _build_layout(self):
        self.configure(bg="#F5F7FB")
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Sidebar (Menú/Submenú)
        self.sidebar = tk.Frame(self, bg="#0B1020", width=240)
        self.sidebar.grid(row=0, column=0, sticky="nsw")
        self.sidebar.grid_propagate(False)

        brand = tk.Frame(self.sidebar, bg="#0B1020")
        brand.pack(fill="x", padx=14, pady=(14, 10))
        tk.Label(brand, text="Equipark", fg="#E5E7EB", bg="#0B1020",
                 font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(brand, text="Gestión", fg="#9CA3AF", bg="#0B1020",
                 font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 0))

        # Botones menú
        self.btn_dashboard = self._sidebar_btn("Dashboard", command=self._nav_dashboard)
        self.btn_dashboard.pack(fill="x", padx=12, pady=(6, 0))

        # Submenú Gestión
        self.btn_gestion = self._sidebar_btn("Gestión ▾", command=self._toggle_gestion)
        self.btn_gestion.pack(fill="x", padx=12, pady=(10, 0))

        self.frm_gestion = tk.Frame(self.sidebar, bg="#0B1020")
        self.frm_gestion.pack(fill="x", padx=12, pady=(6, 0))
        self._gestion_open = True

        self.btn_vehiculos = self._sidebar_subbtn("Vehículos", command=self._nav_vehiculos)
        self.btn_vehiculos.pack(fill="x", pady=4)

        # Footer
        ttk.Separator(self.sidebar, orient="horizontal").pack(fill="x", padx=12, pady=14)

        self.btn_salir = self._sidebar_btn("Salir", command=self.on_cerrar, danger=True)
        self.btn_salir.pack(fill="x", padx=12, pady=(0, 14))

        # Main area
        self.main = ttk.Frame(self)
        self.main.grid(row=0, column=1, sticky="nsew")
        self.main.grid_rowconfigure(2, weight=1)
        self.main.grid_columnconfigure(0, weight=1)

        # Header
        header = ttk.Frame(self.main)
        header.grid(row=0, column=0, sticky="ew", padx=16, pady=(14, 8))
        header.grid_columnconfigure(0, weight=1)

        ttk.Label(header, text="Vehículos", style="Header.TLabel").grid(row=0, column=0, sticky="w")
        self.lbl_sub = ttk.Label(header, text="Listado y administración", foreground="#6B7280")
        self.lbl_sub.grid(row=1, column=0, sticky="w", pady=(2, 0))

        # Toolbar (acciones)
        toolbar = ttk.Frame(self.main)
        toolbar.grid(row=1, column=0, sticky="ew", padx=16, pady=(0, 10))
        toolbar.grid_columnconfigure(0, weight=1)

        left_tools = ttk.Frame(toolbar)
        left_tools.grid(row=0, column=0, sticky="w")

        self.btn_activos = ttk.Button(left_tools, text="Activos (En patio)", command=lambda: self.cargar_datos_treeview(True))
        self.btn_activos.grid(row=0, column=0, padx=(0, 8))
        self.btn_todos = ttk.Button(left_tools, text="Todos", command=lambda: self.cargar_datos_treeview(False))
        self.btn_todos.grid(row=0, column=1)

        right_tools = ttk.Frame(toolbar)
        right_tools.grid(row=0, column=1, sticky="e")

        ttk.Button(right_tools, text="Crear", command=self._ui_crear).grid(row=0, column=0, padx=6)
        ttk.Button(right_tools, text="Editar", command=self._ui_editar).grid(row=0, column=1, padx=6)
        ttk.Button(right_tools, text="Eliminar", command=self._ui_eliminar).grid(row=0, column=2, padx=6)
        ttk.Button(right_tools, text="Refrescar", command=lambda: self.cargar_datos_treeview(self.activos_solo)).grid(row=0, column=3, padx=6)

        # Tabla
        card = ttk.Frame(self.main)
        card.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 10))
        card.grid_rowconfigure(0, weight=1)
        card.grid_columnconfigure(0, weight=1)

        columnas = ("VEH_ID", "Placa", "Tipo", "F. Entrada", "F. Salida", "Estado", "Propietario")
        self.tree = ttk.Treeview(card, columns=columnas, show="headings")
        for col in columnas:
            self.tree.heading(col, text=col)
            self.tree.column(col, anchor="w", width=130)
        self.tree.column("VEH_ID", width=80)
        self.tree.column("Placa", width=90)
        self.tree.column("F. Entrada", width=160)
        self.tree.column("F. Salida", width=160)

        vsb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        # Info bar
        self.lbl_info = ttk.Label(self.main, text="Esperando carga...", relief=tk.SUNKEN, anchor=tk.W)
        self.lbl_info.grid(row=3, column=0, sticky="ew", padx=16, pady=(0, 14))

    def _bind_events(self):
        self.tree.bind("<Double-1>", lambda e: self._ui_editar())

    # ---------- Sidebar helpers ----------
    def _sidebar_btn(self, text, command, danger=False):
        bg = "#0B1020"
        fg = "#E5E7EB"
        hov = "#121A33"
        if danger:
            bg = "#DC2626"
            hov = "#B91C1C"
            fg = "white"

        b = tk.Button(self.sidebar, text=text, command=command,
                      bg=bg, fg=fg, activebackground=hov, activeforeground=fg,
                      bd=0, relief="flat", anchor="w",
                      font=("Segoe UI", 11, "bold"), padx=12, pady=10)
        return b

    def _sidebar_subbtn(self, text, command):
        b = tk.Button(self.frm_gestion, text="   • " + text, command=command,
                      bg="#0B1020", fg="#9CA3AF",
                      activebackground="#121A33", activeforeground="#E5E7EB",
                      bd=0, relief="flat", anchor="w",
                      font=("Segoe UI", 10), padx=12, pady=9)
        return b

    def _toggle_gestion(self):
        self._gestion_open = not self._gestion_open
        self.btn_gestion.configure(text=("Gestión ▾" if self._gestion_open else "Gestión ▸"))
        if self._gestion_open:
            self.frm_gestion.pack(fill="x", padx=12, pady=(6, 0))
        else:
            self.frm_gestion.forget()

    def _nav_dashboard(self):
        messagebox.showinfo("Info", "Este módulo es solo Vehículos.\nSi quieres Dashboard completo, úsalo desde dashboard_app.py")

    def _nav_vehiculos(self):
        # ya estamos aquí
        pass

    # ---------- Carga de datos ----------
    def cargar_datos_treeview(self, activos_solo=False):
        self.activos_solo = activos_solo

        for i in self.tree.get_children():
            self.tree.delete(i)

        vehiculos = self.sistema.get_vehiculos(activos_solo)

        for v in vehiculos:
            tag = "activo" if v.get_estado() == "PARQUEADO" else "salio"
            self.tree.insert("", tk.END, values=v.to_tuple_for_treeview(), tags=(tag,))

        self.tree.tag_configure("activo", background="#ECFDF5")
        self.tree.tag_configure("salio", background="#FFFFFF")

        filtro_txt = "ACTIVOS (En Patio)" if activos_solo else "TODOS (Históricos y Activos)"
        self.lbl_info.config(text=f"Mostrando {len(vehiculos)} registros | Filtro: {filtro_txt}")

    # ---------- CRUD UI ----------
    def _get_selected_row(self):
        sel = self.tree.selection()
        if not sel:
            return None
        return self.tree.item(sel[0], "values")

    def _ui_crear(self):
        PopupVehiculo(self, mode="crear")

    def _ui_editar(self):
        row = self._get_selected_row()
        if not row:
            messagebox.showinfo("Editar", "Seleccione un vehículo.")
            return

        PopupVehiculo(self, mode="editar", initial={
            "VEH_ID": int(row[0]),     # Treeview devuelve string
            "VEH_PLACA": row[1],
            "VEH_TIPO": row[2],
            "VEH_FH_ENTRADA": row[3],  # <-- FECHA/HORA DE INGRESO (editable)
            "VEH_NOMBRE": row[6],
        })

    def _ui_eliminar(self):
        row = self._get_selected_row()
        if not row:
            messagebox.showinfo("Eliminar", "Seleccione un vehículo.")
            return

        veh_id = int(row[0])
        if not messagebox.askyesno("Confirmar", f"¿Eliminar VEH_ID {veh_id}?"):
            return

        try:
            self.sistema.eliminar_vehiculo(veh_id)
            self.cargar_datos_treeview(self.activos_solo)
        except Exception as e:
            messagebox.showerror("Eliminar", str(e))

    def on_cerrar(self):
        try:
            self.sistema.cerrar_conexion()
        except Exception:
            pass
        self.destroy()


# ===================== Popup CRUD =====================
class PopupVehiculo(tk.Toplevel):
    FORMATO_TS = "%Y-%m-%d %H:%M:%S"

    def __init__(self, app: AppVehiculos, mode="crear", initial=None):
        super().__init__(app)
        self.app = app
        self.mode = mode
        self.initial = initial or {}

        self.title("Vehículo — " + ("Crear" if mode == "crear" else "Editar"))
        self.geometry("520x390")
        self.configure(bg="#F5F7FB")
        self.resizable(False, False)
        self.grab_set()

        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, padx=14, pady=14)
        frm.columnconfigure(1, weight=1)

        r = 0
        if mode == "editar":
            ttk.Label(frm, text="VEH_ID").grid(row=r, column=0, sticky="w", pady=8)
            self.ent_id = ttk.Entry(frm)
            self.ent_id.grid(row=r, column=1, sticky="ew", pady=8)
            self.ent_id.insert(0, str(self.initial.get("VEH_ID", "")))
            self.ent_id.configure(state="disabled")
            r += 1

        ttk.Label(frm, text="VEH_PLACA").grid(row=r, column=0, sticky="w", pady=8)
        self.ent_placa = ttk.Entry(frm)
        self.ent_placa.grid(row=r, column=1, sticky="ew", pady=8)
        self.ent_placa.insert(0, self.initial.get("VEH_PLACA", ""))
        r += 1

        ttk.Label(frm, text="VEH_TIPO").grid(row=r, column=0, sticky="w", pady=8)
        self.ent_tipo = ttk.Entry(frm)
        self.ent_tipo.grid(row=r, column=1, sticky="ew", pady=8)
        self.ent_tipo.insert(0, self.initial.get("VEH_TIPO", ""))
        r += 1

        # FECHA/HORA DE INGRESO (editable)
        ttk.Label(frm, text=f"VEH_FH_ENTRADA ({self.FORMATO_TS})").grid(row=r, column=0, sticky="w", pady=8)
        self.ent_fh_entrada = ttk.Entry(frm)
        self.ent_fh_entrada.grid(row=r, column=1, sticky="ew", pady=8)

        val = self.initial.get("VEH_FH_ENTRADA", "")
        # Si viene como datetime real
        if hasattr(val, "strftime"):
            val = val.strftime(self.FORMATO_TS)
        # Si estás creando y no viene nada, sugerimos "ahora"
        if self.mode == "crear" and not val:
            val = datetime.now().strftime(self.FORMATO_TS)

        self.ent_fh_entrada.insert(0, val)
        r += 1

        ttk.Label(frm, text="VEH_NOMBRE (Propietario)").grid(row=r, column=0, sticky="w", pady=8)
        self.ent_nom = ttk.Entry(frm)
        self.ent_nom.grid(row=r, column=1, sticky="ew", pady=8)
        self.ent_nom.insert(0, self.initial.get("VEH_NOMBRE", ""))
        r += 1

        hint = ttk.Label(frm, text="Tip: Si quieres usar la fecha/hora actual, deja la sugerida tal cual.",
                         foreground="#6B7280")
        hint.grid(row=r, column=0, columnspan=2, sticky="w", pady=(6, 0))
        r += 1

        btns = ttk.Frame(frm)
        btns.grid(row=r, column=0, columnspan=2, pady=14, sticky="e")

        ttk.Button(btns, text="Cancelar", command=self.destroy).pack(side="right", padx=6)
        ttk.Button(btns, text="Guardar", command=self._guardar).pack(side="right")

    def _parse_ts(self, txt: str):
        txt = (txt or "").strip()
        if not txt:
            return None
        return datetime.strptime(txt, self.FORMATO_TS)

    def _guardar(self):
        placa = (self.ent_placa.get() or "").strip().upper()
        tipo = (self.ent_tipo.get() or "").strip()
        nombre = (self.ent_nom.get() or "").strip()
        fh_txt = (self.ent_fh_entrada.get() or "").strip()

        if not placa:
            messagebox.showwarning("Validación", "La placa es obligatoria.")
            return

        # Validar fecha/hora
        try:
            fh_dt = self._parse_ts(fh_txt)
        except ValueError:
            messagebox.showwarning("Validación", f"Formato inválido. Use: {self.FORMATO_TS}")
            return

        try:
            if self.mode == "crear":
                # Si fh_dt es None, el sistema usará CURRENT_TIMESTAMP; aquí normalmente no será None
                self.app.sistema.crear_vehiculo(placa, tipo, propietario=nombre, fh_entrada=fh_dt)
            else:
                veh_id = int(self.initial.get("VEH_ID"))
                # Aquí sí actualiza la fecha de ingreso
                self.app.sistema.editar_vehiculo(veh_id, placa, tipo, propietario=nombre, fh_entrada=fh_dt)

            self.app.cargar_datos_treeview(self.app.activos_solo)
            self.destroy()

        except Exception as e:
            messagebox.showerror("Guardar", str(e))


# ===================== Main =====================
if __name__ == "__main__":
    sistema_vehiculos = SistemaVehiculos()
    if sistema_vehiculos.conexion_exitosa:
        app = AppVehiculos(sistema_vehiculos)
        app.mainloop()
