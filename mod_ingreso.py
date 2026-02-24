# mod_ingreso.py
"""
Módulo de ingreso manual de vehículos.

Compatible con loaders que esperan:
- open(app)
- build(parent) / build(app) / build(parent, app) / build(**kwargs)
- una clase Frame embebible (Frame)

Incluye la lógica VIP:
- Si el cliente es VIP (según TB$MENSUALES) y NO tiene aún un ingreso VIP hoy -> VIP
- Si ya existe al menos un ingreso VIP hoy para esa placa -> NORMAL
"""

import customtkinter as ctk
from tkinter import messagebox
from datetime import datetime

from db_config import conectar_firebird, TABLA_VEHICULOS


def _err(title, exc):
    msg = f"{exc.__class__.__name__}: {exc}"
    try:
        messagebox.showerror(title, msg)
    except Exception:
        print(f"[ERROR][{title}] {msg}")


# -----------------------------------------------------------------------------
# FRAME EMBEBIBLE (para el loader)
# -----------------------------------------------------------------------------
class IngresoFrame(ctk.CTkFrame):
    """
    Frame embebible del módulo. Reutiliza la lógica del mixin pero montada
    como un CTkFrame autocontenido para que el dashboard la pueda insertar.
    """

    def __init__(self, parent, app=None, **kwargs):
        super().__init__(parent, fg_color="white", **kwargs)
        self.app = app

        # sede: del app o del parent
        self.current_sede = getattr(app, "current_sede", None)
        if self.current_sede is None:
            self.current_sede = getattr(parent, "current_sede", None)

        # si el dashboard tiene helper para clase por placa
        self._inferir_clase_por_placa = getattr(app, "_inferir_clase_por_placa", None)

        # construir UI
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)
        self._build_ui()

    def _build_ui(self):
        # Título
        top = ctk.CTkFrame(self, fg_color="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 2))

        ctk.CTkLabel(
            top, text="Ingreso manual de vehículos",
            text_color="#111111", font=("Inter", 18, "bold")
        ).pack(side="left", padx=(6, 12))

        # Formulario
        form = ctk.CTkFrame(self, fg_color="#F9FAFB", corner_radius=10)
        form.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))
        form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            form, text="Placa / Ticket:",
            text_color="#111111", font=("Inter", 13, "bold")
        ).grid(row=0, column=0, padx=10, pady=(16, 8), sticky="w")

        self.ing_placa_var = ctk.StringVar(value="")
        ent = ctk.CTkEntry(form, textvariable=self.ing_placa_var, width=220)
        ent.grid(row=0, column=1, padx=(0, 10), pady=(16, 8), sticky="w")

        self.info = ctk.CTkLabel(
            form,
            text="Digite la placa o escanee el ticket y presione ENTER.",
            text_color="#555555", font=("Inter", 12)
        )
        self.info.grid(row=1, column=0, columnspan=2, padx=10, pady=(0, 8), sticky="w")

        def limpiar():
            self.ing_placa_var.set("")
            self.info.configure(text="Digite la placa o escanee el ticket y presione ENTER.")

        # ----------------------------------------------------------
        #   DETECCIÓN DEL TIPO (Normal / Mensual / VIP)
        #   + VIP SOLO PRIMER INGRESO DEL DÍA
        # ----------------------------------------------------------
        def determinar_tipo(cur, placa: str) -> str:
            p = placa.strip().upper()

            # 1) Verificar si es Mensual / VIP en TB$MENSUALES
            sql_men = """
                SELECT FIRST 1
                    COALESCE(MEN_VIP, 'N')
                FROM TB$MENSUALES
                WHERE
                    (UPPER(COALESCE(MEN_PLACA, '')) = ?
                     OR UPPER(COALESCE(MEN_PLACA2, '')) = ?)
                    AND CAST(MEN_DESDE AS DATE) <= CURRENT_DATE
                    AND CAST(MEN_HASTA AS DATE) >= CURRENT_DATE
            """
            base_tipo = "Normal"
            try:
                cur.execute(sql_men, (p, p))
                row = cur.fetchone()
                if row:
                    men_vip = (row[0] or "N").upper()
                    base_tipo = "VIP" if men_vip == "S" else "Mensual"
            except Exception as e:
                _err("Determinar tipo por placa (mensuales)", e)
                base_tipo = "Normal"

            if base_tipo != "VIP":
                return base_tipo

            # 2) Si es VIP: revisar si YA tiene un ingreso VIP HOY
            try:
                sql_cnt = f"""
                    SELECT COUNT(*)
                    FROM {TABLA_VEHICULOS}
                    WHERE
                        UPPER(COALESCE(VEH_PLACA,'')) = ?
                        AND UPPER(COALESCE(VEH_TIPO,'')) = 'VIP'
                        AND CAST(VEH_FE_ENTRADA AS DATE) = CURRENT_DATE
                        AND VEH_PURGADO = 'N'
                """
                cur.execute(sql_cnt, (p,))
                cnt_row = cur.fetchone()
                cnt = cnt_row[0] if cnt_row else 0
                if cnt and cnt > 0:
                    return "Normal"
            except Exception as e:
                _err("Verificar ingresos VIP previos", e)

            return "VIP"

        # ----------------------------------------------------------
        #   REGISTRAR INGRESO
        # ----------------------------------------------------------
        def registrar():
            placa = (self.ing_placa_var.get() or "").strip().upper()
            if not placa:
                messagebox.showinfo("Ingreso manual", "Ingrese una placa o ticket.")
                return

            veh_id = datetime.now().strftime("%Y%m%d%H%M%S")[-10:]

            try:
                conn = conectar_firebird(self.current_sede)
                if not conn:
                    raise RuntimeError("No se pudo conectar a la base de datos.")
                cur = conn.cursor()

                cur.execute(
                    f"""
                    SELECT FIRST 1
                        COALESCE(VEH_TIPO_ID,'1'),
                        COALESCE(VEH_CODIGO,'0001'),
                        COALESCE(VEH_TIPO,'Normal')
                    FROM {TABLA_VEHICULOS}
                    WHERE VEH_TIPO_ID IS NOT NULL
                    """
                )
                row_tipo = cur.fetchone()
                if not row_tipo:
                    veh_tipo_id, veh_codigo, tipo_default = "1", "0001", "Normal"
                else:
                    veh_tipo_id, veh_codigo, tipo_default = row_tipo

                tipo = determinar_tipo(cur, placa) or tipo_default

                # Clase por helper si existe
                try:
                    if callable(self._inferir_clase_por_placa):
                        clase = self._inferir_clase_por_placa(placa)
                    else:
                        clase = ""
                except Exception:
                    clase = ""

                documento = ""
                nombre = ""
                estacion = self.current_sede or ""
                sitio = "MANUAL"
                usuario_db = "DIEGO.C"

                sql_ins = f"""
                    INSERT INTO {TABLA_VEHICULOS} (
                        VEH_ID,
                        VEH_FH_ENTRADA,
                        VEH_FE_ENTRADA,
                        VEH_TIPO_ID,
                        VEH_USUARIO,
                        VEH_ESTACION,
                        VEH_CODIGO,
                        VEH_TIPO,
                        VEH_PLACA,
                        VEH_CLASE,
                        VEH_DOCUMENTO,
                        VEH_NOMBRE,
                        VEH_SITIO_ENTRADA,
                        VEH_ROBADO,
                        VEH_PURGADO,
                        VEH_ROTACION
                    ) VALUES (
                        ?, CURRENT_TIMESTAMP, CURRENT_DATE,
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                        'N', 'N', 'N'
                    )
                """

                cur.execute(sql_ins, [
                    veh_id,
                    veh_tipo_id,
                    usuario_db,
                    estacion,
                    veh_codigo,
                    tipo,
                    placa,
                    clase,
                    documento,
                    nombre,
                    sitio
                ])
                conn.commit()

                try:
                    cur.close()
                except Exception:
                    pass
                try:
                    conn.close()
                except Exception:
                    pass

                self.info.configure(text=f"Vehículo {placa} ingresado como {tipo} (ID {veh_id}).")
                limpiar()

            except Exception as e:
                _err("Ingreso manual de vehículos", e)

        # Botones
        btns = ctk.CTkFrame(form, fg_color="#F9FAFB")
        btns.grid(row=2, column=0, columnspan=2, sticky="ew", padx=8, pady=(12, 12))

        ctk.CTkButton(
            btns, text="Registrar ingreso",
            fg_color="#16A34A", hover_color="#22C55E",
            text_color="white", command=registrar
        ).grid(row=0, column=0, padx=(4, 6), pady=4, sticky="w")

        ctk.CTkButton(
            btns, text="Limpiar",
            fg_color="#9CA3AF", hover_color="#6B7280",
            text_color="white", command=limpiar
        ).grid(row=0, column=1, padx=(0, 6), pady=4, sticky="w")

        ent.bind("<Return>", lambda _ev: registrar())
        ent.focus_set()


# Alias exacto que muchos loaders buscan
class Frame(IngresoFrame):
    pass


# -----------------------------------------------------------------------------
# API para el loader (open / build)
# -----------------------------------------------------------------------------
def open(app):
    """Punto de entrada para loaders que llaman open(app)."""
    parent = getattr(app, "content", None) or app
    fr = Frame(parent, app=app)
    try:
        fr.grid(row=0, column=0, sticky="nsew")
    except Exception:
        try:
            fr.pack(fill="both", expand=True)
        except Exception:
            pass
    return fr


def build(*args, **kwargs):
    """
    build() tolerante:
      - build(parent)
      - build(app)
      - build(parent, app)
      - build(parent=..., app=...)
    Devuelve un Frame embebible.
    """
    parent = None
    app = None

    if len(args) >= 1:
        parent = args[0]
    if len(args) >= 2:
        app = args[1]

    parent = kwargs.get("parent", parent)
    app = kwargs.get("app", app)

    if app is None and parent is not None:
        if hasattr(parent, "current_sede") or hasattr(parent, "after"):
            app = parent

    if parent is None and app is not None:
        parent = getattr(app, "content", None) or app

    if parent is None:
        raise ValueError("build() no recibió parent/app válido.")

    return Frame(parent, app=app)


# -----------------------------------------------------------------------------
# (OPCIONAL) Mantener tu mixin original por compatibilidad interna
# -----------------------------------------------------------------------------
class IngresoVehiculoMixin:
    """Mixin que encapsula el módulo de ingreso manual (legacy)."""

    def _open_mod_ingreso_vehiculo(self):
        """
        Si tu dashboard antiguo llamaba este método, lo redirigimos
        a la versión embebible.
        """
        try:
            # destruir content anterior si existe
            if hasattr(self, "content") and self.content.winfo_exists():
                self.content.destroy()

            # recrear contenedor (como lo hacías antes)
            self.content = ctk.CTkFrame(self, fg_color="white")
            self.content.grid(row=0, column=1, sticky="nsew", pady=(78, 0))
            self.content.grid_rowconfigure(0, weight=1)
            self.content.grid_columnconfigure(0, weight=1)

            fr = Frame(self.content, app=self)
            fr.grid(row=0, column=0, sticky="nsew")

        except Exception as e:
            _err("Ingreso manual de vehículos", e)
