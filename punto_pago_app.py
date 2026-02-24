
import os, sys
from datetime import datetime
import math
import customtkinter as ctk
from tkinter import ttk, messagebox

sys.path.append(os.path.dirname(os.path.abspath(__file__)))
from db_config import conectar_firebird, TABLA_VEHICULOS

class PuntoPagoApp(ctk.CTk):
    def __init__(self, sede: str):
        super().__init__()
        self.title("Punto de pago — Parking")
        self.geometry("720x420")
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("green")

        self.current_sede = sede
        self._pp_current_id = None
        self._pp_current_entrada = None

        self._build_ui()

    def _build_ui(self):
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(1, weight=1)

        top = ctk.CTkFrame(self, fg_color="#0F1A14")
        top.grid(row=0, column=0, columnspan=2, sticky="ew")
        ctk.CTkLabel(top, text="Punto de pago — Cobros",
                     font=("Inter", 20, "bold"), text_color="white").grid(
            row=0, column=0, padx=16, pady=10, sticky="w"
        )
        self.pp_info_label = ctk.CTkLabel(top, text="Ingrese placa o ticket y presione buscar.",
                                          text_color="#D1D5DB")
        self.pp_info_label.grid(row=1, column=0, padx=16, pady=(0, 10), sticky="w")

        body = ctk.CTkFrame(self, fg_color="#111827")
        body.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=8, pady=8)
        body.grid_columnconfigure(1, weight=1)
        body.grid_rowconfigure(0, weight=1)

        left = ctk.CTkFrame(body, fg_color="#1F2937", corner_radius=12)
        left.grid(row=0, column=0, sticky="nsw", padx=(8, 8), pady=8)
        left.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(left, text="Búsqueda de ticket",
                     font=("Inter", 15, "bold")).grid(row=0, column=0, columnspan=2,
                                                       padx=12, pady=(10, 8), sticky="w")

        ctk.CTkLabel(left, text="Placa:").grid(row=1, column=0, padx=(12, 6), pady=6, sticky="w")
        self.pp_placa_var = ctk.StringVar()
        ctk.CTkEntry(left, textvariable=self.pp_placa_var, width=140).grid(
            row=1, column=1, padx=(0, 12), pady=6, sticky="ew"
        )
        ctk.CTkButton(left, text="Buscar por placa",
                      command=self._pp_buscar_placa).grid(
            row=2, column=0, columnspan=2, padx=12, pady=(0, 10), sticky="ew"
        )

        ttk.Separator(left, orient="horizontal").grid(
            row=3, column=0, columnspan=2, sticky="ew", padx=12, pady=(4, 4)
        )

        ctk.CTkLabel(left, text="Ticket / VEH_ID:").grid(
            row=4, column=0, padx=(12, 6), pady=6, sticky="w"
        )
        self.pp_ticket_var = ctk.StringVar()
        ctk.CTkEntry(left, textvariable=self.pp_ticket_var, width=140).grid(
            row=4, column=1, padx=(0, 12), pady=6, sticky="ew"
        )
        ctk.CTkButton(left, text="Buscar por ticket",
                      command=self._pp_buscar_ticket).grid(
            row=5, column=0, columnspan=2, padx=12, pady=(0, 10), sticky="ew"
        )

        ttk.Separator(left, orient="horizontal").grid(
            row=6, column=0, columnspan=2, sticky="ew", padx=12, pady=(4, 4)
        )

        ctk.CTkLabel(left, text="Tarifa por hora ($):").grid(
            row=7, column=0, padx=(12, 6), pady=6, sticky="w"
        )
        self.pp_tarifa_hora_var = ctk.StringVar(value="3000")
        ctk.CTkEntry(left, textvariable=self.pp_tarifa_hora_var, width=120).grid(
            row=7, column=1, padx=(0, 12), pady=6, sticky="w"
        )

        ctk.CTkButton(left, text="Cobrar / Registrar salida",
                      fg_color="#047857", hover_color="#059669",
                      command=self._pp_cobrar).grid(
            row=8, column=0, columnspan=2, padx=12, pady=(8, 4), sticky="ew"
        )
        ctk.CTkButton(left, text="Limpiar",
                      fg_color="#6B7280", hover_color="#4B5563",
                      command=self._pp_limpiar).grid(
            row=9, column=0, columnspan=2, padx=12, pady=(0, 12), sticky="ew"
        )

        right = ctk.CTkFrame(body, fg_color="#111827", corner_radius=12)
        right.grid(row=0, column=1, sticky="nsew", padx=(0, 8), pady=8)
        right.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(right, text="Detalle del ticket",
                     font=("Inter", 15, "bold")).grid(
            row=0, column=0, padx=12, pady=(10, 4), sticky="w"
        )

        self.pp_resumen_label = ctk.CTkLabel(
            right, text="Sin ticket cargado.",
            font=("Inter", 13), justify="left"
        )
        self.pp_resumen_label.grid(row=1, column=0, padx=12, pady=(0, 8), sticky="w")

        self.pp_monto_label = ctk.CTkLabel(
            right, text="Valor a pagar: $ 0",
            font=("Inter", 20, "bold")
        )
        self.pp_monto_label.grid(row=2, column=0, padx=12, pady=(8, 10), sticky="nw")

    def _pp_set_result(self, row):
        if not row:
            self._pp_current_id = None
            self._pp_current_entrada = None
            self.pp_resumen_label.configure(text="No se encontró ticket activo con esos datos.")
            self.pp_monto_label.configure(text="Valor a pagar: $ 0")
            self.pp_info_label.configure(text="Sin resultados.")
            return

        veh_id, placa, tipo, fh_entrada, fh_salida, usuario, estacion = row
        self._pp_current_id = veh_id
        self._pp_current_entrada = fh_entrada if isinstance(fh_entrada, datetime) else None

        entrada_txt = fh_entrada.strftime("%Y-%m-%d %H:%M:%S") if isinstance(fh_entrada, datetime) else str(fh_entrada)
        salida_txt = fh_salida.strftime("%Y-%m-%d %H:%M:%S") if isinstance(fh_salida, datetime) else (fh_salida or "—")

        resumen = (
            f"Ticket / VEH_ID: {veh_id}\n"
            f"Placa: {placa}    Tipo: {tipo}\n"
            f"Entrada: {entrada_txt}\n"
            f"Salida (BD): {salida_txt}\n"
            f"Usuario entrada: {usuario}    Estación: {estacion}"
        )
        self.pp_resumen_label.configure(text=resumen)

        valor, detalle = self._pp_calcular_valor(fh_entrada, fh_salida)
        self.pp_monto_label.configure(text=f"Valor a pagar: $ {valor:,.0f}".replace(",", "."))
        self.pp_info_label.configure(text=detalle)

    def _pp_buscar_placa(self):
        placa = (self.pp_placa_var.get() or "").strip().upper()
        if not placa:
            messagebox.showinfo("Punto de pago", "Digite una placa.")
            return
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            sql = f"""
                SELECT FIRST 1
                    VEH_ID,
                    COALESCE(VEH_PLACA,''), COALESCE(VEH_TIPO,''),
                    VEH_FH_ENTRADA, VEH_FH_SALIDA,
                    COALESCE(VEH_USUARIO,''), COALESCE(VEH_ESTACION,'')
                FROM {TABLA_VEHICULOS}
                WHERE COALESCE(VEH_ROBADO,'N')='N'
                  AND VEH_PURGADO='N'
                  AND VEH_FH_SALIDA IS NULL
                  AND UPPER(COALESCE(VEH_PLACA,'')) = ?
                ORDER BY VEH_FH_ENTRADA DESC
            """
            cur.execute(sql, [placa])
            row = cur.fetchone()
            cur.close(); conn.close()
            self._pp_set_result(row)
        except Exception as e:
            messagebox.showerror("Punto de pago — Placa", str(e))

    def _pp_buscar_ticket(self):
        ticket_raw = (self.pp_ticket_var.get() or "").strip()
        if not ticket_raw:
            messagebox.showinfo("Punto de pago", "Digite el número de ticket / VEH_ID.")
            return
        try:
            veh_id = int(ticket_raw)
        except ValueError:
            messagebox.showwarning("Punto de pago", "El número de ticket debe ser numérico (VEH_ID).")
            return
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            sql = f"""
                SELECT
                    VEH_ID,
                    COALESCE(VEH_PLACA,''), COALESCE(VEH_TIPO,''),
                    VEH_FH_ENTRADA, VEH_FH_SALIDA,
                    COALESCE(VEH_USUARIO,''), COALESCE(VEH_ESTACION,'')
                FROM {TABLA_VEHICULOS}
                WHERE COALESCE(VEH_ROBADO,'N')='N'
                  AND VEH_PURGADO='N'
                  AND VEH_ID = ?
            """
            cur.execute(sql, [veh_id])
            row = cur.fetchone()
            cur.close(); conn.close()
            self._pp_set_result(row)
        except Exception as e:
            messagebox.showerror("Punto de pago — Ticket", str(e))

    def _pp_calcular_valor(self, fh_entrada, fh_salida=None):
        try:
            tarifa_txt = (self.pp_tarifa_hora_var.get() or "0").replace(",", "").strip()
            tarifa = float(tarifa_txt)
        except Exception:
            tarifa = 0.0

        if not isinstance(fh_entrada, datetime):
            return 0.0, "No se pudo interpretar la fecha/hora de entrada."

        fin = fh_salida if isinstance(fh_salida, datetime) else datetime.now()
        diff = fin - fh_entrada
        total_min = max(0, int(diff.total_seconds() // 60))
        horas = math.ceil(total_min / 60.0) if total_min > 0 else 0
        valor = horas * tarifa
        detalle = (
            f"Tiempo parqueado: {total_min} minuto(s) ≈ {horas} hora(s) facturadas • "
            f"Tarifa: $ {tarifa:,.0f}/hora".replace(",", ".")
        )
        return valor, detalle

    def _pp_cobrar(self):
        if not self._pp_current_id:
            messagebox.showinfo("Punto de pago", "Primero busque un ticket válido antes de cobrar.")
            return
        if not messagebox.askyesno(
            "Confirmar cobro",
            f"¿Registrar salida y cobro para el ticket VEH_ID={self._pp_current_id}?"
        ):
            return
        try:
            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError("No se pudo conectar a la base de datos.")
            cur = conn.cursor()
            cur.execute(f"""
                UPDATE {TABLA_VEHICULOS}
                   SET VEH_FH_SALIDA = CURRENT_TIMESTAMP,
                       VEH_FE_SALIDA = CURRENT_DATE
                 WHERE VEH_ID = ?
                   AND VEH_FH_SALIDA IS NULL
            """, [self._pp_current_id])
            conn.commit()
            cur.close(); conn.close()
            messagebox.showinfo("Punto de pago", "Salida registrada correctamente.")
            self._pp_buscar_ticket()
        except Exception as e:
            messagebox.showerror("Punto de pago — Cobro", str(e))

    def _pp_limpiar(self):
        self.pp_placa_var.set("")
        self.pp_ticket_var.set("")
        self._pp_current_id = None
        self._pp_current_entrada = None
        self.pp_resumen_label.configure(text="Sin ticket cargado.")
        self.pp_monto_label.configure(text="Valor a pagar: $ 0")
        self.pp_info_label.configure(text="Ingrese placa o ticket y presione buscar.")

if __name__ == "__main__":
    app = PuntoPagoApp(sede="SEDE-TEST")
    app.mainloop()
