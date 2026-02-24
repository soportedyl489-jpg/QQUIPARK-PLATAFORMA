# ===============================
# MODULO PUNTO DE PAGO PARQUEADERO
# ===============================

import fdb
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import math

# =========================
# CONFIGURACIÓN FIREBIRD
# =========================
FB_DSN = r"localhost/3050:C:\DB\PARQUEADERO.FDB"   # <-- ajusta ruta
FB_USER = "SYSDBA"
FB_PASSWORD = "masterkey"
FB_CHARSET = "UTF8"


# =========================
# CONEXIÓN BD
# =========================
def db_connect():
    return fdb.connect(
        dsn=FB_DSN,
        user=FB_USER,
        password=FB_PASSWORD,
        charset=FB_CHARSET
    )


# =========================
# SP TARIFA AUTOMÁTICA
# =========================
def sp_autotarifas(con, fecha):
    cur = con.cursor()
    cur.execute("SELECT TARIFA FROM SP$AUTOTARIFAS(?)", (fecha,))
    row = cur.fetchone()
    if not row:
        raise Exception("SP$AUTOTARIFAS no devolvió tarifa")
    return row[0]


# =========================
# DATOS TARIFA
# =========================
def get_tarifa_info(con, tarifa):
    cur = con.cursor()

    # Bloque y valor
    cur.execute("""
        SELECT FIRST 1 TSS_TIEMPO, TSS_VALOR
        FROM TB$TARIFA_SUBSEGMENTOS
        WHERE TSS_TFA_CODIGO = ?
    """, (tarifa,))
    tss_tiempo, valor = cur.fetchone()
    bloque_min = tss_tiempo.hour * 60 + tss_tiempo.minute

    # IVA
    cur.execute("""
        SELECT imp.IMP_PORCENTAJE
        FROM TB$TARIFA_IMPUESTOS tim
        JOIN TB$IMPUESTOS imp ON imp.IMP_CODIGO = tim.TIM_IMP_CODIGO
        WHERE tim.TIM_TFA_CODIGO = ?
    """, (tarifa,))
    iva = cur.fetchone()[0]

    return bloque_min, valor, iva


# =========================
# CALCULO COBRO
# =========================
def calcular_cobro(con, entrada, salida):
    tarifa = sp_autotarifas(con, salida)
    bloque_min, valor_bloque, iva_pct = get_tarifa_info(con, tarifa)

    minutos = int((salida - entrada).total_seconds() / 60)
    if minutos <= 0:
        minutos = 1

    bloques = math.ceil(minutos / bloque_min)
    subtotal = bloques * valor_bloque
    iva = round(subtotal * (iva_pct / 100))
    total = subtotal + iva

    return tarifa, minutos, bloques, subtotal, iva, total


# =========================
# INTERFAZ GRAFICA
# =========================
class PuntoPagoApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Punto de Pago - Parqueadero")
        self.geometry("520x420")
        self.resizable(False, False)

        self.con = db_connect()
        self.build_ui()

    def build_ui(self):
        ttk.Label(self, text="ENTRADA (YYYY-MM-DD HH:MM)", font=("Segoe UI", 10)).pack(pady=5)
        self.ent_entrada = ttk.Entry(self, width=30)
        self.ent_entrada.pack()

        ttk.Label(self, text="SALIDA (YYYY-MM-DD HH:MM)", font=("Segoe UI", 10)).pack(pady=5)
        self.ent_salida = ttk.Entry(self, width=30)
        self.ent_salida.pack()

        ttk.Button(self, text="CALCULAR COBRO", command=self.calcular).pack(pady=15)

        self.lbl_resultado = ttk.Label(self, text="", font=("Segoe UI", 10))
        self.lbl_resultado.pack(pady=10)

    def calcular(self):
        try:
            entrada = datetime.strptime(self.ent_entrada.get(), "%Y-%m-%d %H:%M")
            salida = datetime.strptime(self.ent_salida.get(), "%Y-%m-%d %H:%M")

            tarifa, minutos, bloques, subtotal, iva, total = calcular_cobro(
                self.con, entrada, salida
            )

            self.lbl_resultado.config(
                text=(
                    f"Tarifa: {tarifa}\n"
                    f"Minutos: {minutos}\n"
                    f"Bloques: {bloques}\n"
                    f"Subtotal: {subtotal}\n"
                    f"IVA: {iva}\n"
                    f"TOTAL: {total}"
                )
            )

        except Exception as e:
            messagebox.showerror("Error", str(e))


# =========================
# MAIN
# =========================
if __name__ == "__main__":
    app = PuntoPagoApp()
    app.mainloop()
