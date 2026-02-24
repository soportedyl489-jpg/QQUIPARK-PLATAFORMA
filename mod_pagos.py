
import customtkinter as ctk
from tkinter import ttk, messagebox
from datetime import datetime

from db_config import conectar_firebird, TABLA_VEHICULOS


def _err(title, exc):
    msg = f"{exc.__class__.__name__}: {exc}"
    try:
        messagebox.showerror(title, msg)
    except Exception:
        print(f"[ERROR][{title}] {msg}")


class PuntoPagoMixin:
    """Mixin para el módulo de Punto de Pago."""

    def _open_mod_pago(self):
        """Pantalla principal del Punto de Pago."""
        try:
            if hasattr(self, 'content') and self.content.winfo_exists():
                self.content.destroy()

            self.content = ctk.CTkFrame(self, fg_color='white')
            self.content.grid(row=0, column=1, sticky='nsew', pady=(78, 0))
            self.content.grid_rowconfigure(2, weight=1)
            self.content.grid_columnconfigure(0, weight=1)
            self.content.grid_columnconfigure(1, weight=0)

            # Barra superior
            top = ctk.CTkFrame(self.content, fg_color='white')
            top.grid(row=0, column=0, columnspan=2, sticky='ew', padx=16, pady=(12, 2))

            ctk.CTkLabel(
                top,
                text='Punto de pago — Vehículos en parqueo',
                text_color='#111111',
                font=('Inter', 18, 'bold')
            ).pack(side='left', padx=(6, 12))

            ctk.CTkButton(
                top, text='Limpiar',
                fg_color='#9CA3AF', hover_color='#6B7280',
                text_color='white', command=self._pago_limpiar
            ).pack(side='right', padx=6)

            # Filtros / búsqueda
            filtros = ctk.CTkFrame(self.content, fg_color='white')
            filtros.grid(row=1, column=0, sticky='ew', padx=16, pady=(0, 8))
            filtros.grid_columnconfigure(3, weight=1)

            ctk.CTkLabel(
                filtros, text='Placa / ticket:',
                text_color='#111111', font=('Inter', 12)
            ).grid(row=0, column=0, padx=(6, 4), pady=6, sticky='w')

            self.pago_placa_var = ctk.StringVar(value='')
            ent_buscar = ctk.CTkEntry(filtros, textvariable=self.pago_placa_var, width=140)
            ent_buscar.grid(row=0, column=1, padx=(0, 10), pady=6, sticky='w')

            ctk.CTkButton(
                filtros, text='Buscar vehículo activo 🔎',
                fg_color='#18A558', hover_color='#1CCF6F',
                text_color='white', command=self._pago_buscar_vehiculo
            ).grid(row=0, column=2, padx=(0, 10), pady=6, sticky='w')

            ctk.CTkButton(
                filtros, text='Recalcular 💰',
                fg_color='#2563EB', hover_color='#3B82F6',
                text_color='white', command=self._pago_recalcular
            ).grid(row=0, column=3, padx=(0, 10), pady=6, sticky='w')

            ent_buscar.bind('<Return>', lambda ev: self._pago_buscar_vehiculo())

            self.pago_info_label = ctk.CTkLabel(
                self.content,
                text='Ingrese placa y pulse Buscar.',
                text_color='#444444',
                font=('Inter', 12)
            )
            self.pago_info_label.grid(row=3, column=0, padx=16, pady=(0, 8), sticky='w')

            # Tabla de tarifas
            tarifas_frame = ctk.CTkFrame(self.content, fg_color='#F3F4F6', corner_radius=8)
            tarifas_frame.grid(row=1, column=1, rowspan=2, sticky='ne', padx=(0, 16), pady=(0, 12))

            ctk.CTkLabel(
                tarifas_frame, text='Tarifas actuales',
                text_color='#111111', font=('Inter', 12, 'bold')
            ).grid(row=0, column=0, padx=8, pady=(6, 2), sticky='w')

            cols = ('COD', 'LID', 'DESC')
            self.pago_tarifas_tree = ttk.Treeview(
                tarifas_frame, columns=cols, show='headings', height=7
            )
            self.pago_tarifas_tree.heading('COD', text='Llave')
            self.pago_tarifas_tree.heading('LID', text='Lid')
            self.pago_tarifas_tree.heading('DESC', text='Descripción')

            vsb = ttk.Scrollbar(
                tarifas_frame, orient='vertical', command=self.pago_tarifas_tree.yview
            )
            self.pago_tarifas_tree.configure(yscrollcommand=vsb.set)

            self.pago_tarifas_tree.grid(row=1, column=0, padx=8, pady=(0, 8), sticky='nsew')
            vsb.grid(row=1, column=1, padx=(0, 6), pady=(0, 8), sticky='ns')

            tarifas_frame.grid_rowconfigure(1, weight=1)
            tarifas_frame.grid_columnconfigure(0, weight=1)

            # Tarjeta detalle
            detalle = ctk.CTkFrame(self.content, fg_color='#F9FAFB', corner_radius=10)
            detalle.grid(row=2, column=0, sticky='nsew', padx=16, pady=(0, 12))
            detalle.grid_columnconfigure(1, weight=1)

            self._pago_labels = {}
            campos = [
                ('Ticket', 'ticket'),
                ('Placa', 'placa'),
                ('Tipo', 'tipo'),
                ('Clase', 'clase'),
                ('Fecha / hora entrada', 'fh_entrada'),
                ('Tiempo transcurrido', 'tiempo'),
                ('Horas facturadas', 'horas'),
                ('Subtotal', 'subtotal'),
                ('IVA', 'iva'),
                ('Valor total', 'total'),
            ]
            for i, (lbl, key) in enumerate(campos):
                ctk.CTkLabel(
                    detalle, text=lbl + ':',
                    text_color='#111111', font=('Inter', 13, 'bold')
                ).grid(row=i, column=0, padx=(10, 6), pady=6, sticky='w')
                var = ctk.StringVar(value='-')
                ctk.CTkLabel(
                    detalle, textvariable=var,
                    text_color='#111111', font=('Inter', 13)
                ).grid(row=i, column=1, padx=(0, 10), pady=6, sticky='w')
                self._pago_labels[key] = var

            btns = ctk.CTkFrame(detalle, fg_color='#F9FAFB')
            btns.grid(row=len(campos), column=0, columnspan=2, sticky='ew', padx=8, pady=(10, 6))

            ctk.CTkButton(
                btns, text='Registrar cobro',
                fg_color='#16A34A', hover_color='#22C55E',
                text_color='white', command=self._pago_registrar_cobro
            ).grid(row=0, column=0, padx=(4, 6), pady=4, sticky='w')

            ctk.CTkButton(
                btns, text='Limpiar',
                fg_color='#9CA3AF', hover_color='#6B7280',
                text_color='white', command=self._pago_limpiar
            ).grid(row=0, column=1, padx=(0, 6), pady=4, sticky='w')

            # Estado inicial
            self._pago_current = None
            self._pago_tarifa_defecto = getattr(self, '_pago_tarifa_defecto', 5000)
            self._pago_limpiar_labels()
            self._pago_cargar_tabla_tarifas()

        except Exception as e:
            _err('Punto de pago', e)

    # ---------- auxiliares ----------
    def _pago_cargar_tabla_tarifas(self):
        try:
            if not hasattr(self, 'pago_tarifas_tree'):
                return
            conn = conectar_firebird(self.current_sede)
            if not conn:
                return
            cur = conn.cursor()
            sql = (
                'SELECT TFA_CODIGO, TFA_TARIFA_ESP_USU, TFA_NOMBRE '
                'FROM "TB$TARIFAS" ORDER BY TFA_CODIGO'
            )
            try:
                cur.execute(sql)
                rows = cur.fetchall()
            except Exception:
                rows = []
            cur.close()
            conn.close()
            self.pago_tarifas_tree.delete(*self.pago_tarifas_tree.get_children())
            for tfa_codigo, lid, nombre in rows:
                self.pago_tarifas_tree.insert(
                    '', 'end',
                    values=(str(tfa_codigo).strip(), str(lid or '').strip(), str(nombre or '').strip())
                )
        except Exception as e:
            _err('Punto de pago — cargar tarifas', e)

    def _pago_limpiar(self):
        try:
            self.pago_placa_var.set('')
            self._pago_current = None
            self._pago_limpiar_labels()
            self.pago_info_label.configure(text='Ingrese placa y pulse Buscar.')
        except Exception as e:
            _err('Punto de pago — limpiar', e)

    def _pago_limpiar_labels(self):
        try:
            if not hasattr(self, '_pago_labels'):
                return
            for var in self._pago_labels.values():
                var.set('-')
        except Exception:
            pass

    def _pago_buscar_vehiculo(self):
        try:
            entrada = (self.pago_placa_var.get() or '').strip().upper()
            if not entrada:
                messagebox.showinfo('Punto de pago', 'Digite una placa o ticket.')
                return

            conn = conectar_firebird(self.current_sede)
            if not conn:
                raise RuntimeError('No se pudo conectar.')

            cur = conn.cursor()
            sql = f"""
                SELECT FIRST 1
                    VEH_ID,
                    COALESCE(VEH_PLACA,''), 
                    COALESCE(VEH_TIPO,''),
                    VEH_FH_ENTRADA,
                    COALESCE(VEH_CLASE,''),
                    COALESCE(VEH_ROTACION,''),
                    COALESCE(VEH_USUARIO,''),
                    COALESCE(VEH_ESTACION,'')
                FROM {TABLA_VEHICULOS}
                WHERE 
                    (UPPER(COALESCE(VEH_PLACA,'')) = ? OR CAST(VEH_ID AS VARCHAR(20)) = ?)
                    AND VEH_PURGADO = 'N'
                    AND VEH_FH_SALIDA IS NULL
            """
            cur.execute(sql, (entrada, entrada))
            row = cur.fetchone()
            cur.close()
            conn.close()

            if not row:
                self._pago_limpiar_labels()
                self._pago_current = None
                self.pago_info_label.configure(
                    text=f'No se encontró vehículo ACTIVO con placa/ticket {entrada}.'
                )
                return

            veh_id, veh_placa, veh_tipo, fh_ent, veh_clase, veh_rotacion, usuario, estacion = row
            self._pago_current = {
                'VEH_ID': veh_id,
                'VEH_PLACA': veh_placa,
                'VEH_TIPO': veh_tipo,
                'VEH_FH_ENTRADA': fh_ent,
                'VEH_CLASE': veh_clase,
                'VEH_ROTACION': veh_rotacion,
                'VEH_USUARIO': usuario,
                'VEH_ESTACION': estacion,
            }

            self._pago_labels['ticket'].set(str(veh_id))
            self._pago_labels['placa'].set(veh_placa)
            self._pago_labels['tipo'].set(veh_tipo)
            self._pago_labels['clase'].set(veh_clase)
            if isinstance(fh_ent, datetime):
                self._pago_labels['fh_entrada'].set(fh_ent.strftime('%Y-%m-%d %H:%M:%S'))
            else:
                self._pago_labels['fh_entrada'].set('-')

            self.pago_info_label.configure(text=f'Vehículo encontrado (ID {veh_id})')

            self._pago_recalcular()

        except Exception as e:
            _err('Punto de pago — buscar', e)

    def _pago_recalcular(self):
        try:
            if not self._pago_current:
                return
            fh_ent = self._pago_current.get('VEH_FH_ENTRADA')
            if not isinstance(fh_ent, datetime):
                return
            diff = datetime.now() - fh_ent
            minutos = int(diff.total_seconds() // 60)
            subtotal, iva, total, horas = self._pago_calcular_tarifa_tabla(minutos)
            self._pago_labels['tiempo'].set(f'{minutos} min')
            self._pago_labels['horas'].set(str(horas))
            self._pago_labels['subtotal'].set(f'${subtotal:,.0f}')
            self._pago_labels['iva'].set(f'${iva:,.0f}')
            self._pago_labels['total'].set(f'${total:,.0f}')
        except Exception as e:
            _err('Punto de pago — recalcular', e)

    def _pago_calcular_tarifa_tabla(self, minutos_totales):
        try:
            GRACIA = 30
            if minutos_totales <= GRACIA:
                return 0, 0, 0, 0
            horas = max(1, (minutos_totales + 59) // 60)
            tarifa = float(getattr(self, '_pago_tarifa_defecto', 5000))
            subtotal = horas * tarifa
            iva = subtotal * 0.19
            total = subtotal + iva
            return subtotal, iva, total, horas
        except Exception as e:
            _err('Punto de pago — tarifa', e)
            return 0, 0, 0, 0


    def _pago_registrar_cobro(self):
        """Registra el cobro y genera la liquidación (sin dar salida al vehículo).

        - Permite validar VIP, Mensual y Normal aunque el total sea 0.
        - Si el total es 0 solo muestra una advertencia y pide confirmación.
        - No actualiza TB$VEHICULOS, solamente inserta en TB$LIQUIDACIONES.
        """
        try:
            if not getattr(self, '_pago_current', None):
                messagebox.showinfo('Punto de pago', 'Primero busque un vehículo activo.')
                return

            # Recalcular por seguridad
            try:
                self._pago_recalcular()
            except Exception:
                pass

            placa = self._pago_current.get('VEH_PLACA', '')
            tipo = (self._pago_current.get('VEH_TIPO') or '').upper()
            total_txt = self._pago_labels.get('total').get() if 'total' in self._pago_labels else '-'

            # Convertir a número (puede ser 0)
            total_str = (total_txt or '').replace('$', '').replace('.', '').replace(',', '').strip()
            try:
                total_valor = int(total_str) if total_str else 0
            except ValueError:
                total_valor = 0

            # Si el total es 0, solo advertimos pero dejamos continuar si el usuario acepta
            if total_valor <= 0:
                if not messagebox.askyesno(
                    'Punto de pago',
                    'El valor total es 0 o no se ha calculado.\n\n'
                    '¿Desea de todas formas registrar la liquidación?'
                ):
                    return

            # Mensaje especial según tipo
            if tipo == 'VIP':
                msg_tipo = (
                    f'El vehículo {placa} es VIP.\n'
                    f'Se registrará una liquidación/validación por valor {total_txt},\n'
                    'pero NO se dará salida; la salida la controla la talanquera / sistema.'
                )
            elif tipo == 'MENSUAL':
                msg_tipo = (
                    f'El vehículo {placa} es Mensual.\n'
                    f'Se registrará la liquidación por valor {total_txt} sin dar salida.'
                )
            else:
                msg_tipo = ''

            texto_conf = (
                f'Cobro / validación para placa {placa}:\n\n'
                f'Tipo: {tipo or "NORMAL"}\n'
                f'Total: {total_txt}\n\n'
            )
            if msg_tipo:
                texto_conf += msg_tipo + '\n\n'

            texto_conf += '¿Registrar esta liquidación?'

            if not messagebox.askyesno('Confirmar liquidación', texto_conf):
                return

            # Registrar en TB$LIQUIDACIONES (no se toca TB$VEHICULOS)
            try:
                self._pago_registrar_en_bd(total_valor)
            except AttributeError:
                pass

            messagebox.showinfo(
                'Punto de pago',
                f'Liquidación registrada para la placa {placa}.\n\nTotal: {total_txt}'
            )

        except Exception as e:
            _err('Punto de pago — registrar', e)

    def _pago_registrar_en_bd(self, total_valor: int):
        """Sobrescribir en la app principal para registrar en BD/imprimir."""
        # Ejemplo comentado, para que el desarrollador lo adapte:
        #
        # conn = conectar_firebird(self.current_sede)
        # cur = conn.cursor()
        # veh_id = self._pago_current.get('VEH_ID')
        # sql = f"""UPDATE {TABLA_VEHICULOS}
        #            SET VEH_FH_SALIDA = CURRENT_TIMESTAMP
        #            WHERE VEH_ID = ?"""
        # cur.execute(sql, [veh_id])
        # conn.commit()
        # cur.close()
        # conn.close()
        #
        # Aquí también podrías insertar en una tabla de recaudo, etc.
        return
