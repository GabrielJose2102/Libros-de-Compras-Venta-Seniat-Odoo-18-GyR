from odoo import models, fields, api, _
from odoo.exceptions import UserError
import io, base64
from decimal import Decimal, ROUND_HALF_UP

try:
    import xlsxwriter
except Exception:
    xlsxwriter = None

LVS_GROUP_IVA = ('IVA','I.V.A','VAT')  # posibles nombres del grupo de impuestos

class LibroCompraWizard(models.TransientModel):
    _name = 'libro.compra.wizard'
    _description = 'Wizard para generar Libro de Compras SENIAT'

    date_from = fields.Date(string='Fecha desde', required=True)
    date_to = fields.Date(string='Fecha hasta', required=True)
    journal_ids = fields.Many2many('account.journal', string='Diarios', required=True)
    currency_id = fields.Many2one('res.currency', string='Moneda', help='Opcional: filtrar por moneda específica')

    # Clasificación dinámica de alícuotas
    general_rate = fields.Float(string='Alícuota General %', default=16.0, help='Usado para clasificar impuestos como General')
    reduced_max_rate = fields.Float(string='Umbral Alícuota Reducida %', default=8.0, help='Impuestos con tasa >0 y <= este valor se consideran Reducidos')
    additional_min_rate = fields.Float(string='Umbral Alícuota Adicional %', default=31.0, help='Impuestos con tasa >= este valor se consideran Adicionales')

    def _get_moves(self):
        self.ensure_one()
        domain = [
            ('move_type', 'in', ('in_invoice', 'in_refund')),
            ('state', 'in', ('posted',)),  # Excluimos canceladas
            ('date', '>=', self.date_from),
            ('date', '<=', self.date_to),
            ('journal_id', 'in', self.journal_ids.ids),
            ('currency_id.name', 'in', ['USD', 'VES']),  # toma solo USD y VES
        ]
        return self.env['account.move'].search(domain, order='date, name')
    
        """ domain = [
            ('move_type', 'in', ('in_invoice', 'in_refund')),
            ('state', 'in', ('posted',)),  # Excluimos canceladas
            ('invoice_date', '>=', self.date_from),
            ('invoice_date', '<=', self.date_to),
            ('journal_id', 'in', self.journal_ids.ids),
        ]
        if self.currency_id:
            domain.append(('currency_id', '=', self.currency_id.id))
        return self.env['account.move'].search(domain, order='invoice_date, name') """

    # ---------- Helpers de cálculo ----------
    def _is_iva_tax(self, tax):
        group_name = (tax.tax_group_id.name or '').upper()
        return any(k in group_name for k in LVS_GROUP_IVA)

    def _bucket_for_rate(self, rate):
        """Devuelve 'general' | 'reducida' | 'adicional' para una tasa dada."""
        if rate is None:
            return None
        r = float(rate)
        if r <= 0.0:
            return None
        if r >= self.additional_min_rate:
            return 'adicional'
        if r <= self.reduced_max_rate:
            return 'reducida'
        return 'general'

    def _compute_line_taxes(self, move, line):
        """Usa compute_all para obtener bases e impuestos por tasa (sólo IVA). Considera exentas las líneas sin impuestos o con impuestos al 0%."""
        res = {'general': {'base':0.0,'tax':0.0, 'rate': self.general_rate},
               'reducida': {'base':0.0,'tax':0.0, 'rate': 0.0},
               'adicional': {'base':0.0,'tax':0.0, 'rate': 0.0},
               'exentas': 0.0}
        # Si no hay impuestos, es exenta
        if not line.tax_ids:
            res['exentas'] += line.price_subtotal
            return res

        # Si todos los impuestos son 0% (o no son IVA), es exenta
        all_zero = True
        for tax in line.tax_ids:
            if self._is_iva_tax(tax) and tax.amount and tax.amount != 0.0:
                all_zero = False
                break
        if all_zero:
            res['exentas'] += line.price_subtotal
            return res

        compute = line.tax_ids.compute_all(
            line.price_unit,
            currency=move.currency_id,
            quantity=line.quantity,
            product=line.product_id,
            partner=move.partner_id
        )

        taxes = compute.get('taxes', [])
        any_iva = False
        for t in taxes:
            tax = self.env['account.tax'].browse(t['id'])
            if not self._is_iva_tax(tax):
                continue
            any_iva = True
            rate = tax.amount or 0.0
            bucket = self._bucket_for_rate(rate)
            if not bucket:
                continue
            res[bucket]['base'] += t.get('base', 0.0)
            res[bucket]['tax'] += t.get('amount', 0.0)
            res[bucket]['rate'] = rate
        if not any_iva:
            res['exentas'] += line.price_subtotal
        return res
    

    """ def _compute_line_taxes(self, move, line):
        Usa compute_all para obtener bases e impuestos por tasa (sólo IVA).
        res = {'general': {'base':0.0,'tax':0.0, 'rate': self.general_rate},
               'reducida': {'base':0.0,'tax':0.0, 'rate': 0.0},
               'adicional': {'base':0.0,'tax':0.0, 'rate': 0.0},
               'exentas': 0.0}
        if not line.tax_ids:
            res['exentas'] += line.price_subtotal
            return res

        compute = line.tax_ids.compute_all(
            line.price_unit,
            currency=move.currency_id,
            quantity=line.quantity,
            product=line.product_id,
            partner=move.partner_id
        )

        taxes = compute.get('taxes', [])
        any_iva = False
        for t in taxes:
            tax = self.env['account.tax'].browse(t['id'])
            if not self._is_iva_tax(tax):
                continue
            any_iva = True
            rate = tax.amount or 0.0
            bucket = self._bucket_for_rate(rate)
            if not bucket:
                continue
            res[bucket]['base'] += t.get('base', 0.0)
            res[bucket]['tax'] += t.get('amount', 0.0)
            res[bucket]['rate'] = rate
        if not any_iva:
            res['exentas'] += line.price_subtotal
        return res """

    def _get_iva_retenido_a_proveedor(self, move):
        """Suma líneas con tag/grupo que contenga 'Retención' e 'IVA' para compras.
        En compras, el balance ya refleja correctamente el monto retenido."""
        amount = 0.0
        for ml in move.line_ids:
            tag_names = ' '.join(ml.tax_tag_ids.mapped('name') or []).lower()
            grp = (ml.tax_line_id.tax_group_id.name or '').lower() if ml.tax_line_id else ''
            if ('ret' in tag_names and 'iva' in tag_names) or ('ret' in grp and 'iva' in grp):
                # En compras no invertimos el signo
                amount += ml.balance
        return amount

    
    ####################################################################################
    # Obtener si la factura tiene notas de credito o débito
    def _get_related_notes(self, move):
        """Devuelve los números de notas de crédito o débito relacionadas con la factura usando journal_invoice_number si existe."""
        notes = {
            'debit': [],
            'credit': []
        }
        for related in move.reversed_entry_id:
            number = related.journal_invoice_number or related.name or ''
            if related.move_type == 'in_refund':
                notes['credit'].append(number)
            elif related.move_type == 'in_invoice':
                notes['debit'].append(number)
        return notes
    
            



    def _get_exportation_info(self, move):
        """Devuelve información de exportación si aplica."""
        return {
            'exportation_number': move.exportation_number or '',
            'exportation_file_number': move.exportation_file_number or '',
            'exportation_case_number': move.exportation_case_number or ''
        }

    def _get_invoice_number(self, move):
        """Devuelve el número de factura, considerando la serie si aplica."""
        if move.invoice_series_id:
            return f"{move.invoice_series_id.name} {move.name}"
        return move.name
    ####################################################################################

    # ---------- Generación XLSX ----------
    def action_generate_xlsx(self):
        self.ensure_one()
        moves = self._get_moves()

        if xlsxwriter is None:
            raise UserError(_('El servidor no tiene el paquete xlsxwriter instalado. Instálalo con: pip install xlsxwriter'))

        output = io.BytesIO()
        wb = xlsxwriter.Workbook(output, {'in_memory': True})

        # formatos
        f_title = wb.add_format({'bold': True, 'align':'center', 'valign':'vcenter', 'font_size': 12})
        f_hdr = wb.add_format({'bold': True, 'bg_color':'#EEEEEE', 'border':1, 'align':'center', 'text_wrap':True})
        f_txt = wb.add_format({'border':1})
        f_num = wb.add_format({'border':1, 'num_format':'#,##0.0000'})
        f_pct = wb.add_format({'border':1, 'num_format':'0.00%'})
        f_date = wb.add_format({'border':1, 'num_format':'yyyy-mm-dd'})
        f_box = wb.add_format({'border':1})
        f_box_bold = wb.add_format({'border':1, 'bold':True})
        f_num_bold = wb.add_format({'border': 1, 'bold': True, 'num_format': '#,##0.0000'})

        ws = wb.add_worksheet('Libro de Compras')

        # Encabezado
        company = self.env.company
        ws.merge_range(0,0,0,15, company.name or 'EMPRESA', f_title)
        ws.merge_range(1,0,1,15, _('LIBRO DE COMPRAS'), f_title)
        ws.write(2,0, _('Desde'))
        ws.write(2,1, str(self.date_from))
        ws.write(2,2, _('Hasta'))
        ws.write(2,3, str(self.date_to))

        headers = [
            'Ord','Fecha de la Factura','RIF o Cédula','Nombre o Razón Social',
            'Número de Factura','Serie','Nro. Ctrl','Tipo Transacción',
            'Número Nota Débito','Número Planilla de Importación','Número Expediente Importación',
            'Número Nota Crédito','Número Factura Afectada',
            'Total Compras Incluyendo IVA','Compras Exentas o Exoneradas',
            'Base Imponible (Gral)','% Alic','Impuesto IVA (Gral)',
            'IVA Retenido por el Comprador','Comprobante Retención','IVA Percibido'
        ]

        start_row = 4
        for c, h in enumerate(headers):
            ws.write(start_row, c, h, f_hdr)
        widths = [5,14,16,28,18,8,12,12,20,20,20,20,20,22,22,18,8,18,24,24,16]
        for i, w in enumerate(widths):
            ws.set_column(i, i, w)

        row = start_row + 1
        ordinal = 1

        # Totales para cuadro resumen
        totales = {'exentas':0.0,
                   'general_base':0.0,'general_iva':0.0,
                   'reducida_base':0.0,'reducida_iva':0.0,
                   'adicional_base':0.0,'adicional_iva':0.0,
                   'total_con_iva':0.0,
                   'iva_retenido':0.0}

        for m in moves:
            sign = -1.0 if m.move_type == 'out_refund' else 1.0

            # Usar rate_usd si la factura está en USD, si no, tasa 1
            tasa = 1.0
            if m.currency_id and m.currency_id.name == 'USD':
                tasa = getattr(m, 'rate_usd', 1.0)
                if not tasa or tasa == 0.0:
                    tasa = 1.0

            exentas = Decimal('0.0')
            g = {'base':Decimal('0.0'),'tax':Decimal('0.0'),'rate': self.general_rate}
            r = {'base':Decimal('0.0'),'tax':Decimal('0.0'),'rate': Decimal('0.0')}
            a = {'base':Decimal('0.0'),'tax':Decimal('0.0'),'rate': Decimal('0.0')}
            

            for line in m.invoice_line_ids:
                res = self._compute_line_taxes(m, line)
                # Multiplica cada monto por la tasa si la factura es en USD
                exentas += Decimal(str(res['exentas'])) * Decimal(str(tasa))
                for key, acc in (('general', g), ('reducida', r), ('adicional', a)):
                    acc['base'] += Decimal(str(res[key]['base'])) * Decimal(str(tasa))
                    acc['tax']  += Decimal(str(res[key]['tax'])) * Decimal(str(tasa))
                    if res[key]['rate']:
                        acc['rate'] = Decimal(str(res[key]['rate']))

            total_incl = (g['base'] + g['tax'] + r['base'] + r['tax'] + a['base'] + a['tax'] + exentas) * Decimal(str(sign))
            exentas *= Decimal(str(sign))
            g['base'] *= Decimal(str(sign)); g['tax'] *= Decimal(str(sign))
            r['base'] *= Decimal(str(sign)); r['tax'] *= Decimal(str(sign))
            a['base'] *= Decimal(str(sign)); a['tax'] *= Decimal(str(sign))

            """ total_incl = (g['base'] + g['tax'] + r['base'] + r['tax'] + a['base'] + a['tax'] + exentas) * sign
            exentas *= sign
            g['base'] *= sign; g['tax'] *= sign
            r['base'] *= sign; r['tax'] *= sign
            a['base'] *= sign; a['tax'] *= sign """

            # Solo aplica la tasa si la factura está en USD
            """ if m.currency_id and m.currency_id.name == 'USD':
                tasa = getattr(m, 'rate_usd', 1.0)
                if not tasa or tasa == 0.0:
                    tasa = 1.0
                iva_retenido = Decimal(str(self._get_iva_retenido_a_proveedor(m))) * Decimal(str(sign)) * Decimal(str(tasa))
            else:
                iva_retenido = Decimal(str(self._get_iva_retenido_a_proveedor(m))) * Decimal(str(sign)) """
            
            iva_retenido = Decimal(str(getattr(m, 'ret_iva_bs', 0.0))) * Decimal(str(sign))

            ws.write_number(row, 0, ordinal, f_txt)
            ws.write_datetime(row, 1, m.invoice_date or m.invoice_date, f_date)
            ws.write(row, 2, (m.partner_id.vat or ''), f_txt)
            ws.write(row, 3, (m.partner_id.name or ''), f_txt)
            ws.write(row, 4, m.x_nro_factura_proveedor or '', f_txt)
            ws.write(row, 5, getattr(m, 'lvs_serie', '') or '', f_txt)
            ws.write(row, 6, (m.x_nro_control or m.ref or ''), f_txt)
            ws.write(row, 7, '01-reg', f_txt)

            related_notes = self._get_related_notes(m)

            ws.write(row, 8,  ', '.join(related_notes['debit']) if related_notes['debit'] else '', f_txt) # Número Nota Débito
            ws.write(row, 9, '', f_txt)
            ws.write(row, 10, '', f_txt)
            ws.write(row, 11, ', '.join(related_notes['credit']) if related_notes['credit'] else '', f_txt) # Número Nota Crédito
            ws.write(row, 12, (m.journal_invoice_number or ''), f_txt)

            # Redondeo a 4 decimales
            def r4(val):
                return float(Decimal(val).quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP))

            ws.write_number(row, 13, r4(total_incl), f_num)
            ws.write_number(row, 14, r4(exentas), f_num)
            ws.write_number(row,15, r4(g['base']), f_num)
            """ ws.write_number(row,11, (g['rate']/100.0) if g['rate'] else 0.0, f_pct)
            ws.write_number(row,12, g['tax'], f_num) """
            ws.write_number(row,16, float(g['rate']) / 100, f_pct)  # divide entre 100 para formato %
            ws.write_number(row,17, r4(g['tax']), f_num)
            #ws.write_number(row,18, r4(r['base']), f_num)
            #ws.write_number(row,19, float(r['rate']) / 100, f_pct)
            #ws.write_number(row,20, r4(r['tax']), f_num)
            """ ws.write_number(row,14, (r['rate']/100.0) if r['rate'] else 0.0, f_pct)
            ws.write_number(row,15, r['tax'], f_num) """
            #ws.write_number(row,21, r4(a['base']), f_num)
            #ws.write_number(row,22, float(a['rate']) / 100, f_pct)
            #ws.write_number(row,23, r4(a['tax']), f_num)
            """ ws.write_number(row,17, (a['rate']/100.0) if a['rate'] else 0.0, f_pct)
            ws.write_number(row,18, a['tax'], f_num) """
            ws.write_number(row,18, r4(iva_retenido), f_num)
            ws.write(row,19, getattr(m, 'retencion_comprobante_iva', '') or '', f_txt)  # comprobante
            ws.write_number(row,20, 0.0, f_num)  # IVA percibido (si aplica)
            # ...el resto igual...


            # Suma a totales también con r4()
            totales['exentas'] += r4(exentas)
            totales['general_base'] += r4(g['base']); totales['general_iva'] += r4(g['tax'])
            totales['reducida_base'] += r4(r['base']); totales['reducida_iva'] += r4(r['tax'])
            totales['adicional_base'] += r4(a['base']); totales['adicional_iva'] += r4(a['tax'])
            totales['total_con_iva'] += r4(total_incl)
            totales['iva_retenido'] += r4(iva_retenido)


            print(f"Totales hasta ahora: {totales}")

            row += 1
            ordinal += 1

        # Fila Totales
        ws.write(row, 17, 'Totales', f_hdr)
        import xlsxwriter as xw
        columnas_totales = [13, 14, 15, 17, 18, 20]  # Ajustar según tu hoja
        for col in columnas_totales:
            col_letter = xw.utility.xl_col_to_name(col)
            first_data_row = start_row + 2
            last_data_row = row
            if last_data_row < first_data_row:
                last_data_row = first_data_row
            ws.write_formula(row, col, f'=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})', f_num_bold)


        
        """ for col in (16, 17, 18, 20, 21, 23, 24, 26, 27, 29):
            col_letter = xw.utility.xl_col_to_name(col)
            first_data_row = start_row + 2
            last_data_row = row
            if last_data_row < first_data_row:
                last_data_row = first_data_row
            ws.write_formula(row, col, f'=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})', f_num_bold) """
        

        """ ws.write(row, 17, 'Totales', f_hdr)
        import xlsxwriter as xw
        for col in (8,9,10,12,13,15,16,18,19,21):
            col_letter = xw.utility.xl_col_to_name(col)
            # Excel es 1-based, xlsxwriter es 0-based, pero las fórmulas usan 1-based
            first_data_row = start_row + 2 # +2 para saltar encabezado y +1 para Excel
            last_data_row = row
            if last_data_row < first_data_row:
                last_data_row = first_data_row
            ws.write_formula(row, col, f'=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})', f_num_bold) """
        

        """ for col in (8,9,10,12,13,15,16,18,19,21):totalestotales
            col_letter = xw.utility.xl_col_to_name(col)
            ws.write_formula(row, col, f'=SUM({col_letter}{start_row+2}:{col_letter}{row})', f_num_bold) """

        # Cuadro resumen
        box_row = row + 2
        box_col = 12
        ws.write(box_row, box_col, 'DESGLOSE', f_hdr) 
        ws.write(box_row, box_col+1, '', f_hdr) 
        ws.write(box_row, box_col+2, 'BASE IMPONIBLE', f_hdr) 
        ws.write(box_row, box_col+3, '', f_hdr) 
        ws.write(box_row, box_col+4, 'CRÉDITO FISCAL', f_hdr)
        """ ws.write(box_row, box_col+5, 'CRÉDITO FISCAL', f_hdr) """
        ws.write(box_row, box_col+5, 'IVA RETENIDO', f_hdr)

        r = box_row + 1
        ws.write(r, box_col, 'Total Compras Internas No Gravadas', f_box)
        ws.write(r, box_col+1, '30', f_box)
        ws.write_number(r, box_col+2, totales['exentas'], f_num)
        ws.write(r, box_col+3, '', f_box)
        ws.write_number(r, box_col+4, 0.0, f_num)
        """ ws.write_number(r, box_col+5, 0.0, f_num) """
        ws.write_number(r, box_col+5, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total compras de Importacion', f_box)
        ws.write(r, box_col+1, '31', f_box)
        for c in range(2,4): ws.write_number(r, box_col+c, 0.0, f_num)
        ws.write(r, box_col+3, '32', f_box)

        r += 1
        ws.write(r, box_col, 'Total Compras Internas Afectas solo Alícuota General', f_box)
        ws.write(r, box_col+1, '312', f_box)
        ws.write_number(r, box_col+2, totales['general_base'], f_num)
        ws.write(r, box_col+3, '322', f_box)
        ws.write_number(r, box_col+4, totales['general_iva'], f_num)
        """ ws.write_number(r, box_col+5, 0.0, f_num) """
        ws.write_number(r, box_col+5, 0.0, f_num)

        """ r += 1
        ws.write(r, box_col, 'Total Compras Internas Afectas en Alícuota General + Adicional', f_box)
        ws.write(r, box_col+1, '313', f_box)
        ws.write_number(r, box_col+2, totales['general_base']+totales['adicional_base'], f_num)
        ws.write(r, box_col+3, '323', f_box)
        ws.write_number(r, box_col+4, totales['general_iva']+totales['adicional_iva'], f_num)
        ws.write_number(r, box_col+6, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Compras Internas Afectas en Alícuota Reducida', f_box)
        ws.write(r, box_col+1, '332', f_box)
        ws.write_number(r, box_col+2, totales['reducida_base'], f_num)
        ws.write(r, box_col+3, '342', f_box)
        ws.write_number(r, box_col+4, totales['reducida_iva'], f_num)
        ws.write_number(r, box_col+5, 0.0, f_num)


        # Modificar
        r += 1
        ws.write(r, box_col, 'Total Compras Internas Afectas en Alícuota Reducida', f_box)
        ws.write(r, box_col+1, '333', f_box)
        ws.write_number(r, box_col+2, totales['reducida_base'], f_num)
        ws.write(r, box_col+3, '343', f_box)
        ws.write_number(r, box_col+4, totales['reducida_iva'], f_num)
        ws.write_number(r, box_col+5, 0.0, f_num)

        # Modificar
        r += 1
        ws.write(r, box_col, 'Total Compras Internas Afectas en Alícuota Reducida', f_box)
        ws.write(r, box_col+1, '33', f_box)
        ws.write_number(r, box_col+2, totales['reducida_base'], f_num)
        ws.write(r, box_col+3, '34', f_box)
        ws.write_number(r, box_col+4, totales['reducida_iva'], f_num)
        ws.write_number(r, box_col+5, 0.0, f_num) """


        r += 2
        ws.write(r, box_col, 'TOTAL', f_num_bold)
        ws.write(r, box_col+1, '35', f_box)
        import xlsxwriter as xw2
        ws.write_formula(r, box_col+2, f'=SUM({xw2.utility.xl_col_to_name(box_col+2)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+2)}{box_row+4})', f_num_bold)
        ws.write(r, box_col+3, '36', f_box)
        ws.write_formula(r, box_col+4, f'=SUM({xw2.utility.xl_col_to_name(box_col+4)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+4)}{box_row+4})', f_num_bold)
        """ ws.write_number(r, box_col+5, 0.0, f_num_bold) """
        """ ws.write_number(r, box_col+5, totales['iva_retenido'], f_num_bold) """
        ws.write_formula(r, box_col+5, f'=SUM({xw2.utility.xl_col_to_name(box_col+5)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+5)}{box_row+4})', f_num_bold)

        wb.close()
        output.seek(0)
        data = output.read()

        attachment = self.env['ir.attachment'].create({
            'name': 'libro_compras_seniat.xlsx',
            'type': 'binary',
            'datas': base64.b64encode(data),
            'res_model': 'libro.compra.wizard',
            'res_id': self.id,
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{attachment.id}?download=true',
            'target': 'new',
        }