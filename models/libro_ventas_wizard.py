import base64
import io
from odoo import models, fields, api
from odoo.exceptions import UserError

class LibroVentasWizard(models.TransientModel):
    _name = 'libro.ventas.wizard'
    _description = 'Wizard para generar el Libro de Ventas SENIAT'

    date_from = fields.Date(string='Desde', required=True)
    date_to = fields.Date(string='Hasta', required=True)
    journal_ids = fields.Many2many('account.journal', string='Diarios', required=True)
    currency_id = fields.Many2one('res.currency', string='Moneda', required=True)
    general_rate = fields.Float(string='Tasa General (%)', default=16.0)
    reduced_max_rate = fields.Float(string='Tasa Reducida Máx. (%)', default=8.0)
    additional_min_rate = fields.Float(string='Tasa Adicional Mín. (%)', default=31.0)

    def action_generate_xlsx(self):
        self.ensure_one()
        domain = [
            ('move_type', 'in', ['out_invoice', 'out_refund']),
            ('state', '=', 'posted'),
            ('invoice_date', '>=', self.date_from),
            ('invoice_date', '<=', self.date_to),
            ('journal_id', 'in', self.journal_ids.ids),
        ]
        invoices = self.env['account.move'].search(domain, order='invoice_date, name')

        if not invoices:
            raise UserError("No se encontraron facturas ni notas de crédito en el rango y diarios seleccionados.")

        # Crear archivo Excel en memoria
        output = io.BytesIO()
        import xlsxwriter
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        sheet = workbook.add_worksheet('Libro de Ventas')

        # Escribir encabezados
        headers = ['Fecha', 'Tipo', 'Nro Factura', 'Cliente', 'RIF', 'Total', 'Impuesto', 'Moneda']
        for col, header in enumerate(headers):
            sheet.write(0, col, header)

        # Escribir datos
        row = 1
        for inv in invoices:
            sheet.write(row, 0, str(inv.invoice_date))
            sheet.write(row, 1, dict(inv._fields['move_type'].selection).get(inv.move_type))
            sheet.write(row, 2, inv.name)
            sheet.write(row, 3, inv.partner_id.display_name)
            sheet.write(row, 4, inv.partner_id.vat or '')
            sheet.write(row, 5, inv.amount_total)
            # Suma de impuestos
            impuesto = sum(inv.line_ids.filtered(lambda l: l.tax_ids).mapped('tax_base_amount'))
            sheet.write(row, 6, impuesto)
            sheet.write(row, 7, inv.currency_id.name)
            row += 1

        workbook.close()
        output.seek(0)
        xlsx_data = output.read()

        # Crear attachment y retornar acción de descarga
        attachment = self.env['ir.attachment'].create({
            'name': 'Libro_Ventas_SENIAT.xlsx',
            'type': 'binary',
            'datas': base64.b64encode(xlsx_data),
            'res_model': self._name,
            'res_id': self.id,
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        })

        return {
            'type': 'ir.actions.act_url',
            'url': '/web/content/%s?download=true' % attachment.id,
            'target': 'self',
        }































from odoo import models, fields, api, _
from odoo.exceptions import UserError
import io, base64
from decimal import Decimal, ROUND_HALF_UP

try:
    import xlsxwriter
except Exception:
    xlsxwriter = None

LVS_GROUP_IVA = ('IVA','I.V.A','VAT')  # posibles nombres del grupo de impuestos

class LibroVentasWizard(models.TransientModel):
    _name = 'libro.ventas.wizard'
    _description = 'Wizard para generar Libro de Ventas SENIAT'

    date_from = fields.Date(string='Fecha desde', required=True)
    date_to = fields.Date(string='Fecha hasta', required=True)
    journal_ids = fields.Many2many('account.journal', string='Diarios', required=True)
    currency_id = fields.Many2one('res.currency', string='Moneda', help='Opcional: filtrar por moneda específica')

    # Clasificación dinámica de alícuotas
    general_rate = fields.Float(string='Alícuota General %', default=16.0, help='Usado para clasificar impuestos como General')
    reduced_max_rate = fields.Float(string='Umbral Alícuota Reducida %', default=8.0, help='Impuestos con tasa >0 y <= este valor se consideran Reducidos')
    additional_min_rate = fields.Float(string='Umbral Alícuota Adicional %', default=0.0, help='Impuestos con tasa >= este valor se consideran Adicionales')

    def _get_moves(self):
        self.ensure_one()
        domain = [
            ('move_type', 'in', ('out_invoice','out_refund')),
            ('state', 'in', ('posted',)),  # Excluimos canceladas
            ('invoice_date', '>=', self.date_from),
            ('invoice_date', '<=', self.date_to),
            ('journal_id', 'in', self.journal_ids.ids),
        ]
        if self.currency_id:
            domain.append(('currency_id', '=', self.currency_id.id))
        return self.env['account.move'].search(domain, order='invoice_date, name')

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

    def _get_iva_retenido_por_comprador(self, move):
        """Heurística genérica: suma líneas con tag/grupo que contenga 'Retención' e 'IVA'.
        Ajusta según tu configuración."""
        amount = 0.0
        for ml in move.line_ids:
            tag_names = ' '.join(ml.tax_tag_ids.mapped('name') or []).lower()
            grp = (ml.tax_line_id.tax_group_id.name or '').lower() if ml.tax_line_id else ''
            if ('ret' in tag_names and 'iva' in tag_names) or ('ret' in grp and 'iva' in grp):
                # balance en ventas es negativo para impuestos, lo invertimos a positivo como monto retenido
                amount += -ml.balance
        return amount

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

        ws = wb.add_worksheet('Libro de Ventas')

        # Encabezado
        company = self.env.company
        ws.merge_range(0,0,0,15, company.name or 'EMPRESA', f_title)
        ws.merge_range(1,0,1,15, _('LIBRO DE VENTAS'), f_title)
        ws.write(2,0, _('Desde'))
        ws.write(2,1, str(self.date_from))
        ws.write(2,2, _('Hasta'))
        ws.write(2,3, str(self.date_to))

        headers = [
            'Ord','Fecha de la Factura','RIF o Cédula','Nombre o Razón Social',
            'Número de Factura','Serie','Nro. Ctrl','Tipo Transacción',
            'Total Ventas Incluyendo IVA','Ventas Exentas o Exoneradas',
            'Base Imponible (Gral)','% Alic','Impuesto IVA (Gral)',
            'Base Imponible (Red)','% Alic','Impuesto IVA (Red)',
            'Base Imponible (Adic)','% Alic','Impuesto IVA (Adic)',
            'IVA Retenido por el Comprador','Comprobante Retención','IVA Percibido'
        ]
        start_row = 4
        for c, h in enumerate(headers):
            ws.write(start_row, c, h, f_hdr)
        widths = [5,14,16,28,18,8,12,12,22,22,18,8,18,18,8,18,18,8,18,24,24,16]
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

            iva_retenido = Decimal(str(self._get_iva_retenido_por_comprador(m))) * Decimal(str(sign)) * Decimal(str(tasa))

            # Redondeo a 4 decimales
            def r4(val):
                return float(Decimal(val).quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP))

            ws.write_number(row, 8, r4(total_incl), f_num)
            ws.write_number(row, 9, r4(exentas), f_num)
            ws.write_number(row,10, r4(g['base']), f_num)
            ws.write_number(row,12, r4(g['tax']), f_num)
            ws.write_number(row,13, r4(r['base']), f_num)
            ws.write_number(row,15, r4(r['tax']), f_num)
            ws.write_number(row,16, r4(a['base']), f_num)
            ws.write_number(row,18, r4(a['tax']), f_num)
            ws.write_number(row,19, r4(iva_retenido), f_num)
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
        ws.write(row, 7, 'Totales', f_hdr)
        import xlsxwriter as xw
        for col in (8,9,10,12,13,15,16,18,19,21):
            col_letter = xw.utility.xl_col_to_name(col)
            # Excel es 1-based, xlsxwriter es 0-based, pero las fórmulas usan 1-based
            first_data_row = start_row + 2 # +2 para saltar encabezado y +1 para Excel
            last_data_row = row
            if last_data_row < first_data_row:
                last_data_row = first_data_row
            ws.write_formula(row, col, f'=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})', f_num_bold)
        """ for col in (8,9,10,12,13,15,16,18,19,21):
            col_letter = xw.utility.xl_col_to_name(col)
            ws.write_formula(row, col, f'=SUM({col_letter}{start_row+2}:{col_letter}{row})', f_num_bold) """

        # Cuadro resumen
        box_row = row + 2
        box_col = 9
        ws.write(box_row, box_col, 'DESGLOSE', f_hdr); ws.write(box_row, box_col+1, 'BASE IMPONIBLE', f_hdr); ws.write(box_row, box_col+2, 'Débito Fiscal', f_hdr); ws.write(box_row, box_col+3, 'CRÉDITO FISCAL', f_hdr); ws.write(box_row, box_col+4, 'IVA RETENIDO', f_hdr)

        r = box_row + 1
        ws.write(r, box_col, 'Total Ventas Internas No Gravadas', f_box)
        ws.write_number(r, box_col+1, totales['exentas'], f_num); ws.write_number(r, box_col+2, 0.0, f_num); ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas de Exportación', f_box)
        for c in range(1,5): ws.write_number(r, box_col+c, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas Internas Afectas solo Alícuota General', f_box)
        ws.write_number(r, box_col+1, totales['general_base'], f_num); ws.write_number(r, box_col+2, totales['general_iva'], f_num); ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas Internas Afectas en Alícuota General + Adicional', f_box)
        ws.write_number(r, box_col+1, totales['general_base']+totales['adicional_base'], f_num)
        ws.write_number(r, box_col+2, totales['general_iva']+totales['adicional_iva'], f_num)
        ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas Internas Afectas en Alícuota Reducida', f_box)
        ws.write_number(r, box_col+1, totales['reducida_base'], f_num); ws.write_number(r, box_col+2, totales['reducida_iva'], f_num); ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 2
        ws.write(r, box_col, 'TOTAL', f_num_bold)
        import xlsxwriter as xw2
        ws.write_formula(r, box_col+1, f'=SUM({xw2.utility.xl_col_to_name(box_col+1)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+1)}{box_row+6})', f_num_bold)
        ws.write_formula(r, box_col+2, f'=SUM({xw2.utility.xl_col_to_name(box_col+2)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+2)}{box_row+6})', f_num_bold)
        ws.write_number(r, box_col+3, 0.0, f_num_bold)
        ws.write_number(r, box_col+4, totales['iva_retenido'], f_num_bold)

        wb.close()
        output.seek(0)
        data = output.read()

        attachment = self.env['ir.attachment'].create({
            'name': 'libro_ventas_seniat.xlsx',
            'type': 'binary',
            'datas': base64.b64encode(data),
            'res_model': 'libro.ventas.wizard',
            'res_id': self.id,
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{attachment.id}?download=true',
            'target': 'new',
        }






















    ########################
          #Codigo Base#
    ########################


from odoo import models, fields, api, _
from odoo.exceptions import UserError
import io, base64

try:
    import xlsxwriter
except Exception:
    xlsxwriter = None

LVS_GROUP_IVA = ('IVA','I.V.A','VAT')  # posibles nombres del grupo de impuestos

class LibroVentasWizard(models.TransientModel):
    _name = 'libro.ventas.wizard'
    _description = 'Wizard para generar Libro de Ventas SENIAT'

    date_from = fields.Date(string='Fecha desde', required=True)
    date_to = fields.Date(string='Fecha hasta', required=True)
    journal_ids = fields.Many2many('account.journal', string='Diarios', required=True)
    currency_id = fields.Many2one('res.currency', string='Moneda', help='Opcional: filtrar por moneda específica')

    # Clasificación dinámica de alícuotas
    general_rate = fields.Float(string='Alícuota General %', default=16.0, help='Usado para clasificar impuestos como General')
    reduced_max_rate = fields.Float(string='Umbral Alícuota Reducida %', default=8.0, help='Impuestos con tasa >0 y <= este valor se consideran Reducidos')
    additional_min_rate = fields.Float(string='Umbral Alícuota Adicional %', default=0.0, help='Impuestos con tasa >= este valor se consideran Adicionales')

    def _get_moves(self):
        self.ensure_one()
        domain = [
            ('move_type', 'in', ('out_invoice','out_refund')),
            ('state', 'in', ('posted',)),  # Excluimos canceladas
            ('invoice_date', '>=', self.date_from),
            ('invoice_date', '<=', self.date_to),
            ('journal_id', 'in', self.journal_ids.ids),
        ]
        if self.currency_id:
            domain.append(('currency_id', '=', self.currency_id.id))
        return self.env['account.move'].search(domain, order='invoice_date, name')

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

    def _get_iva_retenido_por_comprador(self, move):
        """Heurística genérica: suma líneas con tag/grupo que contenga 'Retención' e 'IVA'.
        Ajusta según tu configuración."""
        amount = 0.0
        for ml in move.line_ids:
            tag_names = ' '.join(ml.tax_tag_ids.mapped('name') or []).lower()
            grp = (ml.tax_line_id.tax_group_id.name or '').lower() if ml.tax_line_id else ''
            if ('ret' in tag_names and 'iva' in tag_names) or ('ret' in grp and 'iva' in grp):
                # balance en ventas es negativo para impuestos, lo invertimos a positivo como monto retenido
                amount += -ml.balance
        return amount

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
        f_num = wb.add_format({'border':1, 'num_format':'#,##0.00'})
        f_pct = wb.add_format({'border':1, 'num_format':'0.00%'})
        f_date = wb.add_format({'border':1, 'num_format':'yyyy-mm-dd'})
        f_box = wb.add_format({'border':1})
        f_box_bold = wb.add_format({'border':1, 'bold':True})

        ws = wb.add_worksheet('Libro de Ventas')

        # Encabezado
        company = self.env.company
        ws.merge_range(0,0,0,15, company.name or 'EMPRESA', f_title)
        ws.merge_range(1,0,1,15, _('LIBRO DE VENTAS'), f_title)
        ws.write(2,0, _('Desde'))
        ws.write(2,1, str(self.date_from))
        ws.write(2,2, _('Hasta'))
        ws.write(2,3, str(self.date_to))

        headers = [
            'Ord','Fecha de la Factura','RIF o Cédula','Nombre o Razón Social',
            'Número de Factura','Serie','Nro. Ctrl','Tipo Transacción',
            'Total Ventas Incluyendo IVA','Ventas Exentas o Exoneradas',
            'Base Imponible (Gral)','% Alic','Impuesto IVA (Gral)',
            'Base Imponible (Red)','% Alic','Impuesto IVA (Red)',
            'Base Imponible (Adic)','% Alic','Impuesto IVA (Adic)',
            'IVA Retenido por el Comprador','Comprobante Retención','IVA Percibido'
        ]
        start_row = 4
        for c, h in enumerate(headers):
            ws.write(start_row, c, h, f_hdr)
        widths = [5,14,16,28,18,8,12,12,22,22,18,8,18,18,8,18,18,8,18,24,24,16]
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

            exentas = 0.0
            g = {'base':0.0,'tax':0.0,'rate': self.general_rate}
            r = {'base':0.0,'tax':0.0,'rate': 0.0}
            a = {'base':0.0,'tax':0.0,'rate': 0.0}

            for line in m.invoice_line_ids:
                res = self._compute_line_taxes(m, line)
                exentas += res['exentas']
                for key, acc in (('general', g), ('reducida', r), ('adicional', a)):
                    acc['base'] += res[key]['base']
                    acc['tax']  += res[key]['tax']
                    if res[key]['rate']:
                        acc['rate'] = res[key]['rate']

            total_incl = (g['base'] + g['tax'] + r['base'] + r['tax'] + a['base'] + a['tax'] + exentas) * sign
            exentas *= sign
            g['base'] *= sign; g['tax'] *= sign
            r['base'] *= sign; r['tax'] *= sign
            a['base'] *= sign; a['tax'] *= sign

            iva_retenido = self._get_iva_retenido_por_comprador(m) * sign

            ws.write_number(row, 0, ordinal, f_txt)
            ws.write_datetime(row, 1, m.invoice_date or m.date, f_date)
            ws.write(row, 2, (m.partner_id.vat or ''), f_txt)
            ws.write(row, 3, (m.partner_id.name or ''), f_txt)
            ws.write(row, 4, m.name or '', f_txt)
            ws.write(row, 5, getattr(m, 'lvs_serie', '') or '', f_txt)
            ws.write(row, 6, (m.x_nro_control or m.ref or ''), f_txt)
            ws.write(row, 7, '01-reg', f_txt)

            ws.write_number(row, 8, total_incl, f_num)
            ws.write_number(row, 9, exentas, f_num)
            ws.write_number(row,10, g['base'], f_num)
            ws.write_number(row,11, (g['rate']/100.0) if g['rate'] else 0.0, f_pct)
            ws.write_number(row,12, g['tax'], f_num)
            ws.write_number(row,13, r['base'], f_num)
            ws.write_number(row,14, (r['rate']/100.0) if r['rate'] else 0.0, f_pct)
            ws.write_number(row,15, r['tax'], f_num)
            ws.write_number(row,16, a['base'], f_num)
            ws.write_number(row,17, (a['rate']/100.0) if a['rate'] else 0.0, f_pct)
            ws.write_number(row,18, a['tax'], f_num)

            ws.write_number(row,19, iva_retenido, f_num)
            ws.write(row,20, '', f_txt)  # comprobante
            ws.write_number(row,21, 0.0, f_num)  # IVA percibido (si aplica)


            """ print(
                f"Factura: {m.name} | exentas: {exentas} | general: {g} | reducida: {r} | adicional: {a} | total_incl: {total_incl} | iva_retenido: {iva_retenido}"
            ) """
            totales['exentas'] += exentas
            totales['general_base'] += g['base']; totales['general_iva'] += g['tax']
            totales['reducida_base'] += r['base']; totales['reducida_iva'] += r['tax']
            totales['adicional_base'] += a['base']; totales['adicional_iva'] += a['tax']
            totales['total_con_iva'] += total_incl
            totales['iva_retenido'] += iva_retenido


            print(f"Totales hasta ahora: {totales}")

            row += 1
            ordinal += 1

        # Fila Totales
        ws.write(row, 7, 'Totales', f_hdr)
        import xlsxwriter as xw
        for col in (8,9,10,12,13,15,16,18,19,21):
            col_letter = xw.utility.xl_col_to_name(col)
            # Excel es 1-based, xlsxwriter es 0-based, pero las fórmulas usan 1-based
            first_data_row = start_row + 2 # +2 para saltar encabezado y +1 para Excel
            last_data_row = row
            if last_data_row < first_data_row:
                last_data_row = first_data_row
            ws.write_formula(row, col, f'=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})', f_box_bold)
        """ for col in (8,9,10,12,13,15,16,18,19,21):
            col_letter = xw.utility.xl_col_to_name(col)
            ws.write_formula(row, col, f'=SUM({col_letter}{start_row+2}:{col_letter}{row})', f_box_bold) """

        # Cuadro resumen
        box_row = row + 2
        box_col = 9
        ws.write(box_row, box_col, 'DESGLOSE', f_hdr); ws.write(box_row, box_col+1, 'BASE IMPONIBLE', f_hdr); ws.write(box_row, box_col+2, 'Débito Fiscal', f_hdr); ws.write(box_row, box_col+3, 'CRÉDITO FISCAL', f_hdr); ws.write(box_row, box_col+4, 'IVA RETENIDO', f_hdr)

        r = box_row + 1
        ws.write(r, box_col, 'Total Ventas Internas No Gravadas', f_box)
        ws.write_number(r, box_col+1, totales['exentas'], f_num); ws.write_number(r, box_col+2, 0.0, f_num); ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas de Exportación', f_box)
        for c in range(1,5): ws.write_number(r, box_col+c, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas Internas Afectas solo Alícuota General', f_box)
        ws.write_number(r, box_col+1, totales['general_base'], f_num); ws.write_number(r, box_col+2, totales['general_iva'], f_num); ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas Internas Afectas en Alícuota General + Adicional', f_box)
        ws.write_number(r, box_col+1, totales['general_base']+totales['adicional_base'], f_num)
        ws.write_number(r, box_col+2, totales['general_iva']+totales['adicional_iva'], f_num)
        ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 1
        ws.write(r, box_col, 'Total Ventas Internas Afectas en Alícuota Reducida', f_box)
        ws.write_number(r, box_col+1, totales['reducida_base'], f_num); ws.write_number(r, box_col+2, totales['reducida_iva'], f_num); ws.write_number(r, box_col+3, 0.0, f_num); ws.write_number(r, box_col+4, 0.0, f_num)

        r += 2
        ws.write(r, box_col, 'TOTAL', f_box_bold)
        import xlsxwriter as xw2
        ws.write_formula(r, box_col+1, f'=SUM({xw2.utility.xl_col_to_name(box_col+1)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+1)}{box_row+6})', f_box_bold)
        ws.write_formula(r, box_col+2, f'=SUM({xw2.utility.xl_col_to_name(box_col+2)}{box_row+2}:{xw2.utility.xl_col_to_name(box_col+2)}{box_row+6})', f_box_bold)
        ws.write_number(r, box_col+3, 0.0, f_box_bold)
        ws.write_number(r, box_col+4, totales['iva_retenido'], f_box_bold)

        wb.close()
        output.seek(0)
        data = output.read()

        attachment = self.env['ir.attachment'].create({
            'name': 'libro_ventas_seniat.xlsx',
            'type': 'binary',
            'datas': base64.b64encode(data),
            'res_model': 'libro.ventas.wizard',
            'res_id': self.id,
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })
        return {
            'type': 'ir.actions.act_url',
            'url': f'/web/content/{attachment.id}?download=true',
            'target': 'new',
        }