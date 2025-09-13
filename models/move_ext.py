from odoo import models, fields

class AccountMove(models.Model):
    _inherit = 'account.move'

    # Campo opcional para Número de Control si no lo tienes
    """ lvs_numero_control = fields.Char(string='Nro. Control (Libro Ventas)',
                                     help='Número de control para el Libro de Ventas SENIAT. Si ya posees un campo propio, ajusta el wizard para usarlo.') """
    # Campo opcional para Serie si la empresa la usa
    lvs_serie = fields.Char(string='Serie (Libro Ventas)')
