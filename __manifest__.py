{
    'name': 'Libro de Ventas y Compra SENIAT - Odoo 18',
    'version': '1.0',
    'summary': 'Libro de Ventas fiscal (Venezuela) con wizard y exportación XLSX estilo SENIAT',
    'description': 'Genera el Libro de Ventas de acuerdo al formato SENIAT con desglose de exentas, alícuota general, reducida y adicional. Incluye totales y cuadro resumen.',
    'category': 'Accounting/Reports',
    'author': 'HELP-DES',
    'depends': ['account'],
    'data': [
        'security/ir.model.access.csv',
        'views/wizard_views.xml',
        'views/wizard_views_compra.xml',
    ],
    'installable': True,
    'application': False,
}
