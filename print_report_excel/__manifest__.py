{
    'name': "Excel Export for Printed Reports",
    'version': '20.0.1.0.0',
    'category': 'Productivity',
    'summary': "Download every printed (PDF) report as an Excel .xlsx workbook too",
    'description': """
Adds an Excel version next to each PDF report of the Print menu, in list and form views:
invoices, quotations, orders, delivery slips and any other printed report. The report is
rendered as for its PDF, with the same access rights, and its text and tables are written
to an .xlsx workbook, one sheet per printed record, with amounts as numbers.
""",
    'author': "Subash Niraula",
    'website': "https://github.com/photexnp/odoo-print-report-excel",
    'depends': ['web'],
    'assets': {
        'web.assets_backend': [
            'print_report_excel/static/src/**/*',
        ],
        'web.assets_unit_tests': [
            'print_report_excel/static/tests/**/*',
        ],
    },
    'images': ['static/description/banner.png'],
    'license': 'LGPL-3',
}
