import io
import json

import openpyxl

from odoo.tests import HttpCase, new_test_user, tagged


@tagged('post_install', '-at_install')
class TestReportDownload(HttpCase):

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.module = cls.env.ref('base.module_base')
        cls.url = f'/report/xlsx/base.report_irmodulereference/{cls.module.id}'
        # A report on a model only administrators can read
        cls.env['ir.ui.view'].create({
            'name': 'print_report_excel.test_report_parameter',
            'key': 'print_report_excel.test_report_parameter',
            'type': 'qweb',
            'arch': """<t t-name="print_report_excel.test_report_parameter">
                <t t-call="web.html_container"><t t-foreach="docs" t-as="o">
                    <div class="article"><p t-field="o.key"/></div>
                </t></t>
            </t>""",
        })
        cls.env['ir.actions.report'].create({
            'name': 'Parameter Sheet',
            'model': 'ir.config_parameter',
            'report_type': 'qweb-pdf',
            'report_name': 'print_report_excel.test_report_parameter',
        })
        cls.parameter = cls.env['ir.config_parameter'].create({'key': 'xlsx.secret', 'value': 'hidden'})

    def _download(self, url=None):
        return self.url_open('/report/download', data={
            'data': json.dumps([url or self.url, 'xlsx']),
            'context': json.dumps({'lang': 'en_US'}),
            'csrf_token': self.csrf_token(),
        })

    def test_download_printed_report_as_xlsx(self):
        self.authenticate('admin', 'admin')
        response = self._download()
        response.raise_for_status()
        self.assertEqual(
            response.headers['Content-Type'],
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )
        self.assertIn('.xlsx', response.headers['Content-Disposition'])
        workbook = openpyxl.load_workbook(io.BytesIO(response.content))
        self.assertEqual(len(workbook.sheetnames), 1)
        texts = [cell for row in workbook.active.iter_rows(values_only=True) for cell in row if cell]
        self.assertTrue(any(self.module.shortdesc in str(text) for text in texts), texts[:10])

    def test_pdf_download_is_unchanged(self):
        self.authenticate('admin', 'admin')
        response = self.url_open('/report/html/base.report_irmodulereference/%s' % self.module.id)
        response.raise_for_status()
        self.assertIn('text/html', response.headers['Content-Type'])

    def test_user_without_access_gets_no_data(self):
        url = f'/report/xlsx/print_report_excel.test_report_parameter/{self.parameter.id}'
        self.authenticate('admin', 'admin')
        workbook = openpyxl.load_workbook(io.BytesIO(self._download(url).content))
        self.assertEqual(workbook.active['A1'].value, 'xlsx.secret')

        new_test_user(self.env, login='user_xlsx', password='user_xlsx_pw', groups='base.group_user')
        self.authenticate('user_xlsx', 'user_xlsx_pw')
        html = self.url_open(f'/report/html/print_report_excel.test_report_parameter/{self.parameter.id}')
        self.assertNotIn('xlsx.secret', html.text, "the HTML/PDF report refuses this user too")
        response = self._download(url)
        # Like the PDF download, the error comes back as a JSON payload the web client shows
        self.assertNotIn('spreadsheetml', response.headers.get('Content-Type', ''))
        self.assertIn('Odoo Server Error', response.text)
        self.assertIn('AccessError', response.text)
        self.assertNotIn('xlsx.secret', response.text)
