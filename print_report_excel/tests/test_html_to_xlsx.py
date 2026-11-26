import io

import openpyxl

from odoo.tests import TransactionCase, tagged

from odoo.addons.print_report_excel.models.ir_actions_report import parse_amount


@tagged('post_install', '-at_install')
class TestHtmlToXlsx(TransactionCase):

    def _workbook(self, html):
        xlsx = self.env['ir.actions.report']._html_to_xlsx(html.encode())
        return openpyxl.load_workbook(io.BytesIO(xlsx))

    @staticmethod
    def _rows(sheet):
        return [[cell for cell in row if cell is not None] for row in sheet.iter_rows(values_only=True)]

    def test_parse_amount(self):
        self.assertEqual(parse_amount("$ 1,234.50"), (1234.5, '"$ "#,##0.00'))
        self.assertEqual(parse_amount("1.234,50 €", ',', '.'), (1234.5, '#,##0.00" €"'))
        self.assertEqual(parse_amount("15.00%"), (15.0, '#,##0.00"%"'))
        self.assertEqual(parse_amount("(42.00)"), (-42.0, '#,##0.00'))
        self.assertEqual(parse_amount("3"), (3.0, '#,##0'))
        self.assertEqual(parse_amount("1 234 567,8", ',', ' '), (1234567.8, '#,##0.0'))
        for text in ("11/26/2025", "INV/2025/00001", "+1 555-0100", "00123", "Units", "12,34.5", ""):
            self.assertIsNone(parse_amount(text), text)
        self.assertIsNone(parse_amount("1.5", ',', '.'), "a dot is not a thousands separator here")
        self.assertEqual(parse_amount("Rs. 1,500.00"), (1500.0, '"Rs. "#,##0.00'))
        self.assertEqual(parse_amount("NPR 2,000"), (2000.0, '"NPR "#,##0'))
        self.assertEqual(parse_amount("20.00\nHours"), (20.0, '#,##0.00" Hours"'))
        self.assertIsNone(parse_amount("Tax 15%"), "a label, not an amount")
        self.assertIsNone(parse_amount("No. 5"))

    def test_hidden_and_responsive_elements(self):
        workbook = self._workbook("""
            <div class="article">
              <p class="d-none">hidden</p>
              <p class="d-none d-md-block">shown when printed</p>
              <p class="d-md-none">mobile only</p>
              <p class="d-none d-print-block">print only</p>
              <p class="d-print-none">screen only</p>
              <h3 class="opacity-0 mb-0 h-0">PDF outline title</h3>
              <span class="visually-hidden">for screen readers</span>
              <table>
                <thead><tr><th aria-label="Description"></th><th>Amount</th></tr></thead>
                <tbody><tr><td>Desk</td><td>$ 5.00</td></tr></tbody>
              </table>
            </div>
        """)
        self.assertEqual(self._rows(workbook.active), [
            ["shown when printed"], ["print only"], [], ["Description", "Amount"], ["Desk", 5],
        ])

    def test_documents_blocks_and_tables(self):
        partner = self.env['res.partner'].create({'name': "Kathmandu Traders"})
        workbook = self._workbook(f"""
            <html><body>
              <div class="header">Company header, not part of a document</div>
              <div class="article" data-oe-model="res.partner" data-oe-id="{partner.id}" data-oe-lang="en_US">
                <h2>Invoice INV/2025/00001</h2>
                <div name="address">Kathmandu Traders<br/>New Road<br/>Kathmandu</div>
                <div class="d-none">Hidden note</div>
                <table class="table">
                  <thead><tr><th>Description</th><th>Quantity</th><th>Amount</th></tr></thead>
                  <tbody>
                    <tr><td>Desk</td><td>2</td><td>$ 1,234.50</td></tr>
                    <tr><td>Delivered on 11/26/2025</td><td>1</td><td>$ 10.00</td></tr>
                    <tr class="o_total"><td colspan="2">Total</td><td>$ 1,244.50</td></tr>
                  </tbody>
                </table>
              </div>
              <div class="article" data-oe-model="res.partner" data-oe-id="{partner.id}" data-oe-lang="en_US">
                <p>Second copy</p>
              </div>
            </body></html>
        """)
        self.assertEqual(workbook.sheetnames, ["Kathmandu Traders", "Kathmandu Traders (2)"])
        sheet = workbook["Kathmandu Traders"]
        self.assertEqual(self._rows(sheet), [
            ["Invoice INV/2025/00001"],
            ["Kathmandu Traders\nNew Road\nKathmandu"],
            [],
            ["Description", "Quantity", "Amount"],
            ["Desk", 2, 1234.5],
            ["Delivered on 11/26/2025", 1, 10],
            ["Total", 1244.5],
        ])
        self.assertEqual(sheet["C5"].number_format, '"$ "#,##0.00')
        self.assertTrue(sheet["A7"].font.bold, "total rows are bold")
        self.assertIn("A7:B7", [str(cell_range) for cell_range in sheet.merged_cells.ranges])
        self.assertEqual(self._rows(workbook["Kathmandu Traders (2)"]), [["Second copy"]])

    def test_document_language_separators(self):
        self.env['res.lang']._activate_lang('fr_FR')
        workbook = self._workbook("""
            <div class="article" data-oe-lang="fr_FR">
              <table><tr><td>Total</td><td>1 234,50 €</td></tr></table>
            </div>
        """)
        self.assertEqual(self._rows(workbook["Document 1"]), [["Total", 1234.5]])

    def test_html_without_documents(self):
        workbook = self._workbook("<html><body><main><p>Plain report</p></main></body></html>")
        self.assertEqual(self._rows(workbook["Document 1"]), [["Plain report"]])
