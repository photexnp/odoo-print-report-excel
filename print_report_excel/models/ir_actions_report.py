import io
import re

import xlsxwriter
from lxml import html as lxml_html

from odoo import models

XLSX_MIMETYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

BLOCK_TAGS = {
    'address', 'article', 'blockquote', 'div', 'footer', 'form', 'h1', 'h2', 'h3', 'h4',
    'h5', 'h6', 'header', 'hr', 'li', 'main', 'ol', 'p', 'pre', 'section', 'table', 'ul',
}
HEADING_TAGS = {'h1', 'h2', 'h3', 'h4', 'h5', 'h6'}
SKIPPED_TAGS = {'button', 'head', 'img', 'noscript', 'script', 'style', 'svg', 'template'}
# Not shown on the printed page; opacity-0 is used for the PDF outline headings
HIDDEN_CLASSES = {'d-none', 'invisible', 'o_hidden', 'opacity-0', 'sr-only', 'visually-hidden'}
TOTAL_ROW_CLASSES = {'o_total', 'o_subtotal', 'o_line_section', 'fw-bold'}
INVALID_SHEET_CHARS = re.compile(r'[\[\]:*?/\\]')
# An amount with an optional currency or unit around it: "$ 1,234.50", "1.234,50 €",
# "15.00%", "(42)", "20.00 Hours"
AMOUNT = re.compile(
    r'^(?P<prefix>[^\d\s()+-]{0,4}?)\s*(?P<number>[-+]?\(?\d[\d\s.,\'\u00a0\u202f]*\)?)\s*(?P<suffix>[^\d()]{0,15})$',
)
# Currency symbols and codes, or "Rs."; a word like "Tax" or "No." makes the text a label
CURRENCY = re.compile(r'^(?:[^\w\s]{1,4}|[A-Z]{3}|Rs\.?|\u0930\u0942\.?)$')
# A unit after a quantity: "Units", "kg", "Hours"
UNIT = re.compile(r'^[^\W\d_][^\d]*$')
# Bootstrap display classes, up to the "lg" breakpoint that printed reports are laid out at
DISPLAY_CLASS = re.compile(r'^d-(?:(sm|md|lg)-)?([a-z-]+)$')
BREAKPOINTS = (None, 'sm', 'md', 'lg')


def _classes(element):
    return set((element.get('class') or '').split())


def _is_hidden(element):
    style = (element.get('style') or '').replace(' ', '').lower()
    if 'display:none' in style:
        return True
    classes = _classes(element)
    if classes & HIDDEN_CLASSES - {'d-none'} or 'd-print-none' in classes:
        return True
    if any(css_class.startswith('d-print-') for css_class in classes):
        return False
    # "d-none d-md-table-cell" is shown when printed: the widest display class wins
    display = None
    for css_class in classes:
        match = DISPLAY_CLASS.match(css_class)
        if match and match[1] in BREAKPOINTS and match[2] != 'print':
            rank = BREAKPOINTS.index(match[1])
            if display is None or rank >= display[0]:
                display = (rank, match[2])
    return display is not None and display[1] == 'none'


def _has_block_descendant(element):
    return any(
        isinstance(child.tag, str) and child.tag in BLOCK_TAGS and not _is_hidden(child)
        for child in element.iterdescendants()
    )


def _inline_text(element):
    """Visible text of `element`, with <br/> and blocks as line breaks."""
    parts = []

    def collect(node):
        if not isinstance(node.tag, str) or node.tag in SKIPPED_TAGS or _is_hidden(node):
            return
        if node.tag == 'br' or node.tag in BLOCK_TAGS:
            parts.append('\n')
        if node.text:
            parts.append(node.text)
        for child in node:
            collect(child)
            if child.tail:
                parts.append(child.tail)
        if node.tag in BLOCK_TAGS:
            parts.append('\n')

    collect(element)
    return _normalize(''.join(parts))


def _normalize(text):
    lines = (' '.join(line.split()) for line in text.replace(' ', ' ').split('\n'))
    return '\n'.join(line for line in lines if line)


def parse_amount(text, decimal_point='.', thousands_sep=','):
    """Returns ``(number, excel_format)`` when `text` is an amount, else None.

    Odoo writes amounts with the separators of the document's language, and with
    the currency symbol before or after. Only plain amounts are converted: dates,
    references, phone numbers and zero-padded codes stay text.
    """
    match = AMOUNT.match(' '.join(text.split()))
    if not match:
        return None
    number = match['number'].strip()
    prefix, suffix = match['prefix'], match['suffix'].strip()
    if prefix and not CURRENCY.match(prefix):
        return None
    if suffix and suffix != '%' and not CURRENCY.match(suffix) and not UNIT.match(suffix):
        return None
    negative = number.startswith('-') or (number.startswith('(') and number.endswith(')'))
    body = number.strip('()+-')
    integer_part, _, decimals = body.partition(decimal_point)
    if decimals and not decimals.isdigit():
        return None
    separators = {thousands_sep, ' ', ' ', ' ', "'"} - {'', decimal_point}
    groups = re.split('|'.join(map(re.escape, separators)), integer_part) if separators else [integer_part]
    if not all(group.isdigit() for group in groups):
        return None
    # Thousands separators only between groups of three digits: "1.5" is not 15 in French
    if len(groups) > 1 and (len(groups[0]) > 3 or any(len(group) != 3 for group in groups[1:])):
        return None
    integer = ''.join(groups)
    if len(integer) > 1 and integer.startswith('0') and not decimals:
        return None
    if len(integer) > 15:
        return None
    value = float(f"{integer}.{decimals}" if decimals else integer) * (-1 if negative else 1)
    number_format = '#,##0' + ('.' + '0' * len(decimals) if decimals else '')
    if prefix:
        number_format = f'"{prefix} "{number_format}'
    if suffix:
        number_format = f'{number_format}" {suffix}"' if suffix != '%' else f'{number_format}"%"'
    return value, number_format


class SheetWriter:
    """Writes the blocks and tables of one printed document into a worksheet."""

    def __init__(self, workbook, worksheet, formats, decimal_point, thousands_sep):
        self.workbook = workbook
        self.sheet = worksheet
        self.formats = formats
        self.decimal_point = decimal_point
        self.thousands_sep = thousands_sep
        self.row = 0
        self.widths = {}
        self.number_formats = {}

    def write_document(self, element):
        self._walk(element)
        for column, width in self.widths.items():
            self.sheet.set_column(column, column, min(max(width + 2, 8), 60))

    def _walk(self, element):
        if not isinstance(element.tag, str) or element.tag in SKIPPED_TAGS or _is_hidden(element):
            return
        if element.tag == 'table':
            self._write_table(element)
            return
        if not _has_block_descendant(element):
            self._write_text(_inline_text(element), bold=element.tag in HEADING_TAGS)
            return
        pending = [element.text or '']
        for child in element:
            if isinstance(child.tag, str) and child.tag in BLOCK_TAGS and not _is_hidden(child):
                self._write_text(_normalize(''.join(pending)))
                pending = []
                self._walk(child)
            elif isinstance(child.tag, str) and child.tag not in SKIPPED_TAGS and not _is_hidden(child):
                pending.append('\n' if child.tag == 'br' else _inline_text(child) + ' ')
            pending.append(child.tail or '')
        self._write_text(_normalize(''.join(pending)))

    def _write_text(self, text, bold=False):
        if not text:
            return
        if bold and self.row:
            self.row += 1
        self.sheet.write_string(self.row, 0, text, self.formats['bold' if bold else 'text'])
        self.row += 1

    def _write_table(self, table):
        rows = table.xpath('./tr|./thead/tr|./tbody/tr|./tfoot/tr')
        if not rows:
            return
        if self.row:
            self.row += 1
        for tr in rows:
            if _is_hidden(tr):
                continue
            in_header = tr.getparent().tag == 'thead'
            bold_row = in_header or bool(_classes(tr) & TOTAL_ROW_CLASSES)
            column = 0
            wrote = False
            for cell in tr:
                if not isinstance(cell.tag, str) or cell.tag not in ('td', 'th') or _is_hidden(cell):
                    continue
                span = max(int(cell.get('colspan') or 1), 1) if (cell.get('colspan') or '1').isdigit() else 1
                text = _inline_text(cell)
                if not text and (in_header or cell.tag == 'th'):
                    # Some reports leave header cells empty and only label them for screen readers
                    text = _normalize(cell.get('aria-label') or cell.get('title') or '')
                bold = bold_row or cell.tag == 'th' or bool(cell.xpath('./strong|./b'))
                self._write_cell(column, span, text, bold, header=in_header)
                wrote = wrote or bool(text)
                column += span
            if wrote:
                self.row += 1
        self.row += 1

    def _write_cell(self, column, span, text, bold, header):
        amount = None if header or not text else parse_amount(text, self.decimal_point, self.thousands_sep)
        if amount:
            value, number_format = amount
            cell_format = self._number_format(number_format, bold)
        else:
            value = text
            cell_format = self.formats[('header' if header else 'bold' if bold else 'text') + ('_wrap' if '\n' in text else '')]
        if span > 1:
            self.sheet.merge_range(self.row, column, self.row, column + span - 1, value, cell_format)
        elif amount:
            self.sheet.write_number(self.row, column, value, cell_format)
        elif text:
            self.sheet.write_string(self.row, column, value, cell_format)
        if span == 1:
            longest = max((len(line) for line in text.split('\n')), default=0)
            self.widths[column] = max(self.widths.get(column, 0), longest)

    def _number_format(self, number_format, bold):
        key = (number_format, bold)
        if key not in self.number_formats:
            self.number_formats[key] = self.workbook.add_format(
                {'num_format': number_format, 'bold': bold, 'valign': 'top'},
            )
        return self.number_formats[key]


class IrActionsReport(models.Model):
    _inherit = 'ir.actions.report'

    def _render_xlsx(self, report_ref, res_ids=None, data=None):
        """Renders the report as an Excel workbook, one sheet per printed document.

        The report is rendered to HTML exactly as for its PDF, with the same access
        rights, then its text blocks and tables are written to the sheets.
        """
        # Same markup as the PDF: templates hide or show columns depending on report_type
        data = {**(data or {}), 'report_type': 'pdf'}
        html = self._render_qweb_html(report_ref, res_ids, data=data)[0]
        return self._html_to_xlsx(html), 'xlsx'

    def _html_to_xlsx(self, html):
        if isinstance(html, bytes):
            html = html.decode()
        root = lxml_html.fromstring(html)
        documents = root.xpath('//div[contains(concat(" ", normalize-space(@class), " "), " article ")]')
        if not documents:
            documents = root.xpath('//main') or root.xpath('//body') or [root]

        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True, 'strings_to_numbers': False})
        formats = {
            'text': workbook.add_format({'valign': 'top'}),
            'text_wrap': workbook.add_format({'valign': 'top', 'text_wrap': True}),
            'bold': workbook.add_format({'bold': True, 'valign': 'top'}),
            'bold_wrap': workbook.add_format({'bold': True, 'valign': 'top', 'text_wrap': True}),
            'header': workbook.add_format({'bold': True, 'bottom': 1, 'valign': 'top'}),
            'header_wrap': workbook.add_format({'bold': True, 'bottom': 1, 'valign': 'top', 'text_wrap': True}),
        }
        used_names = set()
        for index, document in enumerate(documents, start=1):
            decimal_point, thousands_sep = self._get_document_separators(document)
            sheet = workbook.add_worksheet(self._get_sheet_name(document, index, used_names))
            SheetWriter(workbook, sheet, formats, decimal_point, thousands_sep).write_document(document)
        workbook.close()
        return output.getvalue()

    def _get_document_separators(self, document):
        lang_code = document.get('data-oe-lang') or self.env.lang or 'en_US'
        lang = self.env['res.lang']._get_data(code=lang_code)
        if not lang:
            return '.', ','
        return lang.decimal_point or '.', lang.thousands_sep or ''

    def _get_sheet_name(self, document, index, used_names):
        name = ''
        model, res_id = document.get('data-oe-model'), document.get('data-oe-id')
        if model in self.env and res_id and res_id.isdigit():
            record = self.env[model].browse(int(res_id)).exists()
            if record and record.has_access('read'):
                name = record.display_name or ''
        name = INVALID_SHEET_CHARS.sub('-', name).strip("' ")[:31] or f"Document {index}"
        unique, suffix = name, 2
        while unique.lower() in used_names:
            tag = f" ({suffix})"
            unique = name[:31 - len(tag)] + tag
            suffix += 1
        used_names.add(unique.lower())
        return unique
