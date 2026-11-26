# Excel Export for Printed Reports (Odoo)

An Odoo 20.0 module that adds an Excel (`.xlsx`) version next to every report of
the Print menu: invoices, quotations, orders, delivery slips and any other printed
report, in list and form views.

![Print menu with Excel versions](print_report_excel/static/description/screenshot_print_menu.png)

## How it works

- Each report of the Print menu gets a "<report> (Excel)" item right after it.
- The report is rendered exactly as for its PDF, with the same access rights, then
  its text and tables are written to a workbook: one sheet per printed record.
- Amounts, prices, quantities and percentages become numbers, with their currency
  symbol or unit kept as the cell format. Numbers are read with the separators of
  the document's language.
- Logos, images and page layout are left out. Plain-text reports have no Excel
  version.

## Installation

1. Put the `print_report_excel` folder in a directory on your Odoo addons path.
2. Update the apps list, then install **Excel Export for Printed Reports**.

It depends only on `web`, and uses XlsxWriter, which Odoo already requires.

## Tests

```sh
# Python tests
odoo-bin -d <db> -i print_report_excel --test-tags /print_report_excel
# JavaScript (Hoot) tests, needs Chrome and the websocket-client package
odoo-bin -d <db> --test-tags /print_report_excel:WebSuite.test_unit_desktop
```

## License

LGPL-3. See [LICENSE](LICENSE).
