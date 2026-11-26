import json
import logging

import werkzeug.exceptions
from werkzeug.urls import url_parse

from odoo.http import request, route
from odoo.http.dispatcher import serialize_exception
from odoo.http.stream import content_disposition
from odoo.tools.misc import html_escape
from odoo.tools.safe_eval import safe_eval, time

from odoo.addons.print_report_excel.models.ir_actions_report import XLSX_MIMETYPE
from odoo.addons.web.controllers import report

_logger = logging.getLogger(__name__)


class ReportController(report.ReportController):

    @route()
    def report_routes(self, reportname, docids=None, converter=None, **data):
        if converter != 'xlsx':
            return super().report_routes(reportname, docids=docids, converter=converter, **data)
        report_model = request.env['ir.actions.report']
        context = dict(request.env.context)
        if docids:
            docids = [int(i) for i in docids.split(',') if i.isdigit()]
        if data.get('options'):
            data.update(json.loads(data.pop('options')))
        if data.get('context'):
            data['context'] = json.loads(data['context'])
            context.update(data['context'])
        xlsx = report_model.with_context(context)._render_xlsx(reportname, docids, data=data)[0]
        return request.make_response(xlsx, headers=[
            ('Content-Type', XLSX_MIMETYPE),
            ('Content-Length', len(xlsx)),
        ])

    @route()
    def report_download(self, data, context=None, token=None, readonly=True):
        url, type_ = json.loads(data)[:2]
        if type_ != 'xlsx':
            return super().report_download(data, context=context, token=token, readonly=readonly)
        reportname = '???'
        try:
            reportname = url.split('/report/xlsx/')[1].split('?')[0]
            docids = None
            if '/' in reportname:
                reportname, docids = reportname.split('/')
            if docids:
                response = self.report_routes(reportname, docids=docids, converter='xlsx', context=context)
            else:
                url_data = url_parse(url).decode_query(cls=dict)
                if 'context' in url_data:
                    context = json.dumps({**json.loads(context or '{}'), **json.loads(url_data.pop('context'))})
                response = self.report_routes(reportname, converter='xlsx', context=context, **url_data)

            report_action = request.env['ir.actions.report']._get_report_from_name(reportname)
            filename = f"{report_action.name}.xlsx"
            if docids:
                records = request.env[report_action.model].browse(
                    [int(x) for x in docids.split(',') if x.isdigit()],
                )
                if report_action.print_report_name and len(records) == 1:
                    filename = f"{safe_eval(report_action.print_report_name, {'object': records, 'time': time})}.xlsx"
            response.headers.add('Content-Disposition', content_disposition(filename))
            return response
        except Exception as e:
            _logger.warning("Error while generating the Excel version of report %s", reportname, exc_info=True)
            error = {'code': 0, 'message': "Odoo Server Error", 'data': serialize_exception(e)}
            raise werkzeug.exceptions.InternalServerError(
                response=request.make_response(html_escape(json.dumps(error))),
            ) from e
