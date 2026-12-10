import json
import logging
from urllib.parse import parse_qsl

import werkzeug.exceptions

from odoo.http import (
    request,
    route,
)
from odoo.http.dispatcher import serialize_exception as _serialize_exception
from odoo.http.stream import content_disposition

from odoo.tools.misc import html_escape
from odoo.tools.safe_eval import safe_eval, time

from odoo.addons.web.controllers.report import ReportController

_logger = logging.getLogger(__name__)


class DocxReportController(ReportController):
    @route(
        "/docx-preview/<int:config_id>/<int:record_id>",
        type="http",
        auth="user",
        methods=["GET"],
    )
    def docx_preview(self, config_id, record_id):
        config = request.env["docx.report.config"].browse(config_id).exists()
        if not config:
            return request.not_found()
        config.check_access("read")
        try:
            content = config._render_preview_docx(record_id)
            return request.make_response(
                content,
                headers=[
                    (
                        "Content-Type",
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    ),
                    ("Content-Disposition", "inline; filename=preview.docx"),
                    ("Cache-Control", "no-store"),
                ],
            )
        except Exception as e:
            return request.make_response(
                str(e),
                status=400,
                headers=[("Content-Type", "text/plain")],
            )

    @route()
    def report_routes(self, reportname, docids=None, converter=None, **data):
        if converter == "docx":
            report = request.env["ir.actions.report"]._get_report_from_name(reportname)
            context = dict(request.env.context)

            if docids:
                docids = [int(i) for i in docids.split(",") if i.isdigit()]
            if data.get("options"):
                data.update(json.loads(data.pop("options")))
            if data.get("context"):
                data["context"] = json.loads(data["context"])
                context.update(data["context"])

            docx_files, format_file = report.with_context(**context)._render_docx(reportname, docids, data=data)

            if format_file == 'docx':
                httpheaders = [
                    ('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'),
                ]
            elif format_file == 'zip':
                httpheaders = [
                    ('Content-Type', 'application/zip'),
                ]
            else:
                httpheaders = [
                    ('Content-Type', 'application/pdf'),
                ]
            return request.make_response(docx_files, headers=httpheaders)

        return super().report_routes(reportname, docids, converter, **data)

    @route()
    def report_download(self, data, context=None, token=None, readonly=True):
        requestcontent = json.loads(data)
        url, report_type = requestcontent[0], requestcontent[1]
        reportname = '???'
        try:
            if report_type == "docx":
                reportname = url.split("/report/docx/")[1].split("?")[0]
                docids = None
                if "/" in reportname:
                    reportname, docids = reportname.split("/")
                if docids:
                    # Generic report:
                    response = self.report_routes(
                        reportname, docids=docids, converter="docx", context=context
                    )
                else:
                    # Particular report:
                    query_string = url.split("?")[1] if "?" in url else ""
                    data = dict(parse_qsl(query_string))  # decoding the args represented in query string
                    if "context" in data:
                        context, data_context = json.loads(context or "{}"), json.loads(
                            data.pop("context")
                        )
                        context = json.dumps({**context, **data_context})
                    response = self.report_routes(
                        reportname, docids=docids, converter="docx", context=context, **data
                    )

                report = request.env["ir.actions.report"]._get_report_from_name(
                    reportname
                )

                filename = self._get_filename_by_report_type(report, report.name)

                if docids:
                    ids = [int(x) for x in docids.split(",") if x.isdigit()]
                    obj = request.env[report.model].browse(ids)
                    if report.print_report_name and not len(obj) > 1:
                        report_name = safe_eval(
                            report.print_report_name, {"object": obj, "time": time}
                        )
                        filename = self._get_filename_by_report_type(report, report_name)
                if not response.headers.get("Content-Disposition"):
                    response.headers.add(
                        "Content-Disposition", content_disposition(filename)
                    )
                return response
            else:
                return super().report_download(data, context=context, token=token, readonly=readonly)
        except Exception as e:
            _logger.warning("Error while generating report %s", reportname, exc_info=True)
            se = _serialize_exception(e)
            error = {"code": 0, "message": "Odoo Server Error", "data": se}
            res = request.make_response(html_escape(json.dumps(error)))
            raise werkzeug.exceptions.InternalServerError(response=res) from e

    def _get_filename_by_report_type(self, report, name):
        if report.docx_merge_mode == 'composer':
            filename = "%s.%s" % (name, "docx")
        elif report.docx_merge_mode == 'zip':
            filename = "%s.%s" % (name, "zip")
        else:
            filename = "%s.%s" % (name, "pdf")

        return filename
