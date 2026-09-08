from odoo import _, api, fields, models
from odoo.exceptions import UserError


class DocxReportConfig(models.Model):
    _name = "docx.report.config"
    _description = "DOCX Report Configuration"

    _inherit = ["mail.thread", "mail.activity.mixin"]
    
    _report_code_name_unique = models.Constraint(
        "UNIQUE(report_name)",
        'Report code name must be unique!.',
    )

    name = fields.Char(
        string="Report Name",
        required=True,
        readonly=True,
        help="Name of the report",
    )
    report_name = fields.Char(
        string="Report Code",
        required=True,
        help="Report Unique Code use for Technical Purpose",
        copy=False
    )
    
    model_id = fields.Many2one(
        "ir.model",
        string="Model",
        required=True,
        ondelete="cascade",
        readonly=True,
        help="Model to which this report will be attached",
    )
    model_name = fields.Char(
        related="model_id.model",
        string="Model Name",
        readonly=True,
    )
    field_id = fields.Many2one(
        "ir.model.fields",
        string="Field Name",
        required=True,
        ondelete="cascade",
        domain="[('model_id', '=', model_id),('ttype', '=', 'char')]",
        readonly=True,
        help="Field to be used as the report name",
    )
    report_docx_template = fields.Binary(
        string="Report DOCX Template",
        required=True,
        readonly=True,
        help="DOCX template to be used for the report",
    )
    report_docx_template_filename = fields.Char(
        string="Report DOCX Template Name",
        required=True,
        readonly=True,
    )
    prefix = fields.Char(
        string="Prefix",
        readonly=True,
        help="Prefix to be used in the report name",
    )
    state = fields.Selection(
        [("draft", "Draft"), ("published", "Published")],
        string="State",
        default="draft",
        tracking=True,
        copy=False,
        readonly=True,
    )
    action_report_id = fields.Many2one(
        "ir.actions.report", string="Related Report Action", readonly=True, copy=False
    )
    docx_merge_mode = fields.Selection(
        [("composer", "Composer"), ("zip", "Zip"), ("pdf", "PDF")],
        string="DOCX Merge Mode",
        default="composer",
        required=True,
        readonly=True,
        help="Mode to be used for merging the DOCX template with the data, \n \
            if 'Composer' is selected, the report will be generated as a single DOCX file, \n \
            if 'Zip' is selected, the report will be generated as a ZIP file containing multiple DOCX files, \n \
            if 'PDF' is selected, the report will be converted to PDF file.",
    )

    print_report_name = fields.Char(
        string="Print Report Name",
        compute="_compute_print_report_name",
        store=True,
        readonly=False,
        precompute=True,
        help="Filename expression for the generated report. "
        "Auto-filled from model/field/prefix; can be overridden manually.",
    )
    autoescape = fields.Boolean(
        string="Autoescape",
        default=False,
        help="Enable autoescape for special character like <, > and &.",
    )
    preview_record_id = fields.Reference(
        string="Example Record (BETA)",
        selection="_selection_preview_model",
        store=False,
        help="Select a record to render an inline DOCX preview. Browser rendering may differ slightly from native Microsoft Word.",
    )
    custom_fonts_enabled = fields.Boolean(
        string="Custom Fonts Enabled",
        compute="_compute_custom_fonts_enabled",
    )

    def _compute_custom_fonts_enabled(self):
        enabled = self.env['ir.config_parameter'].sudo().get_param(
            'alnas_docx.custom_fonts_enabled', 'False'
        ) == 'True'
        for rec in self:
            rec.custom_fonts_enabled = enabled

    @api.model
    def _selection_preview_model(self):
        return [
            (model.model, model.name)
            for model in self.env["ir.model"].search([])
        ]

    domain = fields.Char(
        string="Filter Domain",
        help="If set, the report action will only appear on records that match this domain.",
    )

    def copy_data(self, default=None):
        """Keep unique labels and report code when duplicating."""
        default = dict(default or {})
        vals_list = super().copy_data(default=default)
        for record, vals in zip(self, vals_list):
            if "name" not in default:
                vals["name"] = _("%s (copy)", record.name)
            if "report_name" not in default:
                vals["report_name"] = _("%s (copy)", record.report_name)
        return vals_list

    @api.onchange("model_id")
    def _onchange_model_id(self):
        self.preview_record_id = False
        if not self.model_id:
            self.field_id = False
            return
        if self.field_id and self.field_id.model_id == self.model_id:
            return
        self.field_id = self._get_default_field_id(self.model_id)

    @api.depends("model_id", "field_id", "prefix")
    def _compute_print_report_name(self):
        for rec in self:
            if rec.prefix:
                rec.print_report_name = f"'{rec.prefix} %s' % object.{rec.field_id.name} if object.{rec.field_id.name} else ''"
            else:
                rec.print_report_name = f"'{rec.model_id.name} %s' % object.{rec.field_id.name} if object.{rec.field_id.name} else ''"

    @api.constrains("report_docx_template_filename")
    def _check_report_docx_template_filename(self):
        for rec in self:
            if not rec.report_docx_template_filename.endswith(".docx"):
                raise UserError("Please upload a DOCX template.")

    def _action_publish(self):
        for record in self:
            if record.state == "draft":
                val = record._prepare_action_val()
                if not record.action_report_id:
                    action_report = self.env["ir.actions.report"].sudo().create(val)
                else:
                    action_report = record.action_report_id
                    action_report.sudo().write(val)

                action_report.create_action()
                record.action_report_id = action_report
                record.state = "published"
            else:
                raise UserError("Report already published")

        return True

    def action_publish(self):
        self._action_publish()
        return self._refresh_page()

    def action_check_libreoffice(self):
        self.ensure_one()
        try:
            import subprocess
            libreoffice_path = self.env["ir.actions.report"]._get_libreoffice_path()
            result = subprocess.run([libreoffice_path, "--version"], capture_output=True, text=True, timeout=5)
            version_info = result.stdout.strip() or result.stderr.strip()
            raise UserError(f"LibreOffice Path: {libreoffice_path}\nStatus: OK\nVersion: {version_info}")
        except UserError:
            raise
        except Exception as e:
            raise UserError(f"LibreOffice not found or failed:\n\n{str(e)}")

    def action_check_fonts(self):
        self.ensure_one()
        import subprocess
        lines = []
        try:
            fc_result = subprocess.run(["fc-list"], capture_output=True, text=True, timeout=5)
            fonts_list = fc_result.stdout.lower()
            lines.append("=== System Fonts ===")
            for name in ["Arial", "Times New Roman", "Calibri", "Tahoma", "Courier New"]:
                found = name.lower() in fonts_list
                lines.append(f"{name}: {'Yes' if found else 'No (missing)'}")
        except Exception:
            lines.append("System font check failed (fc-list not available)")
        custom_fonts = self.env["docx.report.font"].sudo().search([])
        lines.append(f"\n=== Custom Fonts ({len(custom_fonts)}) ===")
        if custom_fonts:
            for font in custom_fonts:
                lines.append(f"  \u2022 {font.name} ({font.font_filename})")
        else:
            lines.append("  (none uploaded)")
        lines.append("\nTip: Upload .ttf/.otf via Custom Fonts menu for environments where system font installation is restricted (e.g. Odoo.sh).")
        raise UserError("\n".join(lines))

    def _action_unpublish(self):
        for record in self:
            if record.state == "published":
                record.action_report_id.unlink_action()
                record.state = "draft"
            else:
                raise UserError("Report already unpublished")
        return True

    def action_unpublish(self):
        self._action_unpublish()
        return self._refresh_page()

    def _prepare_action_val(self):
        return {
            "name": self.name,
            "model": self.model_id.model,
            "report_type": "docx",
            "report_docx_template": self.report_docx_template,
            "report_docx_template_name": self.report_docx_template_filename,
            "report_name": self.report_name,
            "docx_merge_mode": self.docx_merge_mode,
            "docx_autoescape": self.autoescape,
            "print_report_name": self.print_report_name,
            "domain": self.domain or False,
        }

    @api.ondelete(at_uninstall=False)
    def _unlink_docx_report(self):
        for rec in self:
            if rec.state == "published":
                rec.action_unpublish()
            if rec.action_report_id:
                rec.action_report_id.unlink()

    def _render_preview_docx(self, record_id):
        self.ensure_one()
        record = self.env[self.model_id.model].browse(record_id).exists()
        if not record:
            raise UserError(_("The example record no longer exists."))
        record.check_access("read")

        report = self.env["ir.actions.report"].new(self._prepare_action_val())
        content, _file_format = report._render_docx_records(
            [record.id], data={}, merge_mode="composer"
        )
        return content

    def _refresh_page(self):
        return {
            "type": "ir.actions.client",
            "tag": "reload",
        }

    def _get_default_field_id(self, model_id):
        """Prefer display_name, then model rec_name, then name."""
        Field = self.env["ir.model.fields"]
        if not model_id:
            return Field
        domain = [("model_id", "=", model_id.id), ("ttype", "=", "char")]
        field = Field.search(domain + [("name", "=", "display_name")], limit=1)
        if field:
            return field
        if model_id.model in self.env:
            rec_name = self.env[model_id.model]._rec_name
            if rec_name:
                field = Field.search(domain + [("name", "=", rec_name)], limit=1)
                if field:
                    return field
        return Field.search(domain + [("name", "=", "name")], limit=1)
