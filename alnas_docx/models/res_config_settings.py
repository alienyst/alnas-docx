from odoo import api, fields, models


class ResConfigSettings(models.TransientModel):
    _inherit = "res.config.settings"

    docx_libreoffice_path = fields.Char(
        string="LibreOffice Path",
        config_parameter="libreoffice.path",
        default="/usr/bin/libreoffice",
    )
    docx_custom_fonts_enabled = fields.Boolean(
        string="Enable Custom Fonts",
        config_parameter="alnas_docx.custom_fonts_enabled",
    )
