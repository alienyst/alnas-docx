from odoo import fields, models

class DocxReportFont(models.Model):
    _name = "docx.report.font"
    _description = "DOCX Report Custom Font"

    name = fields.Char(string="Font Name", required=True)
    font_file = fields.Binary(string="Font File", required=True)
    font_filename = fields.Char(string="Filename", required=True)
