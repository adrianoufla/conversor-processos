# -*- coding: utf-8 -*-
"""Baixa antecipadamente os modelos do Docling, para a primeira conversão não demorar.
Conversor de Processos para Markdown — criado por Adriano Higino Freire (uso livre e gratuito)."""

from docling.datamodel.base_models import InputFormat
from docling.datamodel.pipeline_options import PdfPipelineOptions
from docling.document_converter import DocumentConverter, PdfFormatOption

opcoes = PdfPipelineOptions()
opcoes.do_ocr = False            # o OCR usa o Tesseract, que já foi instalado
opcoes.do_table_structure = True
DocumentConverter(
    format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=opcoes)}
).initialize_pipeline(InputFormat.PDF)
print("Modelos prontos.")
