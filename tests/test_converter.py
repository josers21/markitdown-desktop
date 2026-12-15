"""Pruebas unitarias y de integración para el servicio de conversión MarkItDown."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook
from pptx import Presentation

from app.converter import DocumentConverterService, resolve_output_path

TEST_FILES_DIR = (
    Path(__file__).resolve().parent.parent
    / "markitdown-main"
    / "packages"
    / "markitdown"
    / "tests"
    / "test_files"
)


class TestResolveOutputPath(unittest.TestCase):
    def test_returns_same_stem_when_not_existing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "informe.pdf"
            source.write_text("dummy", encoding="utf-8")

            resolved = resolve_output_path(source)
            self.assertEqual(resolved, Path(tmp) / "informe.md")

    def test_adds_numeric_suffix_without_overwriting(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            source = base / "informe.pdf"
            source.write_text("dummy", encoding="utf-8")
            (base / "informe.md").write_text("existing 0", encoding="utf-8")
            (base / "informe_1.md").write_text("existing 1", encoding="utf-8")

            resolved = resolve_output_path(source)
            self.assertEqual(resolved, base / "informe_2.md")


class TestDocumentConverterService(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.service = DocumentConverterService()

    def test_convert_txt_html_and_csv(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            txt_file = base / "notas.txt"
            txt_file.write_text("Hola MarkItDown", encoding="utf-8")

            html_file = base / "pagina.html"
            html_file.write_text(
                "<html><body><h1>Titulo</h1><p>Contenido HTML</p></body></html>",
                encoding="utf-8",
            )

            csv_file = base / "datos.csv"
            csv_file.write_text("nombre,valor\nuno,1\ndos,2\n", encoding="utf-8")

            res_txt = self.service.convert_file(txt_file)
            self.assertTrue(res_txt.success, res_txt.message)
            self.assertEqual(res_txt.output_path, base / "notas.md")
            self.assertIn("Hola MarkItDown", res_txt.output_path.read_text(encoding="utf-8"))

            res_html = self.service.convert_file(html_file)
            self.assertTrue(res_html.success, res_html.message)
            self.assertIn("Titulo", res_html.output_path.read_text(encoding="utf-8"))

            res_csv = self.service.convert_file(csv_file)
            self.assertTrue(res_csv.success, res_csv.message)
            self.assertIn("nombre", res_csv.output_path.read_text(encoding="utf-8"))

    def test_convert_xlsx_and_pptx(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)

            xlsx_file = base / "tabla.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Resumen"
            ws.append(["Producto", "Cantidad"])
            ws.append(["Cuaderno", 5])
            wb.save(xlsx_file)

            pptx_file = base / "presentacion.pptx"
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[0])
            slide.shapes.title.text = "Presentacion de Prueba"
            prs.save(pptx_file)

            res_xlsx = self.service.convert_file(xlsx_file)
            self.assertTrue(res_xlsx.success, res_xlsx.message)
            xlsx_md = res_xlsx.output_path.read_text(encoding="utf-8")
            self.assertIn("Cuaderno", xlsx_md)

            res_pptx = self.service.convert_file(pptx_file)
            self.assertTrue(res_pptx.success, res_pptx.message)
            pptx_md = res_pptx.output_path.read_text(encoding="utf-8")
            self.assertIn("Presentacion de Prueba", pptx_md)

    def test_convert_repo_pdf_and_docx_if_present(self) -> None:
        pdf_sample = next(TEST_FILES_DIR.glob("*.pdf"), None) if TEST_FILES_DIR.exists() else None
        docx_sample = next(TEST_FILES_DIR.glob("*.docx"), None) if TEST_FILES_DIR.exists() else None

        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            if pdf_sample is not None:
                local_pdf = base / pdf_sample.name
                local_pdf.write_bytes(pdf_sample.read_bytes())
                res_pdf = self.service.convert_file(local_pdf)
                self.assertTrue(res_pdf.success, res_pdf.message)
                self.assertTrue(res_pdf.output_path.exists())
                self.assertTrue(len(res_pdf.output_path.read_text(encoding="utf-8").strip()) > 0)

            if docx_sample is not None:
                local_docx = base / docx_sample.name
                local_docx.write_bytes(docx_sample.read_bytes())
                res_docx = self.service.convert_file(local_docx)
                self.assertTrue(res_docx.success, res_docx.message)
                self.assertTrue(res_docx.output_path.exists())
                self.assertTrue(len(res_docx.output_path.read_text(encoding="utf-8").strip()) > 0)

    def test_missing_file_returns_error_result(self) -> None:
        res = self.service.convert_file(Path("C:/MID/no_existe_este_archivo_12345.pdf"))
        self.assertFalse(res.success)
        self.assertIsNone(res.output_path)

    def test_unsupported_binary_returns_error_result(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            unknown = Path(tmp) / "archivo.binxyz"
            unknown.write_bytes(b"\x00\x01\x02\x03\xfe\xff")
            res = self.service.convert_file(unknown)
            self.assertFalse(res.success)
            self.assertIsNone(res.output_path)


if __name__ == "__main__":
    unittest.main()
