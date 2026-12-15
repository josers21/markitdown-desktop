"""Lógica de conversión de documentos a Markdown usando MarkItDown."""

from __future__ import annotations

import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from markitdown import (
    FileConversionException,
    MarkItDown,
    MissingDependencyException,
    UnsupportedFormatException,
)

# Filtros de archivos para el selector nativo de Windows
SUPPORTED_FILETYPES: list[tuple[str, str]] = [
    (
        "Documentos soportados",
        "*.pdf *.docx *.doc *.pptx *.xlsx *.xls *.html *.htm *.csv *.txt *.json *.xml *.epub *.msg *.ipynb *.zip",
    ),
    ("PDF (*.pdf)", "*.pdf"),
    ("Word (*.docx;*.doc)", "*.docx *.doc"),
    ("PowerPoint (*.pptx)", "*.pptx"),
    ("Excel (*.xlsx;*.xls;*.csv)", "*.xlsx *.xls *.csv"),
    ("Web y texto (*.html;*.htm;*.txt;*.json;*.xml)", "*.html *.htm *.txt *.json *.xml"),
    ("Otros (*.epub;*.msg;*.ipynb;*.zip)", "*.epub *.msg *.ipynb *.zip"),
    ("Todos los archivos (*.*)", "*.*"),
]

# Constante de Word COM para guardar como .docx
_WD_FORMAT_XML_DOCUMENT = 16


@dataclass(frozen=True)
class ConversionResult:
    """Resultado de la conversión de un único archivo."""

    source_path: Path
    output_path: Optional[Path]
    success: bool
    message: str


def resolve_output_path(input_path: Path) -> Path:
    """Devuelve una ruta .md en la misma carpeta evitando sobrescribir archivos existentes."""
    candidate = input_path.with_suffix(".md")
    if not candidate.exists():
        return candidate

    counter = 1
    while True:
        numbered = input_path.with_name(f"{input_path.stem}_{counter}.md")
        if not numbered.exists():
            return numbered
        counter += 1


def _convert_legacy_doc_to_docx(doc_path: Path, temp_dir: Path) -> Path:
    """Convierte un .doc binario clásico a .docx temporal mediante Microsoft Word COM."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "No está disponible pywin32 para convertir archivos .doc heredados."
        ) from exc

    target_docx = temp_dir / f"{doc_path.stem}.docx"
    word_app = None
    document = None
    com_initialized = False

    try:
        pythoncom.CoInitialize()
        com_initialized = True
        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = 0

        document = word_app.Documents.Open(
            str(doc_path.resolve()),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
        )
        document.SaveAs2(str(target_docx), FileFormat=_WD_FORMAT_XML_DOCUMENT)
        return target_docx
    except Exception as exc:
        raise RuntimeError(
            "No se pudo convertir el archivo .doc mediante Microsoft Word. "
            f"Detalle: {exc}"
        ) from exc
    finally:
        if document is not None:
            try:
                document.Close(SaveChanges=False)
            except Exception:
                pass
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass
        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


class DocumentConverterService:
    """Servicio de conversión secuencial con inicialización perezosa de MarkItDown."""

    def __init__(self) -> None:
        self._md: Optional[MarkItDown] = None

    def _get_engine(self) -> MarkItDown:
        if self._md is None:
            self._md = MarkItDown()
        return self._md

    def convert_file(self, source_path: Path) -> ConversionResult:
        """Convierte un archivo local a Markdown y lo guarda junto al original."""
        path = Path(source_path)

        if not path.exists():
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message="El archivo no existe o fue movido.",
            )

        if not path.is_file():
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message="Solo se pueden convertir archivos individuales (no carpetas).",
            )

        try:
            engine = self._get_engine()

            if path.suffix.lower() == ".doc":
                with tempfile.TemporaryDirectory(prefix="markitdown_doc_") as tmp_dir:
                    temp_docx = _convert_legacy_doc_to_docx(path, Path(tmp_dir))
                    result = engine.convert_local(temp_docx)
            else:
                result = engine.convert_local(path)

            markdown_text = result.markdown if result.markdown is not None else str(result)
            output_path = resolve_output_path(path)
            output_path.write_text(markdown_text, encoding="utf-8")

            return ConversionResult(
                source_path=path,
                output_path=output_path,
                success=True,
                message=f"Guardado en {output_path.name}",
            )

        except UnsupportedFormatException:
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message=f"Formato no soportado ({path.suffix or 'sin extensión'}).",
            )
        except MissingDependencyException as exc:
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message=f"Falta una dependencia para este formato: {exc}",
            )
        except FileConversionException as exc:
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message=f"Error al procesar el documento: {exc}",
            )
        except PermissionError as exc:
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message=f"Sin permisos de lectura o escritura: {exc}",
            )
        except Exception as exc:
            return ConversionResult(
                source_path=path,
                output_path=None,
                success=False,
                message=f"Error inesperado: {exc}",
            )
