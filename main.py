"""Punto de entrada de la aplicación de escritorio MarkItDown."""

from __future__ import annotations

import sys
import traceback
from pathlib import Path
from tkinter import messagebox

# Asegura que el directorio raíz del proyecto esté en sys.path al lanzar con pythonw.exe
ROOT_DIR = Path(__file__).resolve().parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))


def main() -> None:
    try:
        from app.gui import run_app

        run_app()
    except Exception:
        error_text = traceback.format_exc()
        try:
            messagebox.showerror(
                "Error al iniciar MarkItDown",
                f"No se pudo iniciar la aplicación:\n\n{error_text}",
            )
        except Exception:
            sys.stderr.write(error_text + "\n")
        raise


if __name__ == "__main__":
    main()
