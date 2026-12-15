# MarkItDown Desktop

Aplicación de escritorio sencilla para Windows con interfaz **arrastrar y soltar (*Drag & Drop*)** construida sobre [Microsoft MarkItDown](https://github.com/microsoft/markitdown). Convierte documentos (`.pdf`, `.docx`, `.doc`, `.pptx`, `.xlsx`, etc.) a formato **Markdown (`.md`)** directamente en la **misma carpeta** que el archivo original.

## ¿Por qué usarlo con IAs?

Al trabajar con modelos de lenguaje (ChatGPT, Claude, Gemini, etc.), subir archivos PDF, Word o presentaciones directamente suele incluir formato binario, cabeceras pesadas o texto mal extraído que **consume muchos más tokens** y añade ruido. Convertir primero tus documentos a `.md` limpio:

- **Reduce el consumo de tokens** al eliminar metadatos y estructura pesada del formato original.
- **Mejora la calidad del contexto** gracias a una estructura en texto plano con encabezados, listas y tablas legibles por la IA.
- **Ahorra tiempo** al dejar el `.md` listo al lado del archivo original con solo arrastrarlo a la ventana.

## Características

- **Arrastrar y soltar (*Drag & Drop*)**: suelta uno o varios archivos directamente en la ventana, o selecciónalos con el explorador nativo.
- **Guardado en la misma carpeta sin sobrescribir**: genera `documento.md` junto al original; si ya existe, crea `documento_1.md`, `documento_2.md`, etc.
- **Procesamiento en segundo plano**: convierte en un hilo trabajador dedicado sin bloquear la interfaz, con barra de progreso y estado por archivo.
- **Conversión automática o por lotes**: empieza al instante al soltar los archivos (activado por defecto) o acumula pendientes para procesarlos con *Convertir pendientes*.
- **Acceso rápido al resultado**: haz **doble clic** sobre cualquier archivo convertido para abrir la carpeta en el Explorador de Windows con el `.md` seleccionado.
- **Soporte para `.doc` heredados**: convierte archivos `.doc` antiguos a `.docx` temporal mediante Microsoft Word COM (`pywin32`).

## Formatos soportados

- **Documentos**: `.pdf`, `.docx`, `.doc` *(requiere Microsoft Word instalado)*
- **Presentaciones**: `.pptx`
- **Hojas de cálculo y datos**: `.xlsx`, `.xls`, `.csv`
- **Web y texto**: `.html`, `.htm`, `.txt`, `.json`, `.xml`
- **Otros**: `.epub`, `.msg`, `.ipynb`, `.zip`

## Requisitos

- **Sistema operativo**: Windows 10 / 11
- **Python**: 3.10 – 3.14 (probado en Python 3.12)
- **Opcional**: Microsoft Word (solo necesario para convertir archivos `.doc` binarios antiguos)

## Instalación y uso

1. Clona el repositorio y entra en la carpeta:

   ```powershell
   git clone https://github.com/josers21/markitdown-desktop.git
   cd markitdown-desktop
   ```

2. Crea y activa el entorno virtual:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. Instala las dependencias:

   ```powershell
   pip install -r requirements.txt
   ```

4. Inicia la aplicación haciendo doble clic en `Abrir_MarkItDown.bat` o desde PowerShell:

   ```powershell
   .\.venv\Scripts\python.exe main.py
   ```

## Estructura del proyecto

```text
├── Abrir_MarkItDown.bat   # Lanzador rápido sin consola para Windows (.venv\Scripts\pythonw.exe)
├── main.py                # Punto de entrada de la aplicación
├── requirements.txt       # Dependencias del proyecto
├── app/
│   ├── __init__.py
│   ├── converter.py       # Servicio de conversión con MarkItDown y resolución de rutas .md
│   └── gui.py             # Interfaz Tkinter + Drag & Drop (tkinterdnd2)
└── tests/
    └── test_converter.py  # Pruebas unitarias y de integración
```

## Pruebas

Para ejecutar la batería de pruebas con `unittest`:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

## Créditos

Basado en [Microsoft MarkItDown](https://github.com/microsoft/markitdown).
