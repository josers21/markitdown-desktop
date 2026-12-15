"""Interfaz gráfica de escritorio para convertir documentos a Markdown."""

from __future__ import annotations

import ctypes
import queue
import subprocess
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Optional

from tkinterdnd2 import DND_FILES, TkinterDnD

from .converter import SUPPORTED_FILETYPES, ConversionResult, DocumentConverterService

# Paleta visual limpia y moderna
BG_WINDOW = "#F5F7FA"
BG_CARD = "#FFFFFF"
BG_DROP_IDLE = "#EEF4FF"
BG_DROP_ACTIVE = "#DBEAFE"
BORDER_DROP_IDLE = "#93C5FD"
BORDER_DROP_ACTIVE = "#2563EB"
TEXT_PRIMARY = "#1E293B"
TEXT_SECONDARY = "#475569"
TEXT_MUTED = "#64748B"
ACCENT_BLUE = "#2563EB"
ACCENT_BLUE_HOVER = "#1D4ED8"

STATUS_LABELS = {
    "pending": "En espera",
    "processing": "Procesando...",
    "success": "Convertido",
    "error": "Error",
}


def _enable_windows_dpi_awareness() -> None:
    """Activa el escalado nítido en pantallas HiDPI de Windows."""
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass


class MarkItDownApp(TkinterDnD.Tk):
    """Ventana principal de la aplicación conversora a Markdown."""

    def __init__(self, service: Optional[DocumentConverterService] = None) -> None:
        _enable_windows_dpi_awareness()
        super().__init__()

        self.service = service or DocumentConverterService()
        self.work_queue: queue.Queue[Optional[tuple[str, Path]]] = queue.Queue()
        self.ui_queue: queue.Queue[tuple[str, Any]] = queue.Queue()

        self._items_by_id: dict[str, dict[str, Any]] = {}
        self._pending_order: list[str] = []
        self._is_processing = False
        self._batch_total = 0
        self._batch_done = 0
        self._batch_ok = 0
        self._batch_err = 0
        self._closing = False

        self.auto_convert_var = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(
            value="Listo. Arrastra archivos o pulsa 'Seleccionar archivos...'."
        )

        self._configure_window()
        self._configure_styles()
        self._build_ui()
        self._register_drag_and_drop()

        self._worker_thread = threading.Thread(
            target=self._worker_loop,
            name="MarkItDownWorker",
            daemon=True,
        )
        self._worker_thread.start()
        self.after(80, self._poll_ui_queue)

    def _configure_window(self) -> None:
        self.title("MarkItDown — Conversor a Markdown")
        self.geometry("820x600")
        self.minsize(660, 480)
        self.configure(bg=BG_WINDOW)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _configure_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("App.TFrame", background=BG_WINDOW)
        style.configure("Card.TFrame", background=BG_CARD)
        style.configure(
            "Title.TLabel",
            background=BG_WINDOW,
            foreground=TEXT_PRIMARY,
            font=("Segoe UI", 15, "bold"),
        )
        style.configure(
            "Subtitle.TLabel",
            background=BG_WINDOW,
            foreground=TEXT_SECONDARY,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Status.TLabel",
            background=BG_WINDOW,
            foreground=TEXT_SECONDARY,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Primary.TButton",
            font=("Segoe UI", 9, "bold"),
            padding=(14, 7),
            background=ACCENT_BLUE,
            foreground="#FFFFFF",
            borderwidth=0,
        )
        style.map(
            "Primary.TButton",
            background=[("active", ACCENT_BLUE_HOVER), ("disabled", "#94A3B8")],
            foreground=[("disabled", "#F8FAFC")],
        )
        style.configure(
            "Secondary.TButton",
            font=("Segoe UI", 9),
            padding=(12, 7),
        )
        style.configure(
            "App.TCheckbutton",
            background=BG_WINDOW,
            foreground=TEXT_PRIMARY,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview",
            font=("Segoe UI", 9),
            rowheight=28,
            background=BG_CARD,
            fieldbackground=BG_CARD,
            foreground=TEXT_PRIMARY,
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#E2E8F0",
            foreground=TEXT_PRIMARY,
            padding=(8, 6),
        )
        style.map(
            "Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", TEXT_PRIMARY)],
        )

    def _build_ui(self) -> None:
        container = ttk.Frame(self, style="App.TFrame", padding=18)
        container.pack(fill=tk.BOTH, expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(3, weight=1)

        # Cabecera
        header = ttk.Frame(container, style="App.TFrame")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        ttk.Label(
            header,
            text="Conversor de Documentos a Markdown",
            style="Title.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            header,
            text="Los archivos .md se guardan automáticamente en la misma carpeta que el original sin sobrescribir existentes.",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        # Zona Drag & Drop
        self.drop_frame = tk.Frame(
            container,
            bg=BG_DROP_IDLE,
            highlightbackground=BORDER_DROP_IDLE,
            highlightthickness=2,
            bd=0,
            cursor="hand2",
        )
        self.drop_frame.grid(row=1, column=0, sticky="ew", pady=(0, 12))

        self.drop_title = tk.Label(
            self.drop_frame,
            text="Arrastra y suelta tus documentos aquí",
            bg=BG_DROP_IDLE,
            fg=TEXT_PRIMARY,
            font=("Segoe UI", 12, "bold"),
            cursor="hand2",
        )
        self.drop_title.pack(pady=(18, 4))

        self.drop_subtitle = tk.Label(
            self.drop_frame,
            text="Soporta .pdf, .docx, .doc, .pptx, .xlsx, .xls, .html, .csv, .txt, .epub, .msg, .zip — o haz clic aquí para explorar",
            bg=BG_DROP_IDLE,
            fg=TEXT_MUTED,
            font=("Segoe UI", 9),
            cursor="hand2",
        )
        self.drop_subtitle.pack(pady=(0, 18))

        for widget in (self.drop_frame, self.drop_title, self.drop_subtitle):
            widget.bind("<Button-1>", lambda _e: self._on_select_files())

        # Barra de controles
        controls = ttk.Frame(container, style="App.TFrame")
        controls.grid(row=2, column=0, sticky="ew", pady=(0, 10))

        self.select_btn = ttk.Button(
            controls,
            text="Seleccionar archivos...",
            style="Primary.TButton",
            command=self._on_select_files,
        )
        self.select_btn.pack(side=tk.LEFT)

        self.convert_btn = ttk.Button(
            controls,
            text="Convertir pendientes",
            style="Secondary.TButton",
            command=self._on_convert_pending,
            state=tk.DISABLED,
        )
        self.convert_btn.pack(side=tk.LEFT, padx=(8, 0))

        self.clear_btn = ttk.Button(
            controls,
            text="Limpiar lista",
            style="Secondary.TButton",
            command=self._on_clear_list,
        )
        self.clear_btn.pack(side=tk.LEFT, padx=(8, 0))

        self.auto_check = ttk.Checkbutton(
            controls,
            text="Convertir automáticamente",
            style="App.TCheckbutton",
            variable=self.auto_convert_var,
            command=self._update_buttons_state,
        )
        self.auto_check.pack(side=tk.RIGHT)

        # Lista de archivos y resultados
        table_card = ttk.Frame(container, style="Card.TFrame")
        table_card.grid(row=3, column=0, sticky="nsew")
        table_card.columnconfigure(0, weight=1)
        table_card.rowconfigure(0, weight=1)

        columns = ("file", "status", "detail")
        self.tree = ttk.Treeview(
            table_card,
            columns=columns,
            show="headings",
            selectmode="browse",
        )
        self.tree.heading("file", text="Archivo")
        self.tree.heading("status", text="Estado")
        self.tree.heading("detail", text="Salida / Detalle (doble clic para abrir)")

        self.tree.column("file", width=230, minwidth=150, stretch=True)
        self.tree.column("status", width=115, minwidth=95, stretch=False, anchor="center")
        self.tree.column("detail", width=390, minwidth=200, stretch=True)

        self.tree.tag_configure("pending", foreground="#64748B")
        self.tree.tag_configure("processing", foreground="#1D4ED8", background="#EFF6FF")
        self.tree.tag_configure("success", foreground="#15803D")
        self.tree.tag_configure("error", foreground="#B91C1C", background="#FEF2F2")

        scrollbar = ttk.Scrollbar(table_card, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<Double-1>", self._on_row_double_click)

        # Barra inferior de progreso y estado
        footer = ttk.Frame(container, style="App.TFrame")
        footer.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        footer.columnconfigure(0, weight=1)

        self.progress = ttk.Progressbar(footer, mode="determinate", maximum=100, value=0)
        self.progress.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel").grid(
            row=1, column=0, sticky="w"
        )

    def _register_drag_and_drop(self) -> None:
        """Habilita Drag & Drop en toda la ventana y resalta la zona de entrega."""
        for target in (self, self.drop_frame, self.drop_title, self.drop_subtitle):
            target.drop_target_register(DND_FILES)
            target.dnd_bind("<<Drop>>", self._on_drop)
            target.dnd_bind("<<DragEnter>>", lambda _e: self._set_drop_highlight(True))
            target.dnd_bind("<<DragLeave>>", lambda _e: self._set_drop_highlight(False))

    def _set_drop_highlight(self, active: bool) -> None:
        bg = BG_DROP_ACTIVE if active else BG_DROP_IDLE
        border = BORDER_DROP_ACTIVE if active else BORDER_DROP_IDLE
        self.drop_frame.configure(bg=bg, highlightbackground=border)
        self.drop_title.configure(bg=bg)
        self.drop_subtitle.configure(bg=bg)

    def _on_drop(self, event: Any) -> str:
        self._set_drop_highlight(False)
        raw_paths = self.tk.splitlist(event.data)
        paths = [Path(p) for p in raw_paths if str(p).strip()]
        if paths:
            self.enqueue_files(paths)
        return "copy"

    def _on_select_files(self) -> None:
        selected = filedialog.askopenfilenames(
            parent=self,
            title="Seleccionar documentos para convertir a Markdown",
            filetypes=SUPPORTED_FILETYPES,
        )
        if selected:
            self.enqueue_files([Path(p) for p in selected])

    def enqueue_files(self, paths: list[Path]) -> None:
        """Agrega archivos a la tabla y los envía al worker si la conversión automática está activa."""
        added_pending = 0
        for path in paths:
            if path.is_dir():
                item_id = self.tree.insert(
                    "",
                    tk.END,
                    values=(
                        path.name or str(path),
                        STATUS_LABELS["error"],
                        "Carpeta omitida: arrastra o selecciona archivos individuales.",
                    ),
                    tags=("error",),
                )
                self._items_by_id[item_id] = {
                    "source_path": path,
                    "output_path": None,
                    "status": "error",
                    "detail": "Carpeta omitida: selecciona archivos individuales.",
                }
                self.tree.see(item_id)
                continue

            item_id = self.tree.insert(
                "",
                tk.END,
                values=(path.name, STATUS_LABELS["pending"], str(path)),
                tags=("pending",),
            )
            self._items_by_id[item_id] = {
                "source_path": path,
                "output_path": None,
                "status": "pending",
                "detail": str(path),
            }
            self._pending_order.append(item_id)
            self.tree.see(item_id)
            added_pending += 1

        if added_pending > 0 and self.auto_convert_var.get():
            self._dispatch_pending()
        elif added_pending > 0:
            self.status_var.set(
                f"{len(self._pending_order)} archivo(s) en espera. Pulsa 'Convertir pendientes' para iniciar."
            )

        self._update_buttons_state()

    def _on_convert_pending(self) -> None:
        self._dispatch_pending()
        self._update_buttons_state()

    def _dispatch_pending(self) -> None:
        if not self._pending_order:
            return

        if not self._is_processing:
            self._batch_total = 0
            self._batch_done = 0
            self._batch_ok = 0
            self._batch_err = 0

        to_queue = list(self._pending_order)
        self._pending_order.clear()

        for item_id in to_queue:
            meta = self._items_by_id.get(item_id)
            if meta and meta["status"] == "pending":
                self._batch_total += 1
                self.work_queue.put((item_id, meta["source_path"]))

        self._is_processing = True
        self._refresh_progress()

    def _on_clear_list(self) -> None:
        removable = [
            item_id
            for item_id, meta in self._items_by_id.items()
            if meta["status"] in ("success", "error", "pending")
        ]
        for item_id in removable:
            if item_id in self._pending_order:
                self._pending_order.remove(item_id)
            self._items_by_id.pop(item_id, None)
            if self.tree.exists(item_id):
                self.tree.delete(item_id)

        if not self._items_by_id and not self._is_processing:
            self._batch_total = 0
            self._batch_done = 0
            self._batch_ok = 0
            self._batch_err = 0
            self.progress.configure(value=0)
            self.status_var.set("Lista limpia. Arrastra o selecciona nuevos archivos.")

        self._update_buttons_state()

    def _on_row_double_click(self, _event: Any) -> None:
        selected = self.tree.selection()
        if not selected:
            return
        item_id = selected[0]
        meta = self._items_by_id.get(item_id)
        if not meta:
            return

        if meta["status"] == "success" and meta["output_path"]:
            output_path = Path(meta["output_path"])
            if output_path.exists():
                subprocess.Popen(["explorer", f"/select,{output_path}"])
            else:
                messagebox.showwarning(
                    "Archivo no encontrado",
                    f"El archivo generado ya no está en:\n{output_path}",
                    parent=self,
                )
        elif meta["status"] == "error":
            messagebox.showerror(
                f"Error en {meta['source_path'].name}",
                meta["detail"],
                parent=self,
            )

    def _worker_loop(self) -> None:
        while True:
            item = self.work_queue.get()
            if item is None:
                self.work_queue.task_done()
                break

            item_id, source_path = item
            self.ui_queue.put(("started", (item_id, source_path)))
            result = self.service.convert_file(source_path)
            self.ui_queue.put(("finished", (item_id, result)))
            self.work_queue.task_done()

    def _poll_ui_queue(self) -> None:
        if self._closing:
            return

        while True:
            try:
                event_type, payload = self.ui_queue.get_nowait()
            except queue.Empty:
                break

            if event_type == "started":
                item_id, source_path = payload
                self._handle_item_started(item_id, source_path)
            elif event_type == "finished":
                item_id, result = payload
                self._handle_item_finished(item_id, result)

        self.after(80, self._poll_ui_queue)

    def _handle_item_started(self, item_id: str, source_path: Path) -> None:
        if item_id in self._items_by_id and self.tree.exists(item_id):
            self._items_by_id[item_id]["status"] = "processing"
            self.tree.item(
                item_id,
                values=(source_path.name, STATUS_LABELS["processing"], "Convirtiendo..."),
                tags=("processing",),
            )
            self.tree.see(item_id)

        current_num = min(self._batch_done + 1, max(self._batch_total, 1))
        self.status_var.set(
            f"Procesando {current_num} de {self._batch_total}: {source_path.name}..."
        )
        self._update_buttons_state()

    def _handle_item_finished(self, item_id: str, result: ConversionResult) -> None:
        self._batch_done += 1
        if result.success:
            self._batch_ok += 1
            status_key = "success"
            detail = f"{result.output_path}" if result.output_path else result.message
        else:
            self._batch_err += 1
            status_key = "error"
            detail = result.message

        if item_id in self._items_by_id and self.tree.exists(item_id):
            self._items_by_id[item_id].update(
                {
                    "status": status_key,
                    "output_path": result.output_path,
                    "detail": detail,
                }
            )
            self.tree.item(
                item_id,
                values=(result.source_path.name, STATUS_LABELS[status_key], detail),
                tags=(status_key,),
            )

        self._refresh_progress()

        if self._batch_done >= self._batch_total and self.work_queue.empty():
            self._is_processing = False
            self.status_var.set(
                f"Completado: {self._batch_ok} convertido(s), {self._batch_err} error(es)."
            )

        self._update_buttons_state()

    def _refresh_progress(self) -> None:
        if self._batch_total <= 0:
            self.progress.configure(value=0)
            return
        percent = (self._batch_done / self._batch_total) * 100
        self.progress.configure(value=min(100, percent))

    def _update_buttons_state(self) -> None:
        has_pending = len(self._pending_order) > 0
        self.convert_btn.configure(state=tk.NORMAL if has_pending else tk.DISABLED)

    def _on_close(self) -> None:
        self._closing = True
        try:
            self.work_queue.put_nowait(None)
        except Exception:
            pass
        self.destroy()


def run_app() -> None:
    """Inicializa y ejecuta el bucle principal de la interfaz."""
    app = MarkItDownApp()
    app.mainloop()
