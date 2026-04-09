import queue
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

try:
    import pythoncom
    import win32com.client as win32
except ImportError:
    pythoncom = None
    win32 = None


SUPPORTED_EXTENSIONS = {".doc", ".docx", ".docm"}
PDF_FORMAT = 17


class WordToPdfApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Exportador masivo Word a PDF")
        self.root.geometry("760x520")
        self.root.minsize(700, 460)

        self.folder_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Selecciona una carpeta para iniciar.")
        self.summary_var = tk.StringVar(value="Archivos encontrados: 0 | Convertidos: 0 | Errores: 0")

        self.event_queue: queue.Queue[tuple] = queue.Queue()
        self.worker_thread: threading.Thread | None = None

        self._build_ui()
        self.root.after(150, self._process_events)

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=16)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)

        title = ttk.Label(
            container,
            text="Convertidor masivo de Word a PDF",
            font=("Segoe UI", 15, "bold"),
        )
        title.grid(row=0, column=0, sticky="w")

        description = ttk.Label(
            container,
            text="Busca archivos .doc, .docx y .docm dentro de una carpeta y crea los PDF en 'pdf_exportados'.",
            wraplength=700,
        )
        description.grid(row=1, column=0, sticky="w", pady=(6, 16))

        folder_frame = ttk.Frame(container)
        folder_frame.grid(row=2, column=0, sticky="ew")
        folder_frame.columnconfigure(1, weight=1)

        ttk.Label(folder_frame, text="Carpeta origen:").grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.folder_entry = ttk.Entry(folder_frame, textvariable=self.folder_var)
        self.folder_entry.grid(row=0, column=1, sticky="ew")

        browse_button = ttk.Button(folder_frame, text="Examinar", command=self._choose_folder)
        browse_button.grid(row=0, column=2, padx=(8, 0))

        action_frame = ttk.Frame(container)
        action_frame.grid(row=3, column=0, sticky="ew", pady=(14, 10))
        action_frame.columnconfigure(1, weight=1)

        self.convert_button = ttk.Button(action_frame, text="Convertir todo", command=self._start_conversion)
        self.convert_button.grid(row=0, column=0, sticky="w")

        self.progress = ttk.Progressbar(action_frame, mode="determinate", maximum=100)
        self.progress.grid(row=0, column=1, sticky="ew", padx=(12, 0))

        status_label = ttk.Label(container, textvariable=self.status_var)
        status_label.grid(row=4, column=0, sticky="w")

        summary_label = ttk.Label(container, textvariable=self.summary_var)
        summary_label.grid(row=5, column=0, sticky="w", pady=(4, 10))

        self.log_box = ScrolledText(container, height=18, font=("Consolas", 10))
        self.log_box.grid(row=6, column=0, sticky="nsew")
        self.log_box.configure(state="disabled")

        container.rowconfigure(6, weight=1)

    def _choose_folder(self) -> None:
        folder = filedialog.askdirectory(title="Selecciona la carpeta con documentos Word")
        if folder:
            self.folder_var.set(folder)

    def _start_conversion(self) -> None:
        folder = Path(self.folder_var.get().strip())
        if not folder or not folder.exists() or not folder.is_dir():
            messagebox.showerror("Carpeta invalida", "Selecciona una carpeta valida antes de convertir.")
            return

        if pythoncom is None or win32 is None:
            messagebox.showerror(
                "Dependencia faltante",
                "Falta instalar 'pywin32'. Ejecuta: pip install -r requirements.txt",
            )
            return

        if self.worker_thread and self.worker_thread.is_alive():
            messagebox.showinfo("Proceso en curso", "Ya hay una conversion ejecutandose.")
            return

        self._clear_log()
        self.progress.configure(value=0, maximum=100)
        self.status_var.set("Buscando documentos de Word...")
        self.summary_var.set("Archivos encontrados: 0 | Convertidos: 0 | Errores: 0")
        self.convert_button.configure(state="disabled")

        self.worker_thread = threading.Thread(
            target=self._run_conversion,
            args=(folder,),
            daemon=True,
        )
        self.worker_thread.start()

    def _run_conversion(self, source_root: Path) -> None:
        files = sorted(
            path for path in source_root.rglob("*")
            if path.is_file() and path.suffix.lower() in SUPPORTED_EXTENSIONS
        )
        total = len(files)
        self.event_queue.put(("scan_complete", total))

        if total == 0:
            self.event_queue.put(("done", 0, 0, source_root / "pdf_exportados"))
            return

        pythoncom.CoInitialize()
        word = None
        success_count = 0
        error_count = 0
        output_root = source_root / "pdf_exportados"
        used_targets: set[Path] = set()

        fatal_error = False

        try:
            word = win32.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0

            for index, source_path in enumerate(files, start=1):
                target_path = self._build_output_path(
                    source_root=source_root,
                    output_root=output_root,
                    source_path=source_path,
                    used_targets=used_targets,
                )

                try:
                    target_path.parent.mkdir(parents=True, exist_ok=True)
                    if target_path.exists():
                        target_path.unlink()

                    document = word.Documents.Open(str(source_path.resolve()), ReadOnly=True)
                    try:
                        document.SaveAs(str(target_path.resolve()), FileFormat=PDF_FORMAT)
                    finally:
                        document.Close(False)

                    success_count += 1
                    self.event_queue.put(("log", f"[OK] {source_path} -> {target_path}"))
                except Exception as exc:
                    error_count += 1
                    self.event_queue.put(("log", f"[ERROR] {source_path} | {exc}"))

                self.event_queue.put(("progress", index, total, success_count, error_count, source_path.name))

        except Exception as exc:
            fatal_error = True
            self.event_queue.put(("fatal_error", str(exc)))
        finally:
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()
            self.event_queue.put(("done", success_count, error_count, output_root, fatal_error))

    @staticmethod
    def _build_output_path(
        source_root: Path,
        output_root: Path,
        source_path: Path,
        used_targets: set[Path],
    ) -> Path:
        relative_parent = source_path.relative_to(source_root).parent
        target_dir = output_root / relative_parent
        candidate = target_dir / f"{source_path.stem}.pdf"

        if candidate not in used_targets:
            used_targets.add(candidate)
            return candidate

        candidate = target_dir / f"{source_path.stem}_{source_path.suffix.lstrip('.')}.pdf"
        counter = 2
        while candidate in used_targets:
            candidate = target_dir / f"{source_path.stem}_{source_path.suffix.lstrip('.')}_{counter}.pdf"
            counter += 1

        used_targets.add(candidate)
        return candidate

    def _process_events(self) -> None:
        try:
            while True:
                event = self.event_queue.get_nowait()
                event_type = event[0]

                if event_type == "scan_complete":
                    total = event[1]
                    self.progress.configure(maximum=max(total, 1), value=0)
                    self.status_var.set(f"Se encontraron {total} archivo(s) Word.")
                    self.summary_var.set(f"Archivos encontrados: {total} | Convertidos: 0 | Errores: 0")

                elif event_type == "progress":
                    current, total, success_count, error_count, name = event[1:]
                    self.progress.configure(value=current)
                    self.status_var.set(f"Procesando {current}/{total}: {name}")
                    self.summary_var.set(
                        f"Archivos encontrados: {total} | Convertidos: {success_count} | Errores: {error_count}"
                    )

                elif event_type == "log":
                    self._append_log(event[1])

                elif event_type == "fatal_error":
                    self._append_log(f"[FATAL] {event[1]}")
                    self.status_var.set("La conversion no pudo iniciar. Revisa el detalle en el registro.")

                elif event_type == "done":
                    success_count, error_count, output_root, fatal_error = event[1:]
                    self.convert_button.configure(state="normal")
                    self.progress.configure(value=self.progress["maximum"])

                    if fatal_error:
                        self.status_var.set("La conversion se detuvo por un error al iniciar Word.")
                    elif success_count == 0 and error_count == 0:
                        self.status_var.set("No se encontraron documentos Word en la carpeta seleccionada.")
                    else:
                        self.status_var.set(f"Proceso finalizado. PDFs generados en: {output_root}")

                    self._append_log(
                        f"Finalizado. Convertidos: {success_count} | Errores: {error_count} | Salida: {output_root}"
                    )
        except queue.Empty:
            pass
        finally:
            self.root.after(150, self._process_events)

    def _append_log(self, message: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert("end", message + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")


def main() -> None:
    root = tk.Tk()
    app = WordToPdfApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
