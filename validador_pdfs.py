"""
Validador y Compresor de PDFs
=============================
- Valida PDFs (cabecera, marcador %%EOF, parseo, páginas legibles).
- Comprime la carpeta seleccionada en un ZIP.
- Interfaz gráfica con botones (tkinter, sin instalación extra).

Uso:
    pip install pypdf
    python validador_pdfs.py
"""

import os
import threading
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from datetime import datetime

# --- Motor de PDF (pypdf o PyPDF2, el que esté disponible) ---
try:
    from pypdf import PdfReader
    PDF_ENGINE = "pypdf"
except ImportError:
    try:
        from PyPDF2 import PdfReader
        PDF_ENGINE = "PyPDF2"
    except ImportError:
        PdfReader = None
        PDF_ENGINE = None


class PDFValidatorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Validador y Compresor de PDFs")
        self.root.geometry("820x620")
        self.root.minsize(720, 520)
        self.selected_folder = None
        self.is_running = False
        self._build_ui()

    # ---------- UI ----------
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill=tk.BOTH, expand=True)

        # 1. Selección de carpeta
        f1 = ttk.LabelFrame(main, text="1. Carpeta a procesar", padding=8)
        f1.pack(fill=tk.X, pady=(0, 8))
        self.folder_var = tk.StringVar(value="(ninguna carpeta seleccionada)")
        ttk.Entry(f1, textvariable=self.folder_var, state="readonly"
                  ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        ttk.Button(f1, text="Seleccionar...",
                   command=self.select_folder).pack(side=tk.LEFT)

        # 2. Acciones
        f2 = ttk.LabelFrame(main, text="2. Acciones", padding=8)
        f2.pack(fill=tk.X, pady=(0, 8))
        row = ttk.Frame(f2)
        row.pack(fill=tk.X)
        self.btn_validate = ttk.Button(row, text="🔍 Validar PDFs",
                                        command=lambda: self.run_task("validate"))
        self.btn_validate.pack(side=tk.LEFT, padx=4)
        self.btn_compress = ttk.Button(row, text="📦 Comprimir en ZIP",
                                        command=lambda: self.run_task("compress"))
        self.btn_compress.pack(side=tk.LEFT, padx=4)
        self.btn_both = ttk.Button(row, text="⚡ Validar y Comprimir",
                                    command=lambda: self.run_task("both"))
        self.btn_both.pack(side=tk.LEFT, padx=4)
        ttk.Button(row, text="🧹 Limpiar",
                   command=self.clear_log).pack(side=tk.RIGHT, padx=4)

        # 3. Progreso
        f3 = ttk.Frame(main)
        f3.pack(fill=tk.X, pady=(0, 8))
        self.progress = ttk.Progressbar(f3, mode="determinate")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        self.status_var = tk.StringVar(value="Listo")
        ttk.Label(f3, textvariable=self.status_var, width=28,
                  anchor=tk.E).pack(side=tk.RIGHT)

        # 4. Registro
        f4 = ttk.LabelFrame(main, text="Registro", padding=8)
        f4.pack(fill=tk.BOTH, expand=True)
        self.log = scrolledtext.ScrolledText(f4, height=15,
                                              font=("Consolas", 9), wrap=tk.WORD)
        self.log.pack(fill=tk.BOTH, expand=True)
        self.log.tag_config("error", foreground="#c0392b")
        self.log.tag_config("ok",    foreground="#1e8449")
        self.log.tag_config("warn",  foreground="#d68910")
        self.log.tag_config("info",  foreground="#2471a3")

        # Pie con estado del motor
        engine_txt = f"Motor PDF: {PDF_ENGINE}" if PDF_ENGINE else \
                     "⚠ Motor PDF: NO disponible (ejecuta: pip install pypdf)"
        ttk.Label(main, text=engine_txt, font=("TkDefaultFont", 8),
                  foreground="gray").pack(anchor=tk.W, pady=(4, 0))

    # ---------- Utilidades ----------
    def log_msg(self, msg, tag=None):
        self.log.insert(tk.END, msg + "\n", tag)
        self.log.see(tk.END)

    def clear_log(self):
        self.log.delete("1.0", tk.END)

    def select_folder(self):
        folder = filedialog.askdirectory(title="Selecciona la carpeta a procesar")
        if folder:
            self.selected_folder = folder
            self.folder_var.set(folder)
            self.log_msg(f"📁 Carpeta seleccionada: {folder}", "info")

    def set_running(self, running):
        self.is_running = running
        st = "disabled" if running else "normal"
        for b in (self.btn_validate, self.btn_compress, self.btn_both):
            b.config(state=st)

    @staticmethod
    def _human(n):
        for u in ("B", "KB", "MB", "GB"):
            if n < 1024:
                return f"{n:.1f} {u}"
            n /= 1024
        return f"{n:.1f} TB"

    # ---------- Lanzador de tareas ----------
    def run_task(self, task):
        if self.is_running:
            return
        if not self.selected_folder or not os.path.isdir(self.selected_folder):
            messagebox.showwarning("Aviso",
                "Primero debes seleccionar una carpeta válida.")
            return

        if task in ("validate", "both") and PDF_ENGINE is None:
            messagebox.showerror("Error",
                "No hay librería PDF instalada.\n\n"
                "Ejecuta en una terminal:\n    pip install pypdf\n\n"
                "Luego vuelve a abrir el programa.")
            return

        # Para compresión pedimos destino en el hilo principal (diálogo)
        zip_path = None
        if task in ("compress", "both"):
            folder = os.path.normpath(self.selected_folder)
            name = os.path.basename(folder)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            zip_path = filedialog.asksaveasfilename(
                title="Guardar ZIP como...",
                initialdir=os.path.dirname(folder),
                initialfile=f"{name}_{ts}.zip",
                defaultextension=".zip",
                filetypes=[("Archivo ZIP", "*.zip"), ("Todos", "*.*")])
            if not zip_path:
                self.log_msg("💤 Compresión cancelada por el usuario.", "warn")
                return

        self.set_running(True)
        self.progress["value"] = 0
        threading.Thread(target=self._worker, args=(task, zip_path),
                         daemon=True).start()

    def _worker(self, task, zip_path):
        try:
            if task == "validate":
                self._do_validate()
            elif task == "compress":
                self._do_compress(zip_path)
            elif task == "both":
                all_ok = self._do_validate()
                if all_ok:
                    self._do_compress(zip_path)
                else:
                    proceed = [False]
                    done = threading.Event()

                    def ask():
                        proceed[0] = messagebox.askyesno(
                            "PDFs con errores",
                            "Se encontraron PDFs con errores.\n\n"
                            "¿Deseas comprimir la carpeta de todas formas?")
                        done.set()

                    self.root.after(0, ask)
                    done.wait()
                    if proceed[0]:
                        self._do_compress(zip_path)
                    else:
                        self.root.after(0, lambda: self.log_msg(
                            "⏹ Compresión cancelada por el usuario.", "warn"))
        except Exception as e:
            self.root.after(0, lambda e=e: self.log_msg(
                f"💥 Error inesperado: {e}", "error"))
        finally:
            self.root.after(0, lambda: self.set_running(False))
            self.root.after(0, lambda: self.status_var.set("Listo"))

    # ---------- Recursos ----------
    def _find_pdfs(self, folder):
        pdfs = []
        for r, _dirs, files in os.walk(folder):
            for f in files:
                if f.lower().endswith(".pdf"):
                    pdfs.append(os.path.join(r, f))
        return pdfs

    # ---------- Validación ----------
    def _do_validate(self):
        folder = self.selected_folder
        pdfs = self._find_pdfs(folder)

        self.root.after(0, lambda: self.log_msg("=" * 70, "info"))
        self.root.after(0, lambda: self.log_msg(
            f"🔍 Validando PDFs en:\n   {folder}", "info"))
        self.root.after(0, lambda: self.log_msg("=" * 70, "info"))

        if not pdfs:
            self.root.after(0, lambda: self.log_msg(
                "⚠ No se encontraron archivos PDF.", "warn"))
            self.root.after(0, lambda: self.status_var.set("Sin PDFs"))
            return True

        total = len(pdfs)
        self.root.after(0, lambda: self.progress.config(maximum=total, value=0))

        ok_count = 0
        bad = []

        for i, pdf in enumerate(pdfs, 1):
            rel = os.path.relpath(pdf, folder)
            valid, errors = self._validate_pdf(pdf)
            if valid:
                ok_count += 1
                self.root.after(0, lambda r=rel: self.log_msg(
                    f"✅ OK   {r}", "ok"))
            else:
                bad.append((rel, errors))
                self.root.after(0, lambda r=rel, e=errors: self.log_msg(
                    f"❌ MAL  {r}\n        → " + " | ".join(e), "error"))
            self.root.after(0, lambda v=i: self.progress.config(value=v))
            self.root.after(0, lambda i=i, t=total: self.status_var.set(
                f"Validando {i}/{t}"))

        self.root.after(0, lambda: self.log_msg("=" * 70, "info"))
        summary = (f"📊 RESUMEN: {ok_count} válidos, {len(bad)} con errores "
                   f"de {total} totales")
        self.root.after(0, lambda s=summary: self.log_msg(
            s, "ok" if not bad else "warn"))
        return len(bad) == 0

    def _validate_pdf(self, path):
        """Devuelve (es_valido, [lista_de_errores])."""
        errors = []

        # 1) Tamaño
        try:
            size = os.path.getsize(path)
        except OSError as e:
            return False, [f"Sin acceso al archivo: {e}"]
        if size == 0:
            return False, ["Archivo vacío (0 bytes)"]
        if size < 64:
            return False, ["Demasiado pequeño para ser un PDF válido"]

        # 2) Cabecera %PDF-
        try:
            with open(path, "rb") as f:
                if not f.read(8).startswith(b"%PDF-"):
                    errors.append("Cabecera %PDF- ausente o inválida")
        except OSError as e:
            return False, [f"No se puede leer: {e}"]

        # 3) Marcador %%EOF al final (detecta truncamientos)
        try:
            with open(path, "rb") as f:
                f.seek(max(0, size - 2048))
                if b"%%EOF" not in f.read():
                    errors.append(
                        "Marcador %%EOF ausente (posible archivo truncado)")
        except OSError as e:
            errors.append(f"No se puede leer el final: {e}")

        # 4) Parseo estructural con pypdf/PyPDF2
        try:
            reader = PdfReader(path, strict=False)
            if reader.is_encrypted:
                try:
                    if not reader.decrypt(""):
                        errors.append("PDF encriptado con contraseña")
                        return False, errors
                except Exception as e:
                    errors.append(f"Encriptación no manejable: {e}")
                    return False, errors

            try:
                n_pages = len(reader.pages)
            except Exception as e:
                errors.append(f"No se pueden contar páginas: {e}")
                return False, errors

            if n_pages == 0:
                errors.append("PDF sin páginas")

            for idx, page in enumerate(reader.pages):
                try:
                    _ = page.mediabox          # fuerza carga del objeto
                    _ = list(page.keys())
                    contents = page.get_contents()
                    if contents is not None:
                        _ = contents.get_data()
                except Exception as e:
                    errors.append(f"Página {idx + 1} ilegible: {e}")
                    if len(errors) > 10:
                        errors.append("... (más errores omitidos)")
                        break
        except Exception as e:
            errors.append(f"Error al parsear el PDF: {e}")

        return (len(errors) == 0), errors

    # ---------- Compresión ----------
    def _do_compress(self, zip_path):
        folder = os.path.normpath(self.selected_folder)
        folder_name = os.path.basename(folder)

        # Reunir archivos
        files = []
        for r, _dirs, fns in os.walk(folder):
            for fn in fns:
                full = os.path.join(r, fn)
                files.append((full, os.path.relpath(full, folder)))

        if not files:
            self.root.after(0, lambda: self.log_msg(
                "⚠ La carpeta está vacía, no se crea ZIP.", "warn"))
            return

        total = len(files)
        self.root.after(0, lambda: self.progress.config(maximum=total, value=0))
        self.root.after(0, lambda: self.log_msg("=" * 70, "info"))
        self.root.after(0, lambda: self.log_msg(
            f"📦 Comprimiendo {total} archivos en:\n   {zip_path}", "info"))

        try:
            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED,
                                 compresslevel=6) as zf:
                for i, (full, rel) in enumerate(files, 1):
                    arcname = os.path.join(folder_name, rel).replace("\\", "/")
                    zf.write(full, arcname=arcname)
                    self.root.after(0, lambda v=i: self.progress.config(value=v))
                    self.root.after(0, lambda i=i, t=total: self.status_var.set(
                        f"Comprimiendo {i}/{t}"))

            zsize = os.path.getsize(zip_path)
            self.root.after(0, lambda: self.log_msg(
                f"✅ ZIP creado: {zip_path}\n   Tamaño: {self._human(zsize)}",
                "ok"))
            self.root.after(0, lambda p=zip_path: messagebox.showinfo(
                "Éxito", f"ZIP creado correctamente:\n\n{p}"))
        except Exception as e:
            self.root.after(0, lambda e=e: self.log_msg(
                f"❌ Error al comprimir: {e}", "error"))


def main():
    root = tk.Tk()
    try:
        root.tk.call("tk", "scaling", 1.2)
    except Exception:
        pass
    PDFValidatorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
