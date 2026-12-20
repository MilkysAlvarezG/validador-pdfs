"""
=============================================================================
 VALIDADOR DOCUMENTAL DE SOPORTES PDF - ESTILO BALO / TERMINAL
=============================================================================
 - Casilla de ruta editable: pega con Ctrl+V y presiona Enter o "Validar".
 - Selector de soporte obligatorio: FVS por defecto (o FBS, FEB, FEV, FAT...).
 - Escaneo automático de todas las subcarpetas EV... al tiempo.
 - Vista de 2 paneles negros: OK (verde) | Errores y Advertencias (rojo/amarillo).
 - Avisos de coincidencia con subcarpeta y NIT incorrecto.
 - Compresión ZIP y exportación de reporte.
=============================================================================
"""

import os
import re
import csv
import threading
import zipfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
from collections import OrderedDict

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

# =========================================================================
# CATÁLOGO DE CÓDIGOS
# =========================================================================
CATALOGO = OrderedDict([
    ("FVS", "Valoración / Ficha inicial"),
    ("FBS", "Factura de servicios / EPS"),
    ("FEB", "Factura de venta / EPS"),
    ("FEV", "Factura de venta (variante)"),
    ("FAT", "Factura de SOAT"),
    ("HAU", "Historia atención urgencias / clínica"),
    ("PDE", "Documento de egreso / pendiente"),
    ("HEV", "Evolución / Historia clínica"),
    ("EPI", "Epicrisis"),
    ("HAM", "Hoja de medicamentos y balance de líquidos"),
    ("PDX", "Resultados / laboratorios"),
    ("DQX", "Informe quirúrgico"),
    ("DOX", "Informe quirúrgico (variante)"),
    ("RAN", "Informe anestésico"),
    ("CRC", "Comprobante de recibido del usuario"),
    ("OPF", "Orden médica / tirilla de vacunas"),
    ("TAP", "Traslado"),
    ("TNA", "Traslado asistencial"),
    ("FMO", "Factura materiales de osteosíntesis"),
])

CODIGOS_FACTURA = {"FBS", "FEB", "FEV", "FAT"}
NIT_DEFECTO = "892115010"
PATRON_EV = re.compile(r"^EV\d+$", re.IGNORECASE)


class ValidadorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Validador de Soportes PDF - EPS")
        self.root.geometry("1280x760")
        self.root.minsize(1050, 650)
        self.root.configure(bg="#0B2545")

        self.is_running = False
        self.selected_folder = ""
        self.results = []

        self._build_ui()
        self._bind_shortcuts()

    # ---------------------------------------------------------------------
    # INTERFAZ (estilo Validador BALO: compacto arriba, terminal grande)
    # ---------------------------------------------------------------------
    def _build_ui(self):
        # --- Barra superior azul oscuro ---
        top = tk.Frame(self.root, bg="#005A9C", pady=6)
        top.pack(fill="x")

        # Fila 1: Ruta + botones
        row1 = tk.Frame(top, bg="#005A9C")
        row1.pack(fill="x", padx=10, pady=(2, 4))

        tk.Label(
            row1, text="Carpeta Seleccionada:",
            bg="#005A9C", fg="white", font=("Segoe UI", 10, "bold")
        ).pack(side="left", padx=(0, 6))

        self.path_var = tk.StringVar()
        self.path_entry = tk.Entry(
            row1, textvariable=self.path_var,
            font=("Consolas", 11), bg="#F0F4F8", fg="#000000",
            insertbackground="#000000", relief="solid", bd=1
        )
        self.path_entry.pack(side="left", fill="x", expand=True, padx=(0, 8), ipady=4)
        self.path_entry.bind("<Return>", lambda _e: self.run_validate())

        btn_style = {"font": ("Segoe UI", 9, "bold"), "relief": "raised", "bd": 1, "padx": 10, "pady": 4}

        tk.Button(
            row1, text="📂 Examinar", bg="#E2E8F0", fg="#000000",
            command=self.browse_folder, **btn_style
        ).pack(side="left", padx=3)

        self.btn_validate = tk.Button(
            row1, text="🔍 Validar", bg="#10B981", fg="white",
            activebackground="#059669", activeforeground="white",
            command=self.run_validate, **btn_style
        )
        self.btn_validate.pack(side="left", padx=3)

        self.btn_zip = tk.Button(
            row1, text="📦 Comprimir ZIP", bg="#2563EB", fg="white",
            activebackground="#1D4ED8", activeforeground="white",
            command=self.run_zip, **btn_style
        )
        self.btn_zip.pack(side="left", padx=3)

        # Fila 2: Tipo obligatorio + NIT + opciones
        row2 = tk.Frame(top, bg="#005A9C")
        row2.pack(fill="x", padx=10, pady=(2, 0))

        tk.Label(
            row2, text="Soporte Obligatorio:",
            bg="#005A9C", fg="white", font=("Segoe UI", 10, "bold")
        ).pack(side="left", padx=(0, 6))

        self.mandatory_var = tk.StringVar(value="FVS")
        self.combo_mandatory = ttk.Combobox(
            row2, textvariable=self.mandatory_var,
            values=list(CATALOGO.keys()), width=10, state="readonly",
            font=("Consolas", 10, "bold")
        )
        self.combo_mandatory.pack(side="left", padx=(0, 14))

        tk.Label(
            row2, text="NIT esperado:",
            bg="#005A9C", fg="white", font=("Segoe UI", 10, "bold")
        ).pack(side="left", padx=(0, 4))

        self.nit_var = tk.StringVar(value=NIT_DEFECTO)
        tk.Entry(
            row2, textvariable=self.nit_var, width=13,
            font=("Consolas", 10, "bold"), bg="#F0F4F8", fg="#000000"
        ).pack(side="left", padx=(0, 14), ipady=2)

        self.batch_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            row2, text="Si pego una carpeta EV, validar todas las EV hermanas",
            variable=self.batch_var, bg="#005A9C", fg="white",
            activebackground="#005A9C", activeforeground="white",
            selectcolor="#005A9C", font=("Segoe UI", 9)
        ).pack(side="left", padx=(0, 14))

        self.engine_lbl = tk.Label(
            row2, text=f"Motor PDF: {(PDF_ENGINE or 'NO').upper()}",
            bg="#005A9C", fg="#A7F3D0", font=("Segoe UI", 9, "bold")
        )
        self.engine_lbl.pack(side="right")

        # --- Barra de progreso fina ---
        prog_frame = tk.Frame(self.root, bg="#0B2545")
        prog_frame.pack(fill="x")
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill="x", padx=2, pady=2)

        # --- Área principal: 2 paneles negros ---
        main = tk.PanedWindow(
            self.root, orient="horizontal", bg="#0B2545",
            sashwidth=5, sashrelief="raised", bd=2
        )
        main.pack(fill="both", expand=True, padx=6, pady=(2, 4))

        # Panel Izquierdo: OK / correctos
        left_frame = tk.LabelFrame(
            main, text=" ✅ SOPORTES CORRECTOS (OK) ",
            bg="#000000", fg="#34D399",
            font=("Segoe UI", 10, "bold"), bd=2, relief="groove"
        )
        main.add(left_frame, minsize=380)
        left_frame.pack_propagate(False)

        self.txt_ok = tk.Text(
            left_frame, bg="#000000", fg="#00FF66",
            font=("Consolas", 10), wrap="word", state="disabled",
            insertbackground="white", padx=8, pady=6, bd=0
        )
        self.txt_ok.pack(side="left", fill="both", expand=True)
        sb_ok = ttk.Scrollbar(left_frame, command=self.txt_ok.yview)
        sb_ok.pack(side="right", fill="y")
        self.txt_ok.configure(yscrollcommand=sb_ok.set)

        # Panel Derecho: Errores y advertencias
        right_frame = tk.LabelFrame(
            main, text=" ❌ ERRORES Y ADVERTENCIAS ",
            bg="#000000", fg="#F87171",
            font=("Segoe UI", 10, "bold"), bd=2, relief="groove"
        )
        main.add(right_frame, minsize=450)
        right_frame.pack_propagate(False)

        self.txt_err = tk.Text(
            right_frame, bg="#000000", fg="#FF4D4D",
            font=("Consolas", 10), wrap="word", state="disabled",
            insertbackground="white", padx=8, pady=6, bd=0
        )
        self.txt_err.pack(side="left", fill="both", expand=True)
        sb_err = ttk.Scrollbar(right_frame, command=self.txt_err.yview)
        sb_err.pack(side="right", fill="y")
        self.txt_err.configure(yscrollcommand=sb_err.set)

        self.txt_err.tag_config("err", foreground="#FF4D4D")
        self.txt_err.tag_config("warn", foreground="#FFC000")
        self.txt_err.tag_config("header", foreground="#FFFFFF", font=("Consolas", 10, "bold"))
        self.txt_err.tag_config("info", foreground="#38BDF8")

        # --- Pie de estado ---
        footer = tk.Frame(self.root, bg="#0B2545")
        footer.pack(fill="x", padx=8, pady=(0, 5))

        self.status_var = tk.StringVar(value="Listo. Pega la ruta con Ctrl+V y presiona Enter o 'Validar'.")
        tk.Label(
            footer, textvariable=self.status_var,
            bg="#0B2545", fg="white", font=("Segoe UI", 9)
        ).pack(side="left")

        tk.Button(
            footer, text="📋 Copiar errores", bg="#334155", fg="white",
            font=("Segoe UI", 8, "bold"), command=self.copy_errors
        ).pack(side="right", padx=4)
        tk.Button(
            footer, text="📄 Exportar reporte", bg="#334155", fg="white",
            font=("Segoe UI", 8, "bold"), command=self.export_report
        ).pack(side="right", padx=4)

    def _bind_shortcuts(self):
        # Ctrl+V explícito en la casilla de ruta
        self.path_entry.bind("<Control-v>", self._paste_path)
        self.path_entry.bind("<Control-V>", self._paste_path)
        self.root.after(200, self.path_entry.focus_set)

    def _paste_path(self, _event=None):
        try:
            clip = self.root.clipboard_get()
        except Exception:
            return "break"
        cleaned = clip.strip().strip('"').strip("'")
        self.path_var.set(cleaned)
        self.path_entry.icursor(tk.END)
        return "break"

    # ---------------------------------------------------------------------
    # UTILIDADES DE TEXTO
    # ---------------------------------------------------------------------
    def _clear_panels(self):
        for w in (self.txt_ok, self.txt_err):
            w.configure(state="normal")
            w.delete("1.0", tk.END)
            w.configure(state="disabled")

    def _append_ok(self, line):
        self.txt_ok.configure(state="normal")
        self.txt_ok.insert(tk.END, line + "\n")
        self.txt_ok.see(tk.END)
        self.txt_ok.configure(state="disabled")

    def _append_err(self, line, tag="err"):
        self.txt_err.configure(state="normal")
        self.txt_err.insert(tk.END, line + "\n", tag)
        self.txt_err.see(tk.END)
        self.txt_err.configure(state="disabled")

    def copy_errors(self):
        txt = self.txt_err.get("1.0", tk.END).strip()
        if not txt:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(txt)
        messagebox.showinfo("Copiado", "Listado de errores copiado al portapapeles.")

    def set_buttons(self, enabled):
        st = "normal" if enabled else "disabled"
        self.btn_validate.configure(state=st)
        self.btn_zip.configure(state=st)
        self.combo_mandatory.configure(state="readonly" if enabled else "disabled")

    # ---------------------------------------------------------------------
    # SELECCIÓN DE CARPETA
    # ---------------------------------------------------------------------
    def browse_folder(self):
        if self.is_running:
            return
        folder = filedialog.askdirectory(title="Seleccione carpeta raíz (mes/año) o una carpeta EV")
        if folder:
            self.path_var.set(os.path.normpath(folder))
            self.path_entry.icursor(tk.END)

    # ---------------------------------------------------------------------
    # DISPARADORES
    # ---------------------------------------------------------------------
    def run_validate(self):
        if self.is_running:
            return
        raw = self.path_var.get().strip().strip('"').strip("'")
        if not raw:
            messagebox.showwarning("Atención", "Pega o selecciona una ruta de carpeta primero.")
            return
        path = os.path.normpath(raw)
        if not os.path.exists(path):
            messagebox.showerror("Ruta no encontrada", f"No existe la ruta:\n\n{path}")
            return
        if not os.path.isdir(path):
            messagebox.showerror("Ruta inválida", "La ruta debe ser una carpeta.")
            return

        if PDF_ENGINE is None:
            messagebox.showerror("Error", "Falta librería pypdf.")
            return

        self.path_var.set(path)
        self.selected_folder = path
        self._clear_panels()
        self.results.clear()
        self.progress["value"] = 0

        self.set_buttons(False)
        self.is_running = True
        self.status_var.set("Validando carpetas...")

        threading.Thread(target=self._worker_validate, args=(path,), daemon=True).start()

    def run_zip(self):
        if self.is_running:
            return
        raw = self.path_var.get().strip().strip('"').strip("'")
        if not raw or not os.path.isdir(raw):
            messagebox.showwarning("Atención", "Selecciona o pega primero una carpeta válida para comprimir.")
            return
        path = os.path.normpath(raw)

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name = os.path.basename(path) or "soportes"
        zip_path = filedialog.asksaveasfilename(
            title="Guardar ZIP como...",
            initialdir=os.path.dirname(path) if os.path.dirname(path) else path,
            initialfile=f"{base_name}_{ts}.zip",
            defaultextension=".zip",
            filetypes=[("Archivo ZIP", "*.zip"), ("Todos", "*.*")]
        )
        if not zip_path:
            return

        self.set_buttons(False)
        self.is_running = True
        self.status_var.set("Comprimiendo ZIP...")
        threading.Thread(target=self._worker_zip, args=(path, zip_path), daemon=True).start()

    # ---------------------------------------------------------------------
    # TRABAJADORES EN SEGUNDO PLANO
    # ---------------------------------------------------------------------
    def _worker_validate(self, root_path):
        try:
            self._do_validate(root_path)
        except Exception as e:
            self.root.after(0, lambda e=e: self._append_err(f"❌ Error inesperado: {e}", "err"))
        finally:
            self.root.after(0, lambda: self._finish())

    def _worker_zip(self, root_path, zip_path):
        try:
            self._do_zip(root_path, zip_path)
        except Exception as e:
            self.root.after(0, lambda e=e: self._append_err(f"❌ Error al crear ZIP: {e}", "err"))
        finally:
            self.root.after(0, lambda: self._finish())

    def _finish(self):
        self.is_running = False
        self.set_buttons(True)

    # ---------------------------------------------------------------------
    # BÚSQUEDA DE CARPETAS EV
    # ---------------------------------------------------------------------
    def _find_ev_folders(self, root_path):
        base = os.path.basename(root_path.rstrip("\\/"))

        # Si la ruta misma es una carpeta EV...
        if PATRON_EV.match(base):
            if self.batch_var.get():
                parent = os.path.dirname(root_path)
                if parent and os.path.isdir(parent):
                    found = self._scan_ev_in(parent, include_self=root_path)
                    if found:
                        return found
            return [root_path]

        return self._scan_ev_in(root_path)

    def _scan_ev_in(self, root_path, include_self=None):
        evs = []
        if include_self:
            evs.append(include_self)
        for r, dirs, _files in os.walk(root_path):
            for d in dirs:
                if PATRON_EV.match(d):
                    evs.append(os.path.join(r, d))
        # orden natural
        return sorted(set(evs), key=lambda p: os.path.basename(p).upper())

    # ---------------------------------------------------------------------
    # LÓGICA DE VALIDACIÓN
    # ---------------------------------------------------------------------
    def _do_validate(self, root_path):
        nit = self.nit_var.get().strip()
        mandatory = self.mandatory_var.get().strip().upper()

        ev_folders = self._find_ev_folders(root_path)

        self.root.after(0, lambda: self._append_err(
            f"Ruta analizada: {root_path}", "info"))
        self.root.after(0, lambda: self._append_err(
            f"Soporte obligatorio: {mandatory}_{nit}_EVxxxxxx.pdf  |  Carpetas EV detectadas: {len(ev_folders)}", "info"))

        if not ev_folders:
            self.root.after(0, lambda: self._append_err(
                f"❌ No se encontraron subcarpetas EV... dentro de: {root_path}", "err"))
            self.root.after(0, lambda: self.status_var.set("No se encontraron carpetas EV."))
            return

        total = len(ev_folders)
        self.root.after(0, lambda: self.progress.configure(maximum=total, value=0))

        ok_count = 0
        bad_count = 0
        total_pdfs = 0
        mismatch_lines = []
        other_errors = []

        for idx, folder in enumerate(ev_folders, 1):
            folder_name = os.path.basename(folder.rstrip("\\/"))
            self.root.after(0, lambda idx=idx, t=total, fn=folder_name: self.status_var.set(
                f"Validando {idx}/{t}: {fn}"))

            res = self._validate_folder(folder, folder_name, nit, mandatory)
            self.results.append(res)
            total_pdfs += res["pdf_count"]

            if res["ok"]:
                ok_count += 1
                self.root.after(0, lambda fn=folder_name, r=res: self._append_ok(
                    f"✔ {fn}  ->  OK ({r['pdf_count']} PDFs, incluye {mandatory})"))
            else:
                bad_count += 1
                for m in res["mismatches"]:
                    mismatch_lines.append(m)
                for e in res["errors"]:
                    other_errors.append(e)

            self.root.after(0, lambda v=idx: self.progress.configure(value=v))

        # Volcar errores al panel derecho con el formato del video
        for e in other_errors:
            self.root.after(0, lambda e=e: self._append_err(e, "err"))

        if mismatch_lines:
            self.root.after(0, lambda: self._append_err(
                "\n" + "=" * 62, "header"))
            self.root.after(0, lambda: self._append_err(
                " SOPORTE / FACTURA NO COINCIDE CON SUBCARPETA", "header"))
            self.root.after(0, lambda: self._append_err(
                "=" * 62 + "\n", "header"))
            for m in mismatch_lines:
                self.root.after(0, lambda m=m: self._append_err(f"⚠ {m}", "warn"))

        self.root.after(0, lambda: self._append_err(
            f"\n{'=' * 62}\nRESUMEN: {ok_count} carpetas OK | {bad_count} con errores | {total_pdfs} PDFs analizados\n{'=' * 62}",
            "header"))
        self.root.after(0, lambda: self.status_var.set(
            f"Finalizado: {ok_count} OK, {bad_count} con errores de {total} carpetas."))

    def _validate_folder(self, folder, folder_name, nit, mandatory):
        try:
            files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
        except OSError as e:
            return {
                "folder": folder_name, "ok": False, "pdf_count": 0,
                "errors": [f"❌ No se puede leer la subcarpeta '{folder_name}': {e}"],
                "mismatches": [], "summary": "Sin acceso"
            }

        pdfs = sorted([f for f in files if f.lower().endswith(".pdf")])
        errors = []
        mismatches = []
        valid_codes = set()
        mandatory_present = False

        # Si la carpeta no tiene PDFs
        if not pdfs:
            errors.append(
                f"❌ La subcarpeta '{folder_name}' NO contiene el soporte obligatorio "
                f"{mandatory}_{nit}_{folder_name}.pdf (carpeta sin PDFs)"
            )
            return {
                "folder": folder_name, "ok": False, "pdf_count": 0,
                "errors": errors, "mismatches": mismatches, "summary": "Sin PDFs"
            }

        for fname in pdfs:
            full = os.path.join(folder, fname)
            stem = os.path.splitext(fname)[0]

            # 1) Integridad PDF
            valid_int, int_errs = self._check_pdf_integrity(full)
            if not valid_int:
                errors.append(
                    f"❌ PDF dañado en '{folder_name}': {fname} → {' | '.join(int_errs)}"
                )

            # 2) Estructura CODIGO_NIT_EVENTO
            parts = stem.split("_")
            if len(parts) != 3:
                errors.append(
                    f"❌ Nombre inválido en '{folder_name}': {fname} "
                    f"(debe ser CODIGO_{nit}_{folder_name}.pdf)"
                )
                continue

            code = parts[0].upper()
            file_nit = parts[1]
            file_ev = parts[2]

            nit_ok = (file_nit == nit)
            ev_ok = (file_ev.upper() == folder_name.upper())
            code_ok = code in CATALOGO

            if not code_ok:
                errors.append(f"❌ Código desconocido '{code}' en '{folder_name}': {fname}")

            if not nit_ok:
                errors.append(
                    f"❌ NIT incorrecto en '{folder_name}': {fname} "
                    f"(tiene '{file_nit}', debe ser '{nit}')"
                )

            if not ev_ok:
                etiqueta = "FACTURA" if code in CODIGOS_FACTURA else code
                mismatches.append(
                    f"{etiqueta} no coincide con subcarpeta: {file_ev} vs {folder_name}"
                )

            # Si cumple todo, contar como código válido
            if nit_ok and ev_ok and code_ok:
                valid_codes.add(code)
                if code == mandatory:
                    mandatory_present = True

        # 3) Verificar soporte obligatorio seleccionado (ej: FVS)
        if not mandatory_present:
            # Revisar si existe con el código pero mal nombrado / no coincide
            existe_mal = any(
                f.upper().startswith(mandatory + "_")
                for f in pdfs
            )
            if not existe_mal:
                errors.append(
                    f"❌ La subcarpeta '{folder_name}' NO contiene el soporte obligatorio "
                    f"{mandatory}_{nit}_{folder_name}.pdf"
                )
            else:
                # Ya se reportó el motivo (NIT incorrecto o no coincide con subcarpeta)
                if not any(f"'{folder_name}' NO contiene" in e for e in errors):
                    errors.append(
                        f"❌ La subcarpeta '{folder_name}' NO tiene un '{mandatory}_{nit}_{folder_name}.pdf' válido "
                        f"(revisar nombre/NIT/coincidencia arriba)"
                    )

        ok = (len(errors) == 0 and len(mismatches) == 0)
        return {
            "folder": folder_name,
            "ok": ok,
            "pdf_count": len(pdfs),
            "errors": errors,
            "mismatches": mismatches,
            "found_codes": sorted(valid_codes),
            "summary": "OK" if ok else "Con hallazgos"
        }

    def _check_pdf_integrity(self, path):
        errs = []
        try:
            size = os.path.getsize(path)
        except OSError as e:
            return False, [f"Sin acceso: {e}"]
        if size == 0:
            return False, ["Archivo vacío (0 bytes)"]
        if size < 64:
            return False, ["Demasiado pequeño para ser PDF"]

        try:
            with open(path, "rb") as f:
                if not f.read(8).startswith(b"%PDF-"):
                    errs.append("Cabecera %PDF- ausente")
        except OSError as e:
            return False, [f"No se puede leer: {e}"]

        try:
            with open(path, "rb") as f:
                f.seek(max(0, size - 2048))
                if b"%%EOF" not in f.read():
                    errs.append("Marcador %%EOF ausente (truncado)")
        except OSError as e:
            errs.append(f"No se puede leer el final: {e}")

        try:
            reader = PdfReader(path, strict=False)
            if reader.is_encrypted:
                try:
                    if not reader.decrypt(""):
                        return False, ["PDF protegido con contraseña"]
                except Exception as e:
                    return False, [f"Encriptación no soportada: {e}"]
            n_pages = len(reader.pages)
            if n_pages == 0:
                errs.append("PDF sin páginas")
            for idx, page in enumerate(reader.pages):
                try:
                    _ = page.mediabox
                    contents = page.get_contents()
                    if contents is not None:
                        _ = contents.get_data()
                except Exception as e:
                    errs.append(f"Página {idx + 1} ilegible: {e}")
                    if len(errs) > 5:
                        break
        except Exception as e:
            errs.append(f"Error al parsear: {e}")

        return (len(errs) == 0), errs

    # ---------------------------------------------------------------------
    # COMPRESIÓN ZIP
    # ---------------------------------------------------------------------
    def _do_zip(self, root_path, zip_path):
        folder = os.path.normpath(root_path)
        folder_name = os.path.basename(folder) or "soportes"

        files = []
        for r, _dirs, fns in os.walk(folder):
            for fn in fns:
                full = os.path.join(r, fn)
                files.append((full, os.path.relpath(full, folder)))

        if not files:
            self.root.after(0, lambda: self._append_err("⚠ La carpeta está vacía; no se creó ZIP.", "warn"))
            return

        total = len(files)
        self.root.after(0, lambda: self.progress.configure(maximum=total, value=0))

        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            for i, (full, rel) in enumerate(files, 1):
                arcname = os.path.join(folder_name, rel).replace("\\", "/")
                zf.write(full, arcname=arcname)
                self.root.after(0, lambda v=i: self.progress.configure(value=v))
                self.root.after(0, lambda i=i, t=total: self.status_var.set(f"Comprimiendo {i}/{t}..."))

        size_mb = os.path.getsize(zip_path) / (1024 * 1024)
        self.root.after(0, lambda: self._append_ok(f"📦 ZIP creado: {zip_path} ({size_mb:.2f} MB)"))
        self.root.after(0, lambda p=zip_path, mb=size_mb: messagebox.showinfo(
            "ZIP Creado", f"Archivo generado:\n\n{p}\n\nTamaño: {mb:.2f} MB"))
        self.root.after(0, lambda: self.status_var.set("ZIP generado con éxito."))

    # ---------------------------------------------------------------------
    # EXPORTAR REPORTE
    # ---------------------------------------------------------------------
    def export_report(self):
        if not self.results:
            messagebox.showwarning("Reporte", "Primero ejecuta una validación.")
            return
        out_dir = filedialog.askdirectory(title="Carpeta donde guardar el reporte")
        if not out_dir:
            return

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        csv_path = os.path.join(out_dir, f"reporte_soportes_{ts}.csv")
        txt_path = os.path.join(out_dir, f"reporte_soportes_{ts}.txt")

        try:
            with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["Carpeta", "Estado", "PDFs", "Errores", "No coinciden"])
                for r in self.results:
                    w.writerow([
                        r["folder"],
                        "OK" if r["ok"] else "ERROR",
                        r["pdf_count"],
                        " | ".join(r["errors"]),
                        " | ".join(r["mismatches"])
                    ])

            with open(txt_path, "w", encoding="utf-8") as f:
                f.write("REPORTE DE VALIDACIÓN DE SOPORTES\n")
                f.write("=" * 70 + "\n")
                f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"Ruta: {self.selected_folder}\n")
                f.write(f"Soporte obligatorio: {self.mandatory_var.get()} | NIT: {self.nit_var.get()}\n\n")
                f.write("--- CORRECTOS (OK) ---\n")
                f.write(self.txt_ok.get("1.0", tk.END).strip() + "\n\n")
                f.write("--- ERRORES Y ADVERTENCIAS ---\n")
                f.write(self.txt_err.get("1.0", tk.END).strip() + "\n")

            messagebox.showinfo("Reporte exportado", f"Se guardaron:\n\n• {csv_path}\n• {txt_path}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar:\n{e}")


def main():
    root = tk.Tk()
    ValidadorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
