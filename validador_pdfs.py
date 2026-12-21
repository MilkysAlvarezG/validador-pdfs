"""
=============================================================================
 VALIDADOR DOCUMENTAL DE SOPORTES PDF - ESTILO BALO / TERMINAL (LAPTOP)
=============================================================================
 - Casilla de ruta editable: pega con Ctrl+V y presiona Enter o "Validar".
 - Limpieza automática de caracteres raros en rutas/carpetas (#, -, espacios),
   conservando la estructura de los PDFs (_, letras y números).
 - Selector de soporte obligatorio: FVS por defecto (o FBS, FEB, FEV, FAT...).
 - Escaneo automático de todas las subcarpetas EV... al tiempo.
 - Vista de 2 paneles negros: OK (verde) | Errores y Advertencias.
 - Compresión ZIP con opciones:
     * Nombre de carpeta: EV00000 | 892115010_EV00000 | Original
     * Modo: Un solo ZIP | Un ZIP individual por cada carpeta EV
 - Exportación de reporte .csv y .txt.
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


def extraer_ev_canonico(nombre):
    """
    Extrae el código EV real ignorando caracteres raros como #, -, espacios.
    Ejemplos:
      '#EV008584-'      -> 'EV008584'
      'EV-008584'       -> 'EV008584'
      'EV008584 #1'     -> 'EV008584'
      'EV008584#32'     -> 'EV008584'  (el # corta los dígitos sobrantes)
    """
    if not nombre:
        return None
    m = re.search(r"EV[\s\-_#]*(\d+)", nombre, re.IGNORECASE)
    if m:
        return "EV" + m.group(1)
    return None


def limpiar_nombre_carpeta(nombre):
    """
    Limpia caracteres raros (#, -, espacios, etc.) de un nombre de carpeta,
    conservando letras, números, guion bajo (_) y punto (.).
    """
    if not nombre:
        return ""
    limpio = re.sub(r"[^A-Za-z0-9_.]", "", nombre)
    return limpio or nombre


class ValidadorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Validador de Soportes PDF - EPS")
        # Tamaño adaptado para portátil / doble ventana
        self.root.geometry("1020x640")
        self.root.minsize(680, 480)
        self.root.configure(bg="#0B2545")

        self.is_running = False
        self.selected_folder = ""
        self.results = []

        self._build_ui()
        self._bind_shortcuts()

    # ---------------------------------------------------------------------
    # INTERFAZ
    # ---------------------------------------------------------------------
    def _build_ui(self):
        top = tk.Frame(self.root, bg="#005A9C", pady=4)
        top.pack(fill="x")

        # Fila 1: Ruta + botones
        row1 = tk.Frame(top, bg="#005A9C")
        row1.pack(fill="x", padx=8, pady=(1, 3))

        tk.Label(
            row1, text="Carpeta:",
            bg="#005A9C", fg="white", font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 4))

        self.path_var = tk.StringVar()
        self.path_entry = tk.Entry(
            row1, textvariable=self.path_var,
            font=("Consolas", 10), bg="#F0F4F8", fg="#000000",
            insertbackground="#000000", relief="solid", bd=1
        )
        self.path_entry.pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=3)
        self.path_entry.bind("<Return>", lambda _e: self.run_validate())

        btn_style = {
            "font": ("Segoe UI", 8, "bold"),
            "relief": "raised", "bd": 1, "padx": 6, "pady": 3
        }

        tk.Button(
            row1, text="📂 Examinar", bg="#E2E8F0", fg="#000000",
            command=self.browse_folder, **btn_style
        ).pack(side="left", padx=2)

        self.btn_validate = tk.Button(
            row1, text="🔍 Validar", bg="#10B981", fg="white",
            activebackground="#059669", activeforeground="white",
            command=self.run_validate, **btn_style
        )
        self.btn_validate.pack(side="left", padx=2)

        self.btn_zip = tk.Button(
            row1, text="📦 ZIP", bg="#2563EB", fg="white",
            activebackground="#1D4ED8", activeforeground="white",
            command=self.run_zip, **btn_style
        )
        self.btn_zip.pack(side="left", padx=2)

        # Fila 2: Obligatorio + NIT + opciones
        row2 = tk.Frame(top, bg="#005A9C")
        row2.pack(fill="x", padx=8, pady=(0, 2))

        tk.Label(
            row2, text="Obligatorio:", bg="#005A9C", fg="white",
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 4))

        self.mandatory_var = tk.StringVar(value="FVS")
        self.combo_mandatory = ttk.Combobox(
            row2, textvariable=self.mandatory_var,
            values=list(CATALOGO.keys()), width=7, state="readonly",
            font=("Consolas", 9, "bold")
        )
        self.combo_mandatory.pack(side="left", padx=(0, 10))

        tk.Label(
            row2, text="NIT:", bg="#005A9C", fg="white",
            font=("Segoe UI", 9, "bold")
        ).pack(side="left", padx=(0, 4))

        self.nit_var = tk.StringVar(value=NIT_DEFECTO)
        tk.Entry(
            row2, textvariable=self.nit_var, width=11,
            font=("Consolas", 9, "bold"), bg="#F0F4F8", fg="#000000"
        ).pack(side="left", padx=(0, 10), ipady=1)

        self.batch_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            row2, text="Validar todas las EV hermanas",
            variable=self.batch_var, bg="#005A9C", fg="white",
            activebackground="#005A9C", activeforeground="white",
            selectcolor="#005A9C", font=("Segoe UI", 8)
        ).pack(side="left", padx=(0, 8))

        self.engine_lbl = tk.Label(
            row2, text=f"PDF: {(PDF_ENGINE or 'NO').upper()}",
            bg="#005A9C", fg="#A7F3D0", font=("Segoe UI", 8, "bold")
        )
        self.engine_lbl.pack(side="right")

        # Barra de progreso
        prog_frame = tk.Frame(self.root, bg="#0B2545")
        prog_frame.pack(fill="x")
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill="x", padx=2, pady=1)

        # Área principal: 2 paneles negros
        main = tk.PanedWindow(
            self.root, orient="horizontal", bg="#0B2545",
            sashwidth=4, sashrelief="raised", bd=2
        )
        main.pack(fill="both", expand=True, padx=4, pady=(1, 3))

        left_frame = tk.LabelFrame(
            main, text=" ✅ SOPORTES CORRECTOS (OK) ",
            bg="#000000", fg="#34D399",
            font=("Segoe UI", 9, "bold"), bd=2, relief="groove"
        )
        main.add(left_frame, minsize=220)
        left_frame.pack_propagate(False)

        self.txt_ok = tk.Text(
            left_frame, bg="#000000", fg="#00FF66",
            font=("Consolas", 9), wrap="word", state="disabled",
            insertbackground="white", padx=6, pady=4, bd=0
        )
        self.txt_ok.pack(side="left", fill="both", expand=True)
        sb_ok = ttk.Scrollbar(left_frame, command=self.txt_ok.yview)
        sb_ok.pack(side="right", fill="y")
        self.txt_ok.configure(yscrollcommand=sb_ok.set)

        right_frame = tk.LabelFrame(
            main, text=" ❌ ERRORES Y ADVERTENCIAS ",
            bg="#000000", fg="#F87171",
            font=("Segoe UI", 9, "bold"), bd=2, relief="groove"
        )
        main.add(right_frame, minsize=260)
        right_frame.pack_propagate(False)

        self.txt_err = tk.Text(
            right_frame, bg="#000000", fg="#FF4D4D",
            font=("Consolas", 9), wrap="word", state="disabled",
            insertbackground="white", padx=6, pady=4, bd=0
        )
        self.txt_err.pack(side="left", fill="both", expand=True)
        sb_err = ttk.Scrollbar(right_frame, command=self.txt_err.yview)
        sb_err.pack(side="right", fill="y")
        self.txt_err.configure(yscrollcommand=sb_err.set)

        self.txt_err.tag_config("err", foreground="#FF4D4D")
        self.txt_err.tag_config("warn", foreground="#FFC000")
        self.txt_err.tag_config("header", foreground="#FFFFFF", font=("Consolas", 9, "bold"))
        self.txt_err.tag_config("info", foreground="#38BDF8")

        # Pie de estado
        footer = tk.Frame(self.root, bg="#0B2545")
        footer.pack(fill="x", padx=6, pady=(0, 4))

        self.status_var = tk.StringVar(value="Pega la ruta con Ctrl+V y presiona Enter o 'Validar'.")
        tk.Label(
            footer, textvariable=self.status_var,
            bg="#0B2545", fg="white", font=("Segoe UI", 8)
        ).pack(side="left")

        tk.Button(
            footer, text="📋 Copiar errores", bg="#334155", fg="white",
            font=("Segoe UI", 8, "bold"), command=self.copy_errors
        ).pack(side="right", padx=3)
        tk.Button(
            footer, text="📄 Exportar reporte", bg="#334155", fg="white",
            font=("Segoe UI", 8, "bold"), command=self.export_report
        ).pack(side="right", padx=3)

    def _bind_shortcuts(self):
        self.path_entry.bind("<Control-v>", self._paste_path)
        self.path_entry.bind("<Control-V>", self._paste_path)
        self.root.after(200, self.path_entry.focus_set)

    def _paste_path(self, _event=None):
        try:
            clip = self.root.clipboard_get()
        except Exception:
            return "break"
        cleaned = self._resolve_path(clip)
        self.path_var.set(cleaned or clip.strip())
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
    # RESOLUCIÓN DE RUTA CON CARACTERES RAROS
    # ---------------------------------------------------------------------
    def _resolve_path(self, raw):
        if not raw:
            return ""
        p = raw.strip().strip('"').strip("'")
        if not p:
            return ""
        p = os.path.normpath(p)
        if os.path.exists(p):
            return p

        # Intentar limpiar # y - al inicio/final de cada segmento
        drive, tail = os.path.splitdrive(p)
        parts = tail.split(os.sep)
        cleaned_parts = []
        for part in parts:
            if not part:
                cleaned_parts.append(part)
                continue
            cp = re.sub(r'^[\s#\-]+', '', part)
            cp = re.sub(r'[\s#\-]+$', '', cp)
            cleaned_parts.append(cp if cp else part)
        p2 = os.path.normpath(drive + os.sep.join(cleaned_parts))
        if os.path.exists(p2):
            return p2

        # Probar quitando # y - de todos los segmentos
        p3 = os.path.normpath(drive + os.sep.join([re.sub(r'[#\-]', '', x) for x in parts]))
        if os.path.exists(p3):
            return p3

        return p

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

        path = self._resolve_path(raw)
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
        if not raw:
            messagebox.showwarning("Atención", "Pega o selecciona primero una carpeta válida para comprimir.")
            return
        path = self._resolve_path(raw)
        if not os.path.isdir(path):
            messagebox.showwarning("Atención", "La ruta debe ser una carpeta válida.")
            return

        opts = self._ask_zip_options(path)
        if not opts:
            return

        if opts["mode"] == "INDIVIDUAL":
            out_dir = filedialog.askdirectory(title="Carpeta destino para los ZIP individuales")
            if not out_dir:
                return
            zip_target = out_dir
        else:
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_name = limpiar_nombre_carpeta(os.path.basename(path)) or "soportes"
            zip_target = filedialog.asksaveasfilename(
                title="Guardar ZIP como...",
                initialdir=os.path.dirname(path) if os.path.dirname(path) else path,
                initialfile=f"{base_name}_{ts}.zip",
                defaultextension=".zip",
                filetypes=[("Archivo ZIP", "*.zip"), ("Todos", "*.*")]
            )
            if not zip_target:
                return

        self.path_var.set(path)
        self.selected_folder = path

        self.set_buttons(False)
        self.is_running = True
        self.status_var.set("Comprimiendo ZIP...")
        threading.Thread(target=self._worker_zip, args=(path, zip_target, opts), daemon=True).start()

    # ---------------------------------------------------------------------
    # DIÁLOGO DE OPCIONES DE COMPRESIÓN
    # ---------------------------------------------------------------------
    def _ask_zip_options(self, path):
        dlg = tk.Toplevel(self.root)
        dlg.title("Opciones de Compresión ZIP")
        dlg.geometry("520x360")
        dlg.minsize(480, 320)
        dlg.configure(bg="#0B2545")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        # Centrar
        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 520) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 360) // 2
        dlg.geometry(f"+{max(0, x)}+{max(0, y)}")

        # Ejemplo de EV y NIT
        ev_ej = extraer_ev_canonico(os.path.basename(path.rstrip("\\/"))) or "EV008584"
        nit = self.nit_var.get().strip() or NIT_DEFECTO

        tk.Label(
            dlg, text="📦 Opciones para comprimir en ZIP",
            bg="#0B2545", fg="white", font=("Segoe UI", 12, "bold")
        ).pack(pady=(12, 4), padx=14, anchor="w")

        tk.Label(
            dlg,
            text="Se limpiarán automáticamente caracteres como #, -, espacios en los nombres\n"
                 "de las carpetas. La estructura de los PDFs se conserva intacta.",
            bg="#0B2545", fg="#A7F3D0", font=("Segoe UI", 8), justify="left"
        ).pack(padx=14, anchor="w", pady=(0, 10))

        # Grupo 1: Nombre de carpeta EV
        frame_names = tk.LabelFrame(
            dlg, text=" Nombre de la carpeta EV dentro del ZIP ",
            bg="#0B2545", fg="#38BDF8", font=("Segoe UI", 9, "bold"),
            bd=1, relief="groove"
        )
        frame_names.pack(fill="x", padx=14, pady=6)

        name_var = tk.StringVar(value="EV")
        rb_style = {
            "bg": "#0B2545", "fg": "white", "selectcolor": "#005A9C",
            "activebackground": "#0B2545", "activeforeground": "white",
            "font": ("Consolas", 9), "anchor": "w"
        }

        tk.Radiobutton(
            frame_names, text=f"EV00000  (ej: {ev_ej})",
            variable=name_var, value="EV", **rb_style
        ).pack(anchor="w", padx=10, pady=2)

        tk.Radiobutton(
            frame_names, text=f"892115010_EV00000  (ej: {nit}_{ev_ej})",
            variable=name_var, value="NIT_EV", **rb_style
        ).pack(anchor="w", padx=10, pady=2)

        tk.Radiobutton(
            frame_names, text="Mantener nombre original de la carpeta",
            variable=name_var, value="ORIGINAL", **rb_style
        ).pack(anchor="w", padx=10, pady=2)

        # Grupo 2: Modo de empaquetado
        frame_mode = tk.LabelFrame(
            dlg, text=" Modo de empaquetado ",
            bg="#0B2545", fg="#38BDF8", font=("Segoe UI", 9, "bold"),
            bd=1, relief="groove"
        )
        frame_mode.pack(fill="x", padx=14, pady=8)

        mode_var = tk.StringVar(value="SINGLE")
        tk.Radiobutton(
            frame_mode, text="Un solo ZIP con todas las carpetas EV",
            variable=mode_var, value="SINGLE", **rb_style
        ).pack(anchor="w", padx=10, pady=2)

        tk.Radiobutton(
            frame_mode, text="Un ZIP individual por cada carpeta EV",
            variable=mode_var, value="INDIVIDUAL", **rb_style
        ).pack(anchor="w", padx=10, pady=2)

        # Botones
        result = {"value": None}

        def accept():
            result["value"] = {
                "name_mode": name_var.get(),
                "mode": mode_var.get(),
            }
            dlg.destroy()

        def cancel():
            result["value"] = None
            dlg.destroy()

        btn_frame = tk.Frame(dlg, bg="#0B2545")
        btn_frame.pack(fill="x", padx=14, pady=(8, 12))

        tk.Button(
            btn_frame, text="✅ Aceptar", bg="#10B981", fg="white",
            font=("Segoe UI", 9, "bold"), padx=14, pady=5,
            command=accept
        ).pack(side="right", padx=4)

        tk.Button(
            btn_frame, text="Cancelar", bg="#334155", fg="white",
            font=("Segoe UI", 9, "bold"), padx=14, pady=5,
            command=cancel
        ).pack(side="right", padx=4)

        self.root.wait_window(dlg)
        return result["value"]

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

    def _worker_zip(self, root_path, zip_target, opts):
        try:
            self._do_zip(root_path, zip_target, opts)
        except Exception as e:
            self.root.after(0, lambda e=e: self._append_err(f"❌ Error al crear ZIP: {e}", "err"))
        finally:
            self.root.after(0, lambda: self._finish())

    def _finish(self):
        self.is_running = False
        self.set_buttons(True)

    # ---------------------------------------------------------------------
    # BÚSQUEDA DE CARPETAS EV (con limpieza de caracteres raros)
    # ---------------------------------------------------------------------
    def _find_ev_folders(self, root_path):
        """
        Devuelve lista de tuplas (ruta_carpeta, ev_canonico).
        """
        base = os.path.basename(root_path.rstrip("\\/"))
        ev_base = extraer_ev_canonico(base)

        if ev_base:
            if self.batch_var.get():
                parent = os.path.dirname(root_path)
                if parent and os.path.isdir(parent):
                    found = self._scan_ev_in(parent, include_self=root_path)
                    if found:
                        return found
            return [(root_path, ev_base)]

        return self._scan_ev_in(root_path)

    def _scan_ev_in(self, root_path, include_self=None):
        evs_map = {}

        if include_self:
            ev = extraer_ev_canonico(os.path.basename(include_self))
            if ev:
                evs_map[include_self] = ev

        for r, dirs, _files in os.walk(root_path):
            for d in dirs:
                ev = extraer_ev_canonico(d)
                if ev:
                    full = os.path.join(r, d)
                    evs_map[full] = ev

        # Ordenar por código EV
        result = [(path, ev) for path, ev in evs_map.items()]
        result.sort(key=lambda x: x[1].upper())
        return result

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
            f"Obligatorio: {mandatory}_{nit}_EVxxxxxx.pdf | Carpetas EV detectadas: {len(ev_folders)}", "info"))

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

        for idx, (folder, ev_canonico) in enumerate(ev_folders, 1):
            orig_name = os.path.basename(folder.rstrip("\\/"))
            self.root.after(0, lambda idx=idx, t=total, fn=ev_canonico: self.status_var.set(
                f"Validando {idx}/{t}: {fn}"))

            res = self._validate_folder(folder, ev_canonico, nit, mandatory)
            res["orig_folder"] = orig_name
            self.results.append(res)
            total_pdfs += res["pdf_count"]

            if res["ok"]:
                ok_count += 1
                sufijo = f" [orig: {orig_name}]" if orig_name.upper() != ev_canonico.upper() else ""
                self.root.after(0, lambda fn=ev_canonico, r=res, m=mandatory, s=sufijo: self._append_ok(
                    f"✔ {fn}{s}  ->  OK ({r['pdf_count']} PDFs, incluye {m})"))
            else:
                bad_count += 1
                for m in res["mismatches"]:
                    mismatch_lines.append(m)
                for e in res["errors"]:
                    other_errors.append(e)

            self.root.after(0, lambda v=idx: self.progress.configure(value=v))

        for e in other_errors:
            self.root.after(0, lambda e=e: self._append_err(e, "err"))

        if mismatch_lines:
            self.root.after(0, lambda: self._append_err("\n" + "=" * 56, "header"))
            self.root.after(0, lambda: self._append_err(" SOPORTE / FACTURA NO COINCIDE CON SUBCARPETA", "header"))
            self.root.after(0, lambda: self._append_err("=" * 56 + "\n", "header"))
            for m in mismatch_lines:
                self.root.after(0, lambda m=m: self._append_err(f"⚠ {m}", "warn"))

        self.root.after(0, lambda: self._append_err(
            f"\n{'=' * 56}\nRESUMEN: {ok_count} OK | {bad_count} con errores | {total_pdfs} PDFs analizados\n{'=' * 56}",
            "header"))
        self.root.after(0, lambda: self.status_var.set(
            f"Finalizado: {ok_count} OK, {bad_count} con errores de {total} carpetas."))

    def _validate_folder(self, folder, ev_canonico, nit, mandatory):
        try:
            files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
        except OSError as e:
            return {
                "folder": ev_canonico, "ok": False, "pdf_count": 0,
                "errors": [f"❌ No se puede leer la subcarpeta '{ev_canonico}': {e}"],
                "mismatches": [], "summary": "Sin acceso"
            }

        pdfs = sorted([f for f in files if f.lower().endswith(".pdf")])
        errors = []
        mismatches = []
        valid_codes = set()
        mandatory_present = False

        if not pdfs:
            errors.append(
                f"❌ La subcarpeta '{ev_canonico}' NO contiene el soporte obligatorio "
                f"{mandatory}_{nit}_{ev_canonico}.pdf (carpeta sin PDFs)"
            )
            return {
                "folder": ev_canonico, "ok": False, "pdf_count": 0,
                "errors": errors, "mismatches": mismatches, "summary": "Sin PDFs"
            }

        for fname in pdfs:
            full = os.path.join(folder, fname)
            stem = os.path.splitext(fname)[0]

            # 1) Integridad PDF
            valid_int, int_errs = self._check_pdf_integrity(full)
            if not valid_int:
                errors.append(
                    f"❌ PDF dañado en '{ev_canonico}': {fname} -> {' | '.join(int_errs)}"
                )

            # 2) Estructura CODIGO_NIT_EVENTO (conserva estructura original)
            parts = stem.split("_")
            if len(parts) != 3:
                errors.append(
                    f"❌ Nombre inválido en '{ev_canonico}': {fname} "
                    f"(debe ser CODIGO_{nit}_{ev_canonico}.pdf)"
                )
                continue

            code = parts[0].upper()
            file_nit = parts[1]
            file_ev = parts[2]

            nit_ok = (file_nit == nit)
            ev_ok = (file_ev.upper() == ev_canonico.upper())
            code_ok = code in CATALOGO

            if not code_ok:
                errors.append(f"❌ Código desconocido '{code}' en '{ev_canonico}': {fname}")

            if not nit_ok:
                errors.append(
                    f"❌ NIT incorrecto en '{ev_canonico}': {fname} "
                    f"(tiene '{file_nit}', debe ser '{nit}')"
                )

            if not ev_ok:
                etiqueta = "FACTURA" if code in CODIGOS_FACTURA else code
                mismatches.append(
                    f"{etiqueta} no coincide con subcarpeta: {file_ev} vs {ev_canonico}"
                )

            if nit_ok and ev_ok and code_ok:
                valid_codes.add(code)
                if code == mandatory:
                    mandatory_present = True

        # 3) Verificar soporte obligatorio
        if not mandatory_present:
            existe_mal = any(f.upper().startswith(mandatory + "_") for f in pdfs)
            if not existe_mal:
                errors.append(
                    f"❌ La subcarpeta '{ev_canonico}' NO contiene el soporte obligatorio "
                    f"{mandatory}_{nit}_{ev_canonico}.pdf"
                )
            else:
                if not any(f"'{ev_canonico}' NO contiene" in e for e in errors):
                    errors.append(
                        f"❌ La subcarpeta '{ev_canonico}' NO tiene un '{mandatory}_{nit}_{ev_canonico}.pdf' válido "
                        f"(revisar nombre/NIT/coincidencia arriba)"
                    )

        ok = (len(errors) == 0 and len(mismatches) == 0)
        return {
            "folder": ev_canonico,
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
        except OSError:
            pass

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
    # COMPRESIÓN ZIP CON OPCIONES Y LIMPIEZA DE CARACTERES
    # ---------------------------------------------------------------------
    def _do_zip(self, root_path, zip_target, opts):
        nit = self.nit_var.get().strip() or NIT_DEFECTO
        ev_folders = self._find_ev_folders(root_path)

        tasks = []  # cada task: dict(new_name, folder, files)

        if not ev_folders:
            # Si no hay carpetas EV, comprimir la carpeta raíz limpiando caracteres raros
            folder = os.path.normpath(root_path)
            orig = os.path.basename(folder) or "soportes"
            new_name = limpiar_nombre_carpeta(orig) or "soportes"
            files = []
            for r, dirs, fns in os.walk(folder):
                rel_dir = os.path.relpath(r, folder)
                for fn in fns:
                    full = os.path.join(r, fn)
                    if rel_dir == ".":
                        rel_clean = ""
                    else:
                        parts = rel_dir.split(os.sep)
                        parts_clean = [limpiar_nombre_carpeta(p) or p for p in parts]
                        rel_clean = os.path.join(*parts_clean)
                    arc_rel = os.path.join(rel_clean, fn) if rel_clean else fn
                    files.append((full, arc_rel))
            tasks.append({"new_name": new_name, "folder": folder, "files": files})
        else:
            for folder, ev_canonico in ev_folders:
                orig_name = os.path.basename(folder.rstrip("\\/"))
                if opts["name_mode"] == "EV":
                    new_name = ev_canonico
                elif opts["name_mode"] == "NIT_EV":
                    new_name = f"{nit}_{ev_canonico}"
                else:
                    new_name = orig_name  # original tal cual

                files = []
                for r, dirs, fns in os.walk(folder):
                    rel_dir = os.path.relpath(r, folder)
                    for fn in fns:
                        full = os.path.join(r, fn)
                        if rel_dir == ".":
                            rel_clean = ""
                        else:
                            parts = rel_dir.split(os.sep)
                            parts_clean = [limpiar_nombre_carpeta(p) or p for p in parts]
                            rel_clean = os.path.join(*parts_clean)
                        arc_rel = os.path.join(rel_clean, fn) if rel_clean else fn
                        files.append((full, arc_rel))
                tasks.append({"new_name": new_name, "folder": folder, "files": files})

        total_files = sum(len(t["files"]) for t in tasks)
        if total_files == 0:
            self.root.after(0, lambda: self._append_err("⚠ No hay archivos para comprimir.", "warn"))
            return

        self.root.after(0, lambda: self.progress.configure(maximum=total_files, value=0))

        if opts["mode"] == "INDIVIDUAL":
            os.makedirs(zip_target, exist_ok=True)
            done_files = 0
            for task in tasks:
                new_name = task["new_name"]
                zip_path = os.path.join(zip_target, f"{new_name}.zip")
                # Evitar sobrescribir si ya existe
                base_zip_path = zip_path
                cont = 1
                while os.path.exists(zip_path):
                    zip_path = os.path.join(zip_target, f"{new_name}_{cont}.zip")
                    cont += 1

                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                    for full, rel in task["files"]:
                        arcname = f"{new_name}/{rel}".replace("\\", "/")
                        zf.write(full, arcname=arcname)
                        done_files += 1
                        self.root.after(0, lambda v=done_files: self.progress.configure(value=v))
                        self.root.after(0, lambda fn=new_name, n=done_files, t=total_files:
                                        self.status_var.set(f"Comprimiendo {fn} ({n}/{t})..."))

                mb = os.path.getsize(zip_path) / (1024 * 1024)
                self.root.after(0, lambda p=zip_path, m=mb: self._append_ok(f"📦 ZIP creado: {p} ({m:.2f} MB)"))

            self.root.after(0, lambda d=zip_target, n=len(tasks):
                            messagebox.showinfo("ZIP creados",
                                                f"Se crearon {n} archivo(s) ZIP en:\n\n{d}"))
            self.root.after(0, lambda: self.status_var.set("ZIP individuales generados con éxito."))

        else:
            done_files = 0
            with zipfile.ZipFile(zip_target, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                for task in tasks:
                    new_name = task["new_name"]
                    for full, rel in task["files"]:
                        arcname = f"{new_name}/{rel}".replace("\\", "/")
                        zf.write(full, arcname=arcname)
                        done_files += 1
                        self.root.after(0, lambda v=done_files: self.progress.configure(value=v))
                        self.root.after(0, lambda fn=new_name, n=done_files, t=total_files:
                                        self.status_var.set(f"Comprimiendo {fn} ({n}/{t})..."))

            mb = os.path.getsize(zip_target) / (1024 * 1024)
            self.root.after(0, lambda: self._append_ok(f"📦 ZIP creado: {zip_target} ({mb:.2f} MB)"))
            self.root.after(0, lambda p=zip_target, m=mb: messagebox.showinfo(
                "ZIP Creado", f"Archivo generado:\n\n{p}\n\nTamaño: {m:.2f} MB"))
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
