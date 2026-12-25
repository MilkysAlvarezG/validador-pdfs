"""
=============================================================================
 VALIDADOR DOCUMENTAL DE SOPORTES PDF - EPS (v6 CORREGIDO)
 - Todos los soportes obligatorios seleccionados son exigidos (lógica AND).
 - Opción: FVS y FEV como factura equivalente (cualquiera de las dos).
 - Reporta en rojo cada soporte obligatorio faltante.
 - Autocorrección segura, renombrado de prefijos, limpieza de - + #, ZIP plano.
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

CATALOGO = OrderedDict([
    ("FVS", "Factura"),
    ("FEV", "Factura de venta (variante)"),
    ("HAU", "Anexo de urgencias (informe inicial de atención de urgencias)"),
    ("PDE", "Autorizaciones / Anexos / Correos / Doc. identidad / Remisiones"),
    ("HEV", "Evolución / Historia clínica"),
    ("EPI", "Epicrisis"),
    ("HAM", "Hoja de medicamentos y balance de líquidos"),
    ("PDX", "Resultados, procedimientos de apoyo diag. / laboratorios"),
    ("DQX", "Informe quirúrgico"),
    ("RAN", "Informe anestésico"),
    ("CRC", "Comprobante de recibido del usuario (doc firmado)"),
    ("OPF", "Orden médica / tirilla de vacunas"),
    ("TAP", "Traslado"),
    ("TNA", "Traslado asistencial"),
    ("FMO", "Factura de materiales de osteosíntesis del proveedor"),
    ("FAT", "Factura de SOAT"),
])

CODIGOS_FACTURA = {"FVS", "FEV", "FAT"}
NIT_DEFECTO = "892115010"


def extraer_ev_canonico(nombre):
    if not nombre:
        return None
    m = re.search(r"EV[\s\-_#\+]*(\d+)", nombre, re.IGNORECASE)
    if m:
        return "EV" + m.group(1)
    return None


def limpiar_nombre_carpeta(nombre):
    if not nombre:
        return ""
    limpio = re.sub(r"[^A-Za-z0-9_.]", "", nombre)
    return limpio or nombre


class ValidadorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Validador de Soportes PDF - EPS")
        self.root.geometry("1120x680")
        self.root.minsize(760, 510)
        self.root.configure(bg="#0B2545")

        self.is_running = False
        self.selected_folder = ""
        self.results = []
        self.mandatory_set = {"FVS"}
        self.factura_equiv_var = tk.BooleanVar(value=False)

        self._build_ui()
        self._bind_shortcuts()

    def _build_ui(self):
        top = tk.Frame(self.root, bg="#005A9C", pady=4)
        top.pack(fill="x")

        # Fila 1
        row1 = tk.Frame(top, bg="#005A9C")
        row1.pack(fill="x", padx=8, pady=(1, 3))

        tk.Label(row1, text="Carpeta:", bg="#005A9C", fg="white",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        self.path_var = tk.StringVar()
        self.path_entry = tk.Entry(
            row1, textvariable=self.path_var,
            font=("Consolas", 10), bg="#F0F4F8", fg="#000000",
            insertbackground="#000000", relief="solid", bd=1
        )
        self.path_entry.pack(side="left", fill="x", expand=True, padx=(0, 6), ipady=3)
        self.path_entry.bind("<Return>", lambda _e: self.run_validate())

        btn_style = {"font": ("Segoe UI", 8, "bold"), "relief": "raised",
                     "bd": 1, "padx": 6, "pady": 3}

        tk.Button(row1, text="📂 Examinar", bg="#E2E8F0", fg="#000000",
                  command=self.browse_folder, **btn_style).pack(side="left", padx=2)

        self.btn_validate = tk.Button(
            row1, text="🔍 Validar", bg="#10B981", fg="white",
            activebackground="#059669", activeforeground="white",
            command=self.run_validate, **btn_style
        )
        self.btn_validate.pack(side="left", padx=2)

        self.btn_correct = tk.Button(
            row1, text="🛠 Corregir", bg="#F59E0B", fg="#000000",
            activebackground="#D97706", activeforeground="#000000",
            command=self.run_correct_all, **btn_style
        )
        self.btn_correct.pack(side="left", padx=2)

        self.btn_rename = tk.Button(
            row1, text="🔄 Renombrar código", bg="#EAB308", fg="#000000",
            activebackground="#CA8A04", activeforeground="#000000",
            command=self.open_rename_dialog, **btn_style
        )
        self.btn_rename.pack(side="left", padx=2)

        self.btn_zip = tk.Button(
            row1, text="📦 ZIP", bg="#2563EB", fg="white",
            activebackground="#1D4ED8", activeforeground="white",
            command=self.run_zip, **btn_style
        )
        self.btn_zip.pack(side="left", padx=2)

        # Fila 2
        row2 = tk.Frame(top, bg="#005A9C")
        row2.pack(fill="x", padx=8, pady=(0, 2))

        tk.Label(row2, text="Obligatorios (TODOS):", bg="#005A9C", fg="white",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        self.btn_mandatory = tk.Button(
            row2, text="FVS ▼", bg="#F0F4F8", fg="#000000",
            font=("Consolas", 9, "bold"), relief="solid", bd=1,
            padx=8, pady=2, command=self.open_mandatory_selector
        )
        self.btn_mandatory.pack(side="left", padx=(0, 10))

        tk.Label(row2, text="NIT:", bg="#005A9C", fg="white",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        self.nit_var = tk.StringVar(value=NIT_DEFECTO)
        tk.Entry(row2, textvariable=self.nit_var, width=11,
                 font=("Consolas", 9, "bold"), bg="#F0F4F8", fg="#000000"
                 ).pack(side="left", padx=(0, 8), ipady=1)

        self.autofix_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            row2, text="☑ Corregir nombres al validar", variable=self.autofix_var,
            bg="#005A9C", fg="#FDE68A", activebackground="#005A9C",
            activeforeground="white", selectcolor="#005A9C",
            font=("Segoe UI", 8, "bold")
        ).pack(side="left", padx=(0, 6))

        self.batch_var = tk.BooleanVar(value=True)
        tk.Checkbutton(
            row2, text="Todas las EV hermanas", variable=self.batch_var,
            bg="#005A9C", fg="white", activebackground="#005A9C",
            activeforeground="white", selectcolor="#005A9C",
            font=("Segoe UI", 8)
        ).pack(side="left", padx=(0, 6))

        self.engine_lbl = tk.Label(
            row2, text=f"PDF: {(PDF_ENGINE or 'NO').upper()}",
            bg="#005A9C", fg="#A7F3D0", font=("Segoe UI", 8, "bold")
        )
        self.engine_lbl.pack(side="right")

        # Fila 3: ZIP
        row3 = tk.Frame(top, bg="#005A9C")
        row3.pack(fill="x", padx=8, pady=(0, 2))

        tk.Label(row3, text="Nombre en ZIP:", bg="#005A9C", fg="white",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        self.zip_name_display = tk.StringVar(value="892115010_EV00000")
        self.combo_zip_name = ttk.Combobox(
            row3, textvariable=self.zip_name_display,
            values=["892115010_EV00000", "EV00000"],
            width=19, state="readonly", font=("Consolas", 9)
        )
        self.combo_zip_name.pack(side="left", padx=(0, 12))

        tk.Label(row3, text="Modo ZIP:", bg="#005A9C", fg="white",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        self.zip_mode_display = tk.StringVar(value="Un ZIP por cada EV")
        self.combo_zip_mode = ttk.Combobox(
            row3, textvariable=self.zip_mode_display,
            values=["Un ZIP por cada EV", "Un solo ZIP"],
            width=18, state="readonly", font=("Segoe UI", 9)
        )
        self.combo_zip_mode.pack(side="left", padx=(0, 10))

        tk.Label(row3, text="(Un ZIP por EV: PDFs directos en raíz)",
                 bg="#005A9C", fg="#BAE6FD", font=("Segoe UI", 8)).pack(side="right")

        # Progreso
        prog_frame = tk.Frame(self.root, bg="#0B2545")
        prog_frame.pack(fill="x")
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill="x", padx=2, pady=1)

        # Paneles
        main = tk.PanedWindow(self.root, orient="horizontal", bg="#0B2545",
                              sashwidth=4, sashrelief="raised", bd=2)
        main.pack(fill="both", expand=True, padx=4, pady=(1, 3))

        left_frame = tk.LabelFrame(
            main, text=" ✅ SOPORTES CORRECTOS / PROCESO OK ",
            bg="#000000", fg="#34D399", font=("Segoe UI", 9, "bold"),
            bd=2, relief="groove"
        )
        main.add(left_frame, minsize=220)
        left_frame.pack_propagate(False)

        self.txt_ok = tk.Text(left_frame, bg="#000000", fg="#00FF66",
                              font=("Consolas", 9), wrap="word", state="disabled",
                              insertbackground="white", padx=6, pady=4, bd=0)
        self.txt_ok.pack(side="left", fill="both", expand=True)
        sb_ok = ttk.Scrollbar(left_frame, command=self.txt_ok.yview)
        sb_ok.pack(side="right", fill="y")
        self.txt_ok.configure(yscrollcommand=sb_ok.set)

        right_frame = tk.LabelFrame(
            main, text=" ❌ ERRORES Y ADVERTENCIAS ",
            bg="#000000", fg="#F87171", font=("Segoe UI", 9, "bold"),
            bd=2, relief="groove"
        )
        main.add(right_frame, minsize=260)
        right_frame.pack_propagate(False)

        self.txt_err = tk.Text(right_frame, bg="#000000", fg="#FF4D4D",
                               font=("Consolas", 9), wrap="word", state="disabled",
                               insertbackground="white", padx=6, pady=4, bd=0)
        self.txt_err.pack(side="left", fill="both", expand=True)
        sb_err = ttk.Scrollbar(right_frame, command=self.txt_err.yview)
        sb_err.pack(side="right", fill="y")
        self.txt_err.configure(yscrollcommand=sb_err.set)

        self.txt_err.tag_config("err", foreground="#FF4D4D")
        self.txt_err.tag_config("warn", foreground="#FFC000")
        self.txt_err.tag_config("header", foreground="#FFFFFF", font=("Consolas", 9, "bold"))
        self.txt_err.tag_config("info", foreground="#38BDF8")

        # Pie
        footer = tk.Frame(self.root, bg="#0B2545")
        footer.pack(fill="x", padx=6, pady=(0, 4))

        self.status_var = tk.StringVar(value="Pega la ruta con Ctrl+V y presiona Enter o 'Validar'.")
        tk.Label(footer, textvariable=self.status_var, bg="#0B2545",
                 fg="white", font=("Segoe UI", 8)).pack(side="left")

        tk.Button(footer, text="📋 Copiar errores", bg="#334155", fg="white",
                  font=("Segoe UI", 8, "bold"), command=self.copy_errors
                  ).pack(side="right", padx=3)
        tk.Button(footer, text="📄 Exportar reporte", bg="#334155", fg="white",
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
    # SELECTOR DE OBLIGATORIOS (TODOS)
    # ---------------------------------------------------------------------
    def open_mandatory_selector(self):
        if self.is_running:
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("Soportes obligatorios (TODOS deben estar)")
        dlg.geometry("500x540")
        dlg.configure(bg="#0B2545")
        dlg.transient(self.root)
        dlg.grab_set()

        tk.Label(dlg, text="Marque TODOS los soportes obligatorios:",
                 bg="#0B2545", fg="white", font=("Segoe UI", 10, "bold")
                 ).pack(pady=(10, 2), padx=12, anchor="w")

        tk.Label(dlg, text="Si una carpeta no tiene TODOS los marcados, saldrá con error indicando cuál falta.",
                 bg="#0B2545", fg="#BAE6FD", font=("Segoe UI", 8),
                 wraplength=470, justify="left"
                 ).pack(padx=12, anchor="w", pady=(0, 4))

        # Equivalencia FVS/FEV
        equiv_btn = tk.Checkbutton(
            dlg, text="☐ Tratar FVS y FEV como factura equivalente (basta una de las dos)",
            variable=self.factura_equiv_var,
            bg="#0B2545", fg="#FDE68A", activebackground="#0B2545",
            activeforeground="white", selectcolor="#0B2545",
            font=("Segoe UI", 8, "bold"), anchor="w"
        )
        equiv_btn.pack(fill="x", padx=12, pady=(4, 6))

        canvas_frame = tk.Frame(dlg, bg="#000000", bd=1, relief="solid")
        canvas_frame.pack(fill="both", expand=True, padx=12, pady=4)

        canvas = tk.Canvas(canvas_frame, bg="#000000", highlightthickness=0)
        sb = ttk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg="#000000")
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        vars_map = {}
        for code, desc in CATALOGO.items():
            v = tk.BooleanVar(value=(code in self.mandatory_set))
            vars_map[code] = v
            tk.Checkbutton(
                inner, text=f"{code}  —  {desc}", variable=v,
                bg="#000000", fg="#00FF66", selectcolor="#005A9C",
                activebackground="#000000", activeforeground="#FFFFFF",
                font=("Consolas", 9), anchor="w"
            ).pack(fill="x", padx=8, pady=2)

        def apply():
            selected = {c for c, v in vars_map.items() if v.get()}
            if not selected:
                messagebox.showwarning("Aviso", "Debe marcar al menos un soporte obligatorio.", parent=dlg)
                return
            self.mandatory_set = selected
            self._update_mandatory_button()
            dlg.destroy()

        btn_row = tk.Frame(dlg, bg="#0B2545")
        btn_row.pack(fill="x", padx=12, pady=(6, 10))
        tk.Button(btn_row, text="✅ Aplicar", bg="#10B981", fg="white",
                  font=("Segoe UI", 9, "bold"), padx=14, pady=5,
                  command=apply).pack(side="right", padx=3)
        tk.Button(btn_row, text="Cancelar", bg="#334155", fg="white",
                  font=("Segoe UI", 9, "bold"), padx=14, pady=5,
                  command=dlg.destroy).pack(side="right", padx=3)

    def _update_mandatory_button(self):
        ordered = [c for c in CATALOGO.keys() if c in self.mandatory_set]
        txt = ", ".join(ordered[:3]) + (f" +{len(ordered)-3}" if len(ordered) > 3 else "")
        if self.factura_equiv_var.get() and ({"FVS", "FEV"} & self.mandatory_set):
            txt += " (FVS/FEV eq.)"
        self.btn_mandatory.configure(text=f"{txt} ▼")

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
        if txt:
            self.root.clipboard_clear()
            self.root.clipboard_append(txt)
            messagebox.showinfo("Copiado", "Errores copiados al portapapeles.")

    def set_buttons(self, enabled):
        st = "normal" if enabled else "disabled"
        self.btn_validate.configure(state=st)
        self.btn_zip.configure(state=st)
        self.btn_rename.configure(state=st)
        self.btn_correct.configure(state=st)
        self.btn_mandatory.configure(state=st)
        self.combo_zip_name.configure(state="readonly" if enabled else "disabled")
        self.combo_zip_mode.configure(state="readonly" if enabled else "disabled")

    def _resolve_path(self, raw):
        if not raw:
            return ""
        p = os.path.normpath(raw.strip().strip('"').strip("'"))
        if os.path.exists(p):
            return p
        drive, tail = os.path.splitdrive(p)
        parts = tail.split(os.sep)
        cleaned = []
        for part in parts:
            cp = re.sub(r'^[\s#\-\+]+|[\s#\-\+]+$', '', part)
            cleaned.append(cp if cp else part)
        p2 = os.path.normpath(drive + os.sep.join(cleaned))
        if os.path.exists(p2):
            return p2
        p3 = os.path.normpath(drive + os.sep.join([re.sub(r'[#\-\+]', '', x) for x in parts]))
        if os.path.exists(p3):
            return p3
        p4_parts = []
        for x in parts:
            ev = extraer_ev_canonico(x)
            p4_parts.append(ev if ev else x)
        p4 = os.path.normpath(drive + os.sep.join(p4_parts))
        if os.path.exists(p4):
            return p4
        return p

    def browse_folder(self):
        if self.is_running:
            return
        folder = filedialog.askdirectory(title="Seleccione carpeta EV o Contabilidad")
        if folder:
            self.path_var.set(os.path.normpath(folder))

    # ---------------------------------------------------------------------
    # DIÁLOGO RENOMBRAR PREFIJO
    # ---------------------------------------------------------------------
    def open_rename_dialog(self):
        if self.is_running:
            return
        path = self._resolve_path(self.path_var.get())
        if not path or not os.path.isdir(path):
            messagebox.showwarning("Atención", "Pega o selecciona primero una carpeta válida.")
            return
        self.path_var.set(path)
        self.selected_folder = path

        dlg = tk.Toplevel(self.root)
        dlg.title("Renombrar prefijo en todas las carpetas EV")
        dlg.geometry("520x390")
        dlg.configure(bg="#0B2545")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)

        dlg.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 520) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 390) // 2
        dlg.geometry(f"+{max(0, x)}+{max(0, y)}")

        tk.Label(dlg, text="🔄 Renombrar prefijo de PDF en TODAS las EV",
                 bg="#0B2545", fg="white", font=("Segoe UI", 11, "bold")
                 ).pack(pady=(12, 4), padx=14, anchor="w")

        tk.Label(dlg, text=f"Ruta: {path}",
                 bg="#0B2545", fg="#94A3B8", font=("Consolas", 8),
                 wraplength=490, justify="left").pack(padx=14, anchor="w", pady=(0, 8))

        f1 = tk.Frame(dlg, bg="#0B2545")
        f1.pack(fill="x", padx=14, pady=4)
        tk.Label(f1, text="Prefijo actual:", bg="#0B2545", fg="white",
                 font=("Segoe UI", 9, "bold"), width=16, anchor="w").pack(side="left")
        old_var = tk.StringVar(value="FVS")
        cb_old = ttk.Combobox(
            f1, textvariable=old_var, values=list(CATALOGO.keys()),
            width=18, font=("Consolas", 10, "bold"), state="normal"
        )
        cb_old.pack(side="left", padx=4)

        f2 = tk.Frame(dlg, bg="#0B2545")
        f2.pack(fill="x", padx=14, pady=4)
        tk.Label(f2, text="Nuevo prefijo:", bg="#0B2545", fg="white",
                 font=("Segoe UI", 9, "bold"), width=16, anchor="w").pack(side="left")
        new_var = tk.StringVar(value="FEV")
        cb_new = ttk.Combobox(
            f2, textvariable=new_var, values=list(CATALOGO.keys()),
            width=18, font=("Consolas", 10, "bold"), state="normal"
        )
        cb_new.pack(side="left", padx=4)

        preview_var = tk.StringVar()
        tk.Label(dlg, textvariable=preview_var, bg="#000000", fg="#00FF66",
                 font=("Consolas", 9), justify="left", anchor="w",
                 padx=8, pady=6, wraplength=480).pack(fill="x", padx=14, pady=(8, 4))

        def update_preview(*_args):
            o = old_var.get().strip().upper().replace("_", "")
            n = new_var.get().strip().upper().replace("_", "")
            if not o or not n:
                preview_var.set("Escriba prefijo actual y nuevo prefijo.")
                return
            ejemplo = f"{o}_{NIT_DEFECTO}_EV657357.pdf  →  {n}_{NIT_DEFECTO}_EV657357.pdf"
            aviso = ""
            if n not in CATALOGO:
                aviso = "\n⚠ El nuevo prefijo no está en el catálogo oficial."
            preview_var.set(f"Ejemplo:\n   {ejemplo}{aviso}")

        cb_old.bind("<<ComboboxSelected>>", update_preview)
        cb_new.bind("<<ComboboxSelected>>", update_preview)
        cb_old.bind("<KeyRelease>", update_preview)
        cb_new.bind("<KeyRelease>", update_preview)
        update_preview()

        result = {"ok": False}

        def apply():
            o = old_var.get().strip().upper().replace("_", "")
            n = new_var.get().strip().upper().replace("_", "")
            if not o or not n:
                messagebox.showwarning("Aviso", "Debe indicar prefijo actual y nuevo prefijo.", parent=dlg)
                return
            if o == n:
                messagebox.showwarning("Aviso", "El prefijo actual y el nuevo son iguales.", parent=dlg)
                return
            if not re.match(r"^[A-Z0-9]+$", n):
                messagebox.showwarning("Aviso", "El nuevo prefijo solo debe tener letras/números.", parent=dlg)
                return
            result["old"] = o
            result["new"] = n
            result["ok"] = True
            dlg.destroy()

        btn_row = tk.Frame(dlg, bg="#0B2545")
        btn_row.pack(fill="x", padx=14, pady=(8, 12))
        tk.Button(btn_row, text="✅ Renombrar en todas las EV", bg="#F59E0B", fg="#000000",
                  font=("Segoe UI", 9, "bold"), padx=12, pady=5,
                  command=apply).pack(side="right", padx=3)
        tk.Button(btn_row, text="Cancelar", bg="#334155", fg="white",
                  font=("Segoe UI", 9, "bold"), padx=14, pady=5,
                  command=dlg.destroy).pack(side="right", padx=3)

        self.root.wait_window(dlg)
        if result.get("ok"):
            old_p, new_p = result["old"], result["new"]
            if messagebox.askyesno(
                "Confirmar renombrado masivo",
                f"Se cambiarán todos los archivos que empiecen por '{old_p}_' a '{new_p}_'\n"
                f"en todas las carpetas EV de la ruta seleccionada.\n\n¿Desea continuar?"
            ):
                self.run_custom_rename(old_p, new_p, path)

    def run_custom_rename(self, old_prefix, new_prefix, path):
        if self.is_running:
            return
        self._clear_panels()
        self.progress["value"] = 0
        self.set_buttons(False)
        self.is_running = True
        self.status_var.set(f"Renombrando {old_prefix}_ → {new_prefix}_...")
        threading.Thread(
            target=self._worker_rename_prefix,
            args=(path, old_prefix, new_prefix),
            daemon=True
        ).start()

    def _worker_rename_prefix(self, root_path, old_prefix, new_prefix):
        try:
            self._do_rename_prefix(root_path, old_prefix, new_prefix)
        except Exception as e:
            self.root.after(0, lambda e=e: self._append_err(f"❌ Error renombrando: {e}", "err"))
        finally:
            self.root.after(0, lambda: self._finish())

    def _do_rename_prefix(self, root_path, old_prefix, new_prefix):
        ev_folders = self._find_ev_folders(root_path)
        if not ev_folders:
            self.root.after(0, lambda: self._append_err(
                f"❌ No se encontraron carpetas EV dentro de: {root_path}", "err"))
            return

        total = len(ev_folders)
        self.root.after(0, lambda: self.progress.configure(maximum=total, value=0))

        prefix_match = old_prefix.upper() + "_"
        renombrados = 0
        omitidos = 0
        no_encontrados = 0

        for idx, (folder, ev_canonico) in enumerate(ev_folders, 1):
            try:
                files = sorted([f for f in os.listdir(folder)
                                if f.lower().endswith(".pdf")])
            except OSError as e:
                omitidos += 1
                self.root.after(0, lambda fn=ev_canonico, e=e:
                                self._append_err(f"❌ Sin acceso a '{fn}': {e}", "err"))
                continue

            matches = [f for f in files if f.upper().startswith(prefix_match)]
            if not matches:
                no_encontrados += 1
            else:
                for fname in matches:
                    rest = fname[len(old_prefix):]
                    new_name = new_prefix + rest
                    old_p = os.path.join(folder, fname)
                    new_p = os.path.join(folder, new_name)

                    same_ci = os.path.normcase(old_p) == os.path.normcase(new_p)
                    if not same_ci and os.path.exists(new_p):
                        omitidos += 1
                        self.root.after(0, lambda fn=ev_canonico, o=fname, n=new_name:
                                        self._append_err(
                                            f"⚠ Omitido en {fn}: ya existe {n} (no se reemplazó {o})", "warn"))
                        continue
                    try:
                        if same_ci:
                            if fname == new_name:
                                continue
                            tmp = os.path.join(folder, f"__tmp_{os.getpid()}__.tmp")
                            os.rename(old_p, tmp)
                            os.rename(tmp, new_p)
                        else:
                            os.rename(old_p, new_p)
                        renombrados += 1
                        self.root.after(0, lambda fn=ev_canonico, o=fname, n=new_name:
                                        self._append_ok(f"🔄 {fn}: {o}  →  {n}"))
                    except Exception as e:
                        omitidos += 1
                        self.root.after(0, lambda fn=ev_canonico, o=fname, e=e:
                                        self._append_err(f"❌ No se pudo renombrar {fn}/{o}: {e}", "err"))

            self.root.after(0, lambda v=idx: self.progress.configure(value=v))

        if self.mandatory_set == {old_prefix} and new_prefix in CATALOGO and renombrados > 0:
            self.mandatory_set = {new_prefix}
            self.root.after(0, self._update_mandatory_button)

        self.root.after(0, lambda: self._append_err(
            f"\n{'=' * 56}\nRENOMBRADO {old_prefix}→{new_prefix}: {renombrados} hecho(s) | "
            f"{omitidos} omitido(s) | {no_encontrados} carpeta(s) sin {old_prefix}\n{'=' * 56}",
            "header"))
        self.root.after(0, lambda: messagebox.showinfo(
            f"Renombrar {old_prefix} → {new_prefix}",
            f"Renombrados: {renombrados}\nOmitidos/conflictos: {omitidos}\n"
            f"Carpetas sin {old_prefix}: {no_encontrados}"))
        self.root.after(0, lambda: self.status_var.set(
            f"Renombrado {old_prefix}→{new_prefix} terminado: {renombrados} archivo(s)."))

    # ---------------------------------------------------------------------
    # DISPARADORES
    # ---------------------------------------------------------------------
    def run_validate(self):
        if self.is_running:
            return
        path = self._resolve_path(self.path_var.get())
        if not path or not os.path.isdir(path):
            messagebox.showwarning("Atención", "Pega o selecciona una carpeta válida.")
            return
        if PDF_ENGINE is None:
            messagebox.showerror("Error", "Falta librería pypdf.")
            return
        if not self.mandatory_set:
            messagebox.showwarning("Atención", "Seleccione al menos un obligatorio.")
            return

        self.path_var.set(path)
        self.selected_folder = path
        self._clear_panels()
        self.results.clear()
        self.progress["value"] = 0
        self.set_buttons(False)
        self.is_running = True
        do_fix = bool(self.autofix_var.get())
        self.status_var.set("Validando y corrigiendo nombres..." if do_fix else "Validando...")
        threading.Thread(target=self._worker_validate, args=(path, do_fix), daemon=True).start()

    def run_correct_all(self):
        if self.is_running:
            return
        path = self._resolve_path(self.path_var.get())
        if not path or not os.path.isdir(path):
            messagebox.showwarning("Atención", "Pega o selecciona primero una carpeta válida.")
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
        self.status_var.set("Corrigiendo nombres automáticamente...")
        threading.Thread(target=self._worker_validate, args=(path, True), daemon=True).start()

    def run_zip(self):
        if self.is_running:
            return
        path = self._resolve_path(self.path_var.get())
        if not path or not os.path.isdir(path):
            messagebox.showwarning("Atención", "Pega o selecciona primero la carpeta raíz.")
            return
        opts = {
            "name_mode": "NIT_EV" if self.zip_name_display.get().startswith("892") else "EV",
            "mode": "SINGLE" if self.zip_mode_display.get() == "Un solo ZIP" else "INDIVIDUAL",
        }
        self.path_var.set(path)
        self.selected_folder = path
        self.set_buttons(False)
        self.is_running = True
        self.status_var.set("Comprimiendo ZIP...")
        threading.Thread(target=self._worker_zip, args=(path, opts), daemon=True).start()

    def _worker_validate(self, root_path, do_autofix):
        try:
            if do_autofix:
                fixed, conflicts = self._autofix_names(root_path)
                for ev, old, new in fixed:
                    self.root.after(0, lambda e=ev, o=old, n=new:
                                    self._append_ok(f"🛠 {e}: {o}  →  {n}"))
                for ev, old, reason in conflicts:
                    self.root.after(0, lambda e=ev, o=old, r=reason:
                                    self._append_err(f"⚠ No se corrigió {e}/{o}: {r}", "warn"))
            self._do_validate(root_path)
        except Exception as e:
            self.root.after(0, lambda e=e: self._append_err(f"❌ Error: {e}", "err"))
        finally:
            self.root.after(0, lambda: self._finish())

    def _worker_zip(self, root_path, opts):
        try:
            self._do_zip(root_path, opts)
        except Exception as e:
            self.root.after(0, lambda e=e: self._append_err(f"❌ Error ZIP: {e}", "err"))
        finally:
            self.root.after(0, lambda: self._finish())

    def _finish(self):
        self.is_running = False
        self.set_buttons(True)

    def _find_ev_folders(self, root_path):
        ev_base = extraer_ev_canonico(os.path.basename(root_path.rstrip("\\/")))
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
                    evs_map[os.path.join(r, d)] = ev
        return sorted([(p, ev) for p, ev in evs_map.items()], key=lambda x: x[1].upper())

    # ---------------------------------------------------------------------
    # AUTOCORRECCIÓN SEGURA
    # ---------------------------------------------------------------------
    def _autofix_names(self, root_path):
        ev_folders = self._find_ev_folders(root_path)
        nit = self.nit_var.get().strip() or NIT_DEFECTO
        fixed = []
        conflicts = []

        for folder, ev_canonico in ev_folders:
            try:
                files = sorted([f for f in os.listdir(folder)
                                if f.lower().endswith(".pdf") and
                                os.path.isfile(os.path.join(folder, f))])
            except OSError as e:
                conflicts.append((ev_canonico, "*", f"Sin acceso: {e}"))
                continue

            for fname in files:
                stem, _ext = os.path.splitext(fname)
                parts = stem.split("_")
                if len(parts) != 3:
                    continue

                code_raw, file_nit, file_ev = parts[0], parts[1], parts[2]
                code = code_raw.upper()
                if code not in CATALOGO:
                    continue

                nit_ok = (file_nit == nit)
                nit_fixable = nit_ok or (
                    file_nit.isdigit() and nit.isdigit() and
                    (nit.startswith(file_nit) or file_nit.startswith(nit))
                )

                ev_ok = (file_ev == ev_canonico)
                ev_fixable = ev_ok or (
                    file_ev.upper().startswith(ev_canonico.upper()) and
                    len(ev_canonico) >= 6
                )

                if not ev_fixable or not nit_fixable:
                    continue

                target_name = f"{code}_{nit}_{ev_canonico}.pdf"
                if fname == target_name:
                    continue

                old_p = os.path.join(folder, fname)
                new_p = os.path.join(folder, target_name)

                try:
                    if os.path.normcase(old_p) == os.path.normcase(new_p):
                        tmp = os.path.join(folder, f"__tmp_{os.getpid()}__.tmp")
                        os.rename(old_p, tmp)
                        os.rename(tmp, new_p)
                        fixed.append((ev_canonico, fname, target_name))
                    else:
                        if os.path.exists(new_p):
                            conflicts.append((ev_canonico, fname, f"ya existe {target_name}"))
                            continue
                        os.rename(old_p, new_p)
                        fixed.append((ev_canonico, fname, target_name))
                except Exception as e:
                    conflicts.append((ev_canonico, fname, str(e)))

        return fixed, conflicts

    # ---------------------------------------------------------------------
    # VALIDACIÓN ESTRICTA (TODOS LOS OBLIGATORIOS)
    # ---------------------------------------------------------------------
    def _do_validate(self, root_path):
        nit = self.nit_var.get().strip()
        mandatory_set = set(self.mandatory_set)
        factura_equiv = bool(self.factura_equiv_var.get())
        ev_folders = self._find_ev_folders(root_path)

        mand_txt = ", ".join([c for c in CATALOGO.keys() if c in mandatory_set])
        if factura_equiv and ({"FVS", "FEV"} & mandatory_set):
            mand_txt += " (FVS/FEV equivalentes)"

        self.root.after(0, lambda: self._append_err(f"Ruta analizada: {root_path}", "info"))
        self.root.after(0, lambda: self._append_err(
            f"Obligatorios (TODOS): {mand_txt} | NIT: {nit} | Carpetas EV: {len(ev_folders)}", "info"))

        if not ev_folders:
            self.root.after(0, lambda: self._append_err(
                f"❌ No se encontraron subcarpetas EV dentro de: {root_path}", "err"))
            return

        total = len(ev_folders)
        self.root.after(0, lambda: self.progress.configure(maximum=total, value=0))
        ok_count = bad_count = total_pdfs = 0
        mismatch_lines, other_errors = [], []

        for idx, (folder, ev_canonico) in enumerate(ev_folders, 1):
            self.root.after(0, lambda idx=idx, t=total, fn=ev_canonico:
                            self.status_var.set(f"Validando {idx}/{t}: {fn}"))
            res = self._validate_folder(folder, ev_canonico, nit, mandatory_set, factura_equiv)
            self.results.append(res)
            total_pdfs += res["pdf_count"]

            if res["ok"]:
                ok_count += 1
                matched = ", ".join(res.get("matched_mandatory", []))
                self.root.after(0, lambda fn=ev_canonico, r=res, m=matched: self._append_ok(
                    f"✔ {fn} -> OK ({r['pdf_count']} PDFs | Obligatorios OK: {m})"))
            else:
                bad_count += 1
                mismatch_lines.extend(res["mismatches"])
                other_errors.extend(res["errors"])

            self.root.after(0, lambda v=idx: self.progress.configure(value=v))

        for e in other_errors:
            self.root.after(0, lambda e=e: self._append_err(e, "err"))

        if mismatch_lines:
            self.root.after(0, lambda: self._append_err("\n" + "=" * 56, "header"))
            self.root.after(0, lambda: self._append_err(" SOPORTE / EVENTO NO COINCIDE", "header"))
            self.root.after(0, lambda: self._append_err("=" * 56 + "\n", "header"))
            for m in mismatch_lines:
                self.root.after(0, lambda m=m: self._append_err(f"⚠ {m}", "warn"))

        self.root.after(0, lambda: self._append_err(
            f"\n{'=' * 56}\nRESUMEN: {ok_count} OK | {bad_count} con errores | {total_pdfs} PDFs\n{'=' * 56}",
            "header"))
        self.root.after(0, lambda: self.status_var.set(
            f"Finalizado: {ok_count} OK, {bad_count} con errores de {total} carpetas."))

    def _validate_folder(self, folder, ev_canonico, nit, mandatory_set, factura_equiv):
        try:
            files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
        except OSError as e:
            return {"folder": ev_canonico, "ok": False, "pdf_count": 0,
                    "errors": [f"❌ Sin acceso a '{ev_canonico}': {e}"],
                    "mismatches": [], "matched_mandatory": [], "summary": "Sin acceso"}

        pdfs = sorted([f for f in files if f.lower().endswith(".pdf")])
        errors, mismatches = [], []
        valid_codes = set()

        if not pdfs:
            # Reportar todos los obligatorios faltantes
            for req in sorted(mandatory_set):
                if factura_equiv and req in ("FVS", "FEV"):
                    errors.append(f"❌ La subcarpeta '{ev_canonico}' NO contiene factura obligatoria "
                                  f"(FVS o FEV): ej. FVS_{nit}_{ev_canonico}.pdf (sin PDFs)")
                    break
                else:
                    errors.append(f"❌ La subcarpeta '{ev_canonico}' NO contiene el soporte obligatorio: "
                                  f"{req}_{nit}_{ev_canonico}.pdf (carpeta sin PDFs)")
            return {"folder": ev_canonico, "ok": False, "pdf_count": 0,
                    "errors": errors, "mismatches": [], "matched_mandatory": [], "summary": "Sin PDFs"}

        for fname in pdfs:
            full = os.path.join(folder, fname)
            stem = os.path.splitext(fname)[0]

            valid_int, int_errs = self._check_pdf_integrity(full)
            if not valid_int:
                errors.append(f"❌ PDF dañado en '{ev_canonico}': {fname} -> {' | '.join(int_errs)}")

            parts = stem.split("_")
            if len(parts) != 3:
                errors.append(f"❌ Nombre inválido en '{ev_canonico}': {fname} "
                              f"(debe ser CODIGO_{nit}_{ev_canonico}.pdf)")
                continue

            code_raw, file_nit, file_ev = parts[0], parts[1], parts[2]
            code = code_raw.upper()
            code_ok = (code_raw == code) and (code in CATALOGO)
            nit_ok = (file_nit == nit)
            ev_ok = (file_ev == ev_canonico)

            if not code_ok:
                if code in CATALOGO:
                    errors.append(f"❌ Código debe ir en mayúsculas exactas en '{ev_canonico}': {fname} "
                                  f"(tiene '{code_raw}', debe ser '{code}')")
                else:
                    errors.append(f"❌ Código desconocido '{code_raw}' en '{ev_canonico}': {fname}")

            if not nit_ok:
                errors.append(f"❌ NIT incorrecto en '{ev_canonico}': {fname} "
                              f"(tiene '{file_nit}', debe ser '{nit}')")

            if not ev_ok:
                etiqueta = "FACTURA" if code in CODIGOS_FACTURA else code
                if file_ev.upper() == ev_canonico.upper():
                    mismatches.append(f"{etiqueta} evento en mayúsculas incorrectas: {file_ev} vs {ev_canonico}")
                else:
                    mismatches.append(f"{etiqueta} no coincide con subcarpeta: {file_ev} vs {ev_canonico}")

            if code_ok and nit_ok and ev_ok:
                valid_codes.add(code)

        # Separar obligatorios individuales y grupo FVS/FEV equivalente
        req_individual = set(mandatory_set)
        req_factura_equiv = False
        if factura_equiv:
            if "FVS" in req_individual or "FEV" in req_individual:
                req_individual.discard("FVS")
                req_individual.discard("FEV")
                req_factura_equiv = True

        matched_list = []

        # Verificar cada obligatorio individual (TODOS deben estar)
        for m in sorted(req_individual):
            if m in valid_codes:
                matched_list.append(m)
            else:
                existe_mal = any(f.upper().startswith(m + "_") for f in pdfs)
                if existe_mal:
                    errors.append(f"❌ Falta soporte obligatorio válido: {m}_{nit}_{ev_canonico}.pdf "
                                  f"(hay archivo con prefijo {m}_ pero tiene error de nombre/NIT/evento)")
                else:
                    errors.append(f"❌ La subcarpeta '{ev_canonico}' NO contiene el soporte obligatorio: "
                                  f"{m}_{nit}_{ev_canonico}.pdf")

        # Verificar grupo factura equivalente FVS/FEV
        if req_factura_equiv:
            found_eq = sorted({"FVS", "FEV"} & valid_codes)
            if found_eq:
                matched_list.extend(found_eq)
            else:
                existe_mal = any(f.upper().startswith(("FVS_", "FEV_")) for f in pdfs)
                if existe_mal:
                    errors.append(f"❌ Falta factura obligatoria válida (FVS o FEV) en '{ev_canonico}' "
                                  f"(hay archivo FVS_/FEV_ pero con error de nombre/NIT/evento)")
                else:
                    errors.append(f"❌ La subcarpeta '{ev_canonico}' NO contiene factura obligatoria: "
                                  f"FVS_{nit}_{ev_canonico}.pdf o FEV_{nit}_{ev_canonico}.pdf")

        ok = (len(errors) == 0 and len(mismatches) == 0)
        return {
            "folder": ev_canonico, "ok": ok, "pdf_count": len(pdfs),
            "errors": errors, "mismatches": mismatches,
            "found_codes": sorted(valid_codes),
            "matched_mandatory": sorted(set(matched_list)),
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
            return False, [f"No legible: {e}"]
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
            if len(reader.pages) == 0:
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
    # ZIP
    # ---------------------------------------------------------------------
    def _do_zip(self, root_path, opts):
        nit = self.nit_var.get().strip() or NIT_DEFECTO
        ev_folders = self._find_ev_folders(root_path)

        if ev_folders:
            out_dir = os.path.dirname(os.path.normpath(ev_folders[0][0]))
        else:
            out_dir = os.path.normpath(root_path)

        self.root.after(0, lambda d=out_dir: self._append_err(f"Destino automático ZIP: {d}", "info"))

        tasks = []
        if not ev_folders:
            folder = os.path.normpath(root_path)
            orig = os.path.basename(folder) or "soportes"
            new_name = limpiar_nombre_carpeta(orig) or "soportes"
            tasks.append({
                "new_name": new_name,
                "ev_canonico": new_name,
                "files": self._collect_files_for_zip(folder, ev_canonico=new_name)
            })
        else:
            for folder, ev_canonico in ev_folders:
                if opts["name_mode"] == "EV":
                    new_name = ev_canonico
                else:
                    new_name = f"{nit}_{ev_canonico}"
                tasks.append({
                    "new_name": new_name,
                    "ev_canonico": ev_canonico,
                    "files": self._collect_files_for_zip(folder, ev_canonico=ev_canonico)
                })

        total_files = sum(len(t["files"]) for t in tasks)
        if total_files == 0:
            self.root.after(0, lambda: self._append_err("⚠ No hay archivos para comprimir.", "warn"))
            return
        self.root.after(0, lambda: self.progress.configure(maximum=total_files, value=0))

        if opts["mode"] == "INDIVIDUAL":
            done_files = 0
            creados = 0
            for task in tasks:
                zip_base = task["new_name"]
                zip_path = os.path.join(out_dir, f"{zip_base}.zip")
                try:
                    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                        for full, rel in task["files"]:
                            arcname = rel.replace("\\", "/")
                            zf.write(full, arcname=arcname)
                            done_files += 1
                            self.root.after(0, lambda v=done_files: self.progress.configure(value=v))
                            self.root.after(0, lambda fn=zip_base, n=done_files, t=total_files:
                                            self.status_var.set(f"Comprimiendo {fn} ({n}/{t})..."))
                    mb = os.path.getsize(zip_path) / (1024 * 1024)
                    creados += 1
                    self.root.after(0, lambda p=zip_path, m=mb:
                                    self._append_ok(f"📦 ZIP creado: {p} ({m:.2f} MB)"))
                except PermissionError:
                    self.root.after(0, lambda p=zip_path:
                                    self._append_err(f"❌ No se pudo escribir {p} (cierra el ZIP)", "err"))
                except Exception as e:
                    self.root.after(0, lambda p=zip_path, e=e:
                                    self._append_err(f"❌ Error creando {p}: {e}", "err"))
            self.root.after(0, lambda d=out_dir, n=creados:
                            messagebox.showinfo("ZIP creados",
                                                f"Se crearon {n} ZIP automáticamente en:\n\n{d}"))
            self.root.after(0, lambda d=out_dir: self.status_var.set(f"ZIP generados en: {d}"))
        else:
            base_dir = limpiar_nombre_carpeta(os.path.basename(out_dir)) or "soportes"
            zip_path = os.path.join(out_dir, f"{base_dir}_SOPORTES.zip")
            done_files = 0
            try:
                with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                    for task in tasks:
                        inner_dir = task["ev_canonico"]
                        for full, rel in task["files"]:
                            arcname = f"{inner_dir}/{rel}".replace("\\", "/")
                            zf.write(full, arcname=arcname)
                            done_files += 1
                            self.root.after(0, lambda v=done_files: self.progress.configure(value=v))
                            self.root.after(0, lambda fn=inner_dir, n=done_files, t=total_files:
                                            self.status_var.set(f"Comprimiendo {fn} ({n}/{t})..."))
                mb = os.path.getsize(zip_path) / (1024 * 1024)
                self.root.after(0, lambda: self._append_ok(f"📦 ZIP creado: {zip_path} ({mb:.2f} MB)"))
                self.root.after(0, lambda p=zip_path, m=mb: messagebox.showinfo(
                    "ZIP Creado", f"Archivo generado:\n\n{p}\n\nTamaño: {m:.2f} MB"))
                self.root.after(0, lambda: self.status_var.set("ZIP generado con éxito."))
            except Exception as e:
                self.root.after(0, lambda e=e: self._append_err(f"❌ Error al crear ZIP: {e}", "err"))

    def _collect_files_for_zip(self, folder, ev_canonico):
        raw_files = []
        folder = os.path.normpath(folder)
        for r, _dirs, fns in os.walk(folder):
            rel_dir = os.path.relpath(r, folder)
            for fn in fns:
                if fn.lower().endswith(".zip"):
                    continue
                full = os.path.join(r, fn)
                if rel_dir == ".":
                    rel_clean = ""
                else:
                    parts = rel_dir.split(os.sep)
                    rel_clean = os.path.join(*[limpiar_nombre_carpeta(p) or p for p in parts])
                arc_rel = os.path.join(rel_clean, fn) if rel_clean else fn
                raw_files.append((full, arc_rel, fn))

        factura_fn = None
        for priority_prefix in ("FVS_", "FEV_", "FAT_"):
            for _, _, fn in raw_files:
                if fn.upper().startswith(priority_prefix):
                    factura_fn = fn
                    break
            if factura_fn:
                break

        result = []
        for full, rel, fn in raw_files:
            if fn == factura_fn:
                new_rel = f"{ev_canonico}.pdf"
                result.append((full, new_rel))
            else:
                result.append((full, rel))
        return result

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
                    w.writerow([r["folder"], "OK" if r["ok"] else "ERROR", r["pdf_count"],
                                " | ".join(r["errors"]), " | ".join(r["mismatches"])])
            with open(txt_path, "w", encoding="utf-8") as f:
                f.write("REPORTE DE VALIDACIÓN DE SOPORTES\n" + "=" * 70 + "\n")
                f.write(f"Fecha: {datetime.now():%Y-%m-%d %H:%M:%S}\n")
                f.write(f"Ruta: {self.selected_folder}\n")
                f.write(f"Obligatorios (TODOS): {', '.join(sorted(self.mandatory_set))}\n")
                f.write(f"FVS/FEV equivalentes: {'Sí' if self.factura_equiv_var.get() else 'No'}\n")
                f.write(f"NIT: {self.nit_var.get()}\n\n--- CORRECTOS / PROCESO ---\n")
                f.write(self.txt_ok.get("1.0", tk.END).strip() + "\n\n--- ERRORES ---\n")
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
