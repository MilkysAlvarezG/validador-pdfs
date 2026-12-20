"""
=============================================================================
 VALIDADOR ESTRUCTURAL Y COMPRESOR DE SOPORTES PDF - EDICIÓN PRO
=============================================================================
 Reglas principales:
  - Estructura de nombre: CODIGO_892115010_EVXXXXXX.pdf
  - NIT estándar fijo: 892115010
  - Factura obligatoria: al menos uno de FBS, FEB, FEV o FAT
  - Demás soportes (EPI, HEV, HAU, etc.): opcionales, pero si existen se validan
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

import customtkinter as ctk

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

COLORS = {
    "bg_app":       "#0B1120",
    "bg_card":      "#111827",
    "bg_card_alt":  "#162032",
    "border":       "#1F2937",
    "border_light": "#334155",
    "text_main":    "#F8FAFC",
    "text_sub":     "#94A3B8",
    "accent":       "#0EA5E9",
    "blue_btn":     "#2563EB",
    "blue_hover":   "#1D4ED8",
    "green":        "#10B981",
    "red":          "#EF4444",
    "amber":        "#F59E0B",
    "console_bg":   "#070B14",
    "console_fg":   "#CBD5E1",
}

FONT_UI = "Segoe UI"
FONT_MONO = "Consolas"

CATALOGO_BASE = OrderedDict([
    ("FBS", "Factura de servicios / EPS"),
    ("FEB", "Factura de venta / EPS"),
    ("FEV", "Factura de venta (variante)"),
    ("FAT", "Factura de SOAT"),
    ("FVS", "Valoración / Ficha inicial"),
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

# Grupo de factura: debe existir AL MENOS UNO de estos códigos
GRUPO_FACTURA = {"FBS", "FEB", "FEV", "FAT"}

# Obligatorios individuales extra (por defecto ninguno; la factura va en el grupo)
OBLIGATORIOS_EXTRA_DEFECTO = set()

ID_ESTANDAR_DEFECTO = "892115010"
PATRON_CARPETA_EVENTO = re.compile(r"^EV\d+$", re.IGNORECASE)


class PDFValidatorApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("Validador Documental EPS / SOAT  |  Edición Profesional")
        self.geometry("1180x760")
        self.minsize(1020, 680)
        self.configure(fg_color=COLORS["bg_app"])

        self.selected_folder = None
        self.is_running = False
        self.audit_results = []
        self.codigos_catalogo = dict(CATALOGO_BASE)
        self.obligatorios_extra = set(OBLIGATORIOS_EXTRA_DEFECTO)
        self.id_estandar = ID_ESTANDAR_DEFECTO

        self._setup_treeview_style()
        self._build_layout()

    def _setup_treeview_style(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Audit.Treeview",
            background=COLORS["console_bg"],
            foreground=COLORS["text_main"],
            fieldbackground=COLORS["console_bg"],
            rowheight=30,
            borderwidth=0,
            font=(FONT_UI, 10),
        )
        style.configure(
            "Audit.Treeview.Heading",
            background=COLORS["bg_card_alt"],
            foreground=COLORS["text_sub"],
            relief="flat",
            font=(FONT_UI, 10, "bold"),
        )
        style.map(
            "Audit.Treeview",
            background=[("selected", "#1E3A5F")],
            foreground=[("selected", "#FFFFFF")],
        )
        style.configure(
            "Audit.Vertical.TScrollbar",
            background=COLORS["bg_card_alt"],
            troughcolor=COLORS["console_bg"],
            borderwidth=0,
            arrowsize=12,
        )

    def _build_layout(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(4, weight=1)

        self._build_header()
        self._build_top_controls()
        self._build_kpi_cards()
        self._build_action_buttons()
        self._build_main_workspace()
        self._build_footer()

    def _build_header(self):
        header = ctk.CTkFrame(self, fg_color=COLORS["bg_card"], corner_radius=0, height=68)
        header.grid(row=0, column=0, sticky="ew")
        header.grid_propagate(False)
        header.grid_columnconfigure(1, weight=1)

        badge = ctk.CTkLabel(
            header, text="📑", font=(FONT_UI, 26),
            fg_color="#1E293B", corner_radius=10, width=48, height=48
        )
        badge.grid(row=0, column=0, padx=(20, 12), pady=10)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=1, sticky="w")
        ctk.CTkLabel(
            title_box, text="VALIDADOR DOCUMENTAL DE SOPORTES",
            font=(FONT_UI, 17, "bold"), text_color=COLORS["text_main"]
        ).pack(anchor="w")
        ctk.CTkLabel(
            title_box,
            text="Auditoría estructural de carpetas EV  •  Factura obligatoria (FBS/FEB/FEV/FAT)  •  Integridad PDF  •  ZIP",
            font=(FONT_UI, 11), text_color=COLORS["text_sub"]
        ).pack(anchor="w")

        right_box = ctk.CTkFrame(header, fg_color="transparent")
        right_box.grid(row=0, column=2, sticky="e", padx=20)

        ctk.CTkLabel(
            right_box, text="● MOTOR PDF: " + (PDF_ENGINE or "NO DISPONIBLE").upper(),
            font=(FONT_UI, 10, "bold"),
            text_color=COLORS["green"] if PDF_ENGINE else COLORS["red"],
            fg_color="#0F172A", corner_radius=6, padx=10, pady=4
        ).pack(side="left", padx=6)

        ctk.CTkButton(
            right_box, text="⚙ Reglas", width=90, height=32,
            fg_color="#1E293B", hover_color="#334155",
            font=(FONT_UI, 11, "bold"), command=self.open_rules_dialog
        ).pack(side="left", padx=6)

    def _build_top_controls(self):
        card = ctk.CTkFrame(self, fg_color=COLORS["bg_card"], corner_radius=12,
                            border_width=1, border_color=COLORS["border"])
        card.grid(row=1, column=0, sticky="ew", padx=18, pady=(14, 8))
        card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            card, text="📁 Carpeta Raíz:", font=(FONT_UI, 12, "bold"),
            text_color=COLORS["text_sub"]
        ).grid(row=0, column=0, padx=(16, 8), pady=12, sticky="w")

        self.path_entry = ctk.CTkEntry(
            card, placeholder_text="Seleccione la carpeta principal (Contabilidad, EV, etc.)...",
            font=(FONT_UI, 12), fg_color="#0B1120", border_color=COLORS["border_light"],
            text_color=COLORS["text_main"], height=38, state="readonly"
        )
        self.path_entry.grid(row=0, column=1, sticky="ew", padx=8, pady=12)

        ctk.CTkButton(
            card, text="🔍 Examinar...", width=120, height=38,
            fg_color=COLORS["blue_btn"], hover_color=COLORS["blue_hover"],
            font=(FONT_UI, 12, "bold"), command=self.select_folder
        ).grid(row=0, column=2, padx=8, pady=12)

        ctk.CTkButton(
            card, text="🧹 Limpiar", width=95, height=38,
            fg_color="#1E293B", hover_color="#334155",
            font=(FONT_UI, 12), command=self.reset_ui
        ).grid(row=0, column=3, padx=(8, 16), pady=12)

    def _build_kpi_cards(self):
        kpi_frame = ctk.CTkFrame(self, fg_color="transparent")
        kpi_frame.grid(row=2, column=0, sticky="ew", padx=18, pady=(0, 6))
        kpi_frame.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self.kpi_vars = {}
        specs = [
            ("folders", "CARPETAS EV", "0", COLORS["accent"]),
            ("ok",      "CARPETAS VÁLIDAS", "0", COLORS["green"]),
            ("errors",  "CON HALLAZGOS", "0", COLORS["red"]),
            ("pdfs",    "PDFs AUDITADOS", "0", COLORS["amber"]),
        ]
        for idx, (key, label, default, color) in enumerate(specs):
            card = ctk.CTkFrame(kpi_frame, fg_color=COLORS["bg_card"], corner_radius=10,
                                border_width=1, border_color=COLORS["border"], height=74)
            card.grid(row=0, column=idx, sticky="ew", padx=(0 if idx == 0 else 8, 0))
            card.grid_propagate(False)

            bar = ctk.CTkFrame(card, fg_color=color, width=5, corner_radius=3)
            bar.pack(side="left", fill="y", padx=(10, 8), pady=12)

            info = ctk.CTkFrame(card, fg_color="transparent")
            info.pack(side="left", fill="both", expand=True)

            ctk.CTkLabel(
                info, text=label, font=(FONT_UI, 9, "bold"),
                text_color=COLORS["text_sub"]
            ).pack(anchor="w", pady=(10, 0))

            val_lbl = ctk.CTkLabel(
                info, text=default, font=(FONT_UI, 20, "bold"),
                text_color=COLORS["text_main"]
            )
            val_lbl.pack(anchor="w")
            self.kpi_vars[key] = val_lbl

    def _build_action_buttons(self):
        btn_bar = ctk.CTkFrame(self, fg_color="transparent")
        btn_bar.grid(row=3, column=0, sticky="ew", padx=18, pady=(0, 6))
        btn_bar.grid_columnconfigure(0, weight=1)

        self.btn_validate = ctk.CTkButton(
            btn_bar, text="🔍 VALIDAR ESTRUCTURA Y PDFs", height=40,
            fg_color=COLORS["blue_btn"], hover_color=COLORS["blue_hover"],
            font=(FONT_UI, 12, "bold"), command=lambda: self.run_task("validate")
        )
        self.btn_validate.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.btn_both = ctk.CTkButton(
            btn_bar, text="⚡ VALIDAR Y COMPRIMIR ZIP", height=40,
            fg_color=COLORS["green"], hover_color="#059669",
            font=(FONT_UI, 12, "bold"), command=lambda: self.run_task("both")
        )
        self.btn_both.grid(row=0, column=1, sticky="ew", padx=6)

        self.btn_compress = ctk.CTkButton(
            btn_bar, text="📦 SOLO COMPRIMIR EN ZIP", height=40,
            fg_color="#334155", hover_color="#475569",
            font=(FONT_UI, 12, "bold"), command=lambda: self.run_task("compress")
        )
        self.btn_compress.grid(row=0, column=2, sticky="ew", padx=6)

        self.btn_report = ctk.CTkButton(
            btn_bar, text="📄 Exportar Reporte", height=40, width=170,
            fg_color="#1E293B", hover_color="#334155",
            font=(FONT_UI, 12, "bold"), command=self.export_report
        )
        self.btn_report.grid(row=0, column=3, sticky="ew", padx=(6, 0))

    def _build_main_workspace(self):
        workspace = ctk.CTkFrame(self, fg_color="transparent")
        workspace.grid(row=4, column=0, sticky="nsew", padx=18, pady=(4, 8))
        workspace.grid_columnconfigure(0, weight=5)
        workspace.grid_columnconfigure(1, weight=6)
        workspace.grid_rowconfigure(0, weight=1)

        left_card = ctk.CTkFrame(workspace, fg_color=COLORS["bg_card"], corner_radius=12,
                                 border_width=1, border_color=COLORS["border"])
        left_card.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        left_card.grid_rowconfigure(1, weight=1)
        left_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            left_card, text="📊 RESUMEN POR CARPETA DE EVENTO",
            font=(FONT_UI, 11, "bold"), text_color=COLORS["text_sub"]
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(10, 6))

        tree_container = ctk.CTkFrame(left_card, fg_color=COLORS["console_bg"], corner_radius=8)
        tree_container.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        tree_container.grid_rowconfigure(0, weight=1)
        tree_container.grid_columnconfigure(0, weight=1)

        cols = ("carpeta", "estado", "pdfs", "detalle")
        self.tree = ttk.Treeview(
            tree_container, columns=cols, show="headings",
            style="Audit.Treeview", selectmode="browse"
        )
        self.tree.heading("carpeta", text="Carpeta")
        self.tree.heading("estado", text="Estado")
        self.tree.heading("pdfs", text="PDFs")
        self.tree.heading("detalle", text="Observación principal")

        self.tree.column("carpeta", width=95, anchor="w")
        self.tree.column("estado", width=80, anchor="center")
        self.tree.column("pdfs", width=50, anchor="center")
        self.tree.column("detalle", width=190, anchor="w")

        self.tree.tag_configure("ok", foreground=COLORS["green"])
        self.tree.tag_configure("error", foreground=COLORS["red"])
        self.tree.tag_configure("warn", foreground=COLORS["amber"])

        self.tree.grid(row=0, column=0, sticky="nsew", padx=2, pady=2)
        scroll = ttk.Scrollbar(
            tree_container, orient="vertical", command=self.tree.yview,
            style="Audit.Vertical.TScrollbar"
        )
        self.tree.configure(yscrollcommand=scroll.set)
        scroll.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<<TreeviewSelect>>", self._on_tree_select)

        right_card = ctk.CTkFrame(workspace, fg_color=COLORS["bg_card"], corner_radius=12,
                                  border_width=1, border_color=COLORS["border"])
        right_card.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        right_card.grid_rowconfigure(1, weight=1)
        right_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            right_card, text="🖥 CONSOLA DE AUDITORÍA EN TIEMPO REAL",
            font=(FONT_UI, 11, "bold"), text_color=COLORS["text_sub"]
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(10, 6))

        console_frame = ctk.CTkFrame(right_card, fg_color=COLORS["console_bg"], corner_radius=8)
        console_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        console_frame.grid_rowconfigure(0, weight=1)
        console_frame.grid_columnconfigure(0, weight=1)

        self.log_text = tk.Text(
            console_frame, bg=COLORS["console_bg"], fg=COLORS["console_fg"],
            insertbackground=COLORS["text_main"], relief="flat",
            font=(FONT_MONO, 10), wrap="word", state="disabled",
            padx=10, pady=8, borderwidth=0
        )
        self.log_text.grid(row=0, column=0, sticky="nsew", padx=(4, 0), pady=4)

        self.log_text.tag_config("info", foreground="#38BDF8")
        self.log_text.tag_config("ok", foreground="#34D399")
        self.log_text.tag_config("error", foreground="#F87171")
        self.log_text.tag_config("warn", foreground="#FBBF24")
        self.log_text.tag_config("sub", foreground="#64748B")

        log_scroll = ttk.Scrollbar(
            console_frame, orient="vertical", command=self.log_text.yview,
            style="Audit.Vertical.TScrollbar"
        )
        self.log_text.configure(yscrollcommand=log_scroll.set)
        log_scroll.grid(row=0, column=1, sticky="ns")

    def _build_footer(self):
        footer = ctk.CTkFrame(self, fg_color=COLORS["bg_card"], corner_radius=0, height=52)
        footer.grid(row=5, column=0, sticky="ew")
        footer.grid_propagate(False)
        footer.grid_columnconfigure(0, weight=1)

        self.progress = ctk.CTkProgressBar(
            footer, height=10, corner_radius=5,
            fg_color="#1E293B", progress_color=COLORS["accent"]
        )
        self.progress.grid(row=0, column=0, sticky="ew", padx=18, pady=(12, 4))
        self.progress.set(0)

        bottom_row = ctk.CTkFrame(footer, fg_color="transparent")
        bottom_row.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 6))
        bottom_row.grid_columnconfigure(0, weight=1)

        self.status_var = tk.StringVar(value="Listo para auditar. Seleccione una carpeta raíz.")
        ctk.CTkLabel(
            bottom_row, textvariable=self.status_var,
            font=(FONT_UI, 11), text_color=COLORS["text_sub"]
        ).grid(row=0, column=0, sticky="w")

        self.rules_badge_var = tk.StringVar()
        self._update_rules_badge()
        ctk.CTkLabel(
            bottom_row, textvariable=self.rules_badge_var,
            font=(FONT_UI, 10, "bold"), text_color=COLORS["accent"]
        ).grid(row=0, column=1, sticky="e")

    def _update_rules_badge(self):
        extras = ", ".join(sorted(self.obligatorios_extra)) if self.obligatorios_extra else "solo factura"
        self.rules_badge_var.set(
            f"NIT: {self.id_estandar} | Obligatorio: Factura ({'/'.join(sorted(GRUPO_FACTURA))}) | Extras: {extras}"
        )

    def log_msg(self, msg, tag="sub"):
        ts = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, f"[{ts}] ", "sub")
        self.log_text.insert(tk.END, msg + "\n", tag)
        self.log_text.see(tk.END)
        self.log_text.configure(state="disabled")

    def clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state="disabled")

    def reset_ui(self):
        if self.is_running:
            return
        self.selected_folder = None
        self.audit_results = []
        self.path_entry.configure(state="normal")
        self.path_entry.delete(0, tk.END)
        self.path_entry.configure(state="readonly")
        self.clear_log()
        for item in self.tree.get_children():
            self.tree.delete(item)
        for k in self.kpi_vars:
            self.kpi_vars[k].configure(text="0")
        self.progress.set(0)
        self.status_var.set("Listo para auditar. Seleccione una carpeta raíz.")

    def select_folder(self):
        if self.is_running:
            return
        folder = filedialog.askdirectory(title="Seleccione la carpeta raíz a auditar")
        if folder:
            self.selected_folder = folder
            self.path_entry.configure(state="normal")
            self.path_entry.delete(0, tk.END)
            self.path_entry.insert(0, folder)
            self.path_entry.configure(state="readonly")
            self.log_msg(f"Carpeta cargada: {folder}", "info")
            self.status_var.set("Carpeta lista. Elija una acción de auditoría.")

    def set_running(self, running):
        self.is_running = running
        st = "disabled" if running else "normal"
        for b in (self.btn_validate, self.btn_compress, self.btn_both, self.btn_report):
            b.configure(state=st)

    @staticmethod
    def _human(n):
        for u in ("B", "KB", "MB", "GB"):
            if n < 1024:
                return f"{n:.1f} {u}"
            n /= 1024
        return f"{n:.1f} TB"

    def open_rules_dialog(self):
        if self.is_running:
            return
        dlg = ctk.CTkToplevel(self)
        dlg.title("Configuración de Reglas de Auditoría")
        dlg.geometry("640x600")
        dlg.configure(fg_color=COLORS["bg_app"])
        dlg.transient(self)
        dlg.grab_set()

        ctk.CTkLabel(
            dlg, text="⚙ Reglas de Validación Estructural",
            font=(FONT_UI, 16, "bold"), text_color=COLORS["text_main"]
        ).pack(pady=(16, 4), padx=20, anchor="w")

        ctk.CTkLabel(
            dlg, text="NIT estándar esperado en el nombre de los PDFs:",
            font=(FONT_UI, 11), text_color=COLORS["text_sub"]
        ).pack(padx=20, anchor="w")

        id_entry = ctk.CTkEntry(dlg, font=(FONT_UI, 12), height=34)
        id_entry.insert(0, self.id_estandar)
        id_entry.pack(fill="x", padx=20, pady=(4, 10))

        ctk.CTkLabel(
            dlg,
            text="Obligatorio siempre: FACTURA (al menos uno de FBS, FEB, FEV, FAT).\n"
                 "Marque abajo si además desea exigir algún soporte extra:",
            font=(FONT_UI, 11), text_color=COLORS["accent"], justify="left"
        ).pack(padx=20, anchor="w", pady=(0, 6))

        scroll = ctk.CTkScrollableFrame(dlg, fg_color=COLORS["bg_card"], corner_radius=10)
        scroll.pack(fill="both", expand=True, padx=20, pady=(4, 12))

        check_vars = {}
        for code, desc in self.codigos_catalogo.items():
            if code in GRUPO_FACTURA:
                continue  # la factura ya es obligatoria por grupo
            var = tk.BooleanVar(value=(code in self.obligatorios_extra))
            check_vars[code] = var
            row = ctk.CTkFrame(scroll, fg_color="transparent")
            row.pack(fill="x", pady=3, padx=6)
            ctk.CTkCheckBox(
                row, text=f"{code}  —  {desc}", variable=var,
                font=(FONT_UI, 11), checkbox_width=20, checkbox_height=20
            ).pack(anchor="w")

        def save_rules():
            new_id = id_entry.get().strip()
            if not new_id:
                messagebox.showwarning("Aviso", "El NIT estándar no puede estar vacío.", parent=dlg)
                return
            self.id_estandar = new_id
            self.obligatorios_extra = {c for c, v in check_vars.items() if v.get()}
            self._update_rules_badge()
            self.log_msg(
                f"Reglas actualizadas → NIT: {self.id_estandar} | Factura obligatoria (FBS/FEB/FEV/FAT) | "
                f"Extras: {', '.join(sorted(self.obligatorios_extra)) or 'ninguno'}",
                "info"
            )
            dlg.destroy()

        btn_row = ctk.CTkFrame(dlg, fg_color="transparent")
        btn_row.pack(fill="x", padx=20, pady=(0, 16))
        ctk.CTkButton(
            btn_row, text="Guardar Reglas", fg_color=COLORS["blue_btn"],
            hover_color=COLORS["blue_hover"], font=(FONT_UI, 12, "bold"),
            command=save_rules, width=150, height=36
        ).pack(side="right")
        ctk.CTkButton(
            btn_row, text="Cancelar", fg_color="#334155", hover_color="#475569",
            font=(FONT_UI, 12), command=dlg.destroy, width=110, height=36
        ).pack(side="right", padx=8)

    def run_task(self, task):
        if self.is_running:
            return
        if not self.selected_folder or not os.path.isdir(self.selected_folder):
            messagebox.showwarning("Atención", "Primero debe seleccionar una carpeta válida.")
            return
        if task in ("validate", "both") and PDF_ENGINE is None:
            messagebox.showerror("Motor PDF faltante", "No hay librería PDF instalada (pypdf).")
            return

        zip_path = None
        if task in ("compress", "both"):
            folder = os.path.normpath(self.selected_folder)
            name = os.path.basename(folder)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            zip_path = filedialog.asksaveasfilename(
                title="Guardar archivo ZIP como...",
                initialdir=os.path.dirname(folder),
                initialfile=f"{name}_{ts}.zip",
                defaultextension=".zip",
                filetypes=[("Archivo ZIP", "*.zip"), ("Todos", "*.*")]
            )
            if not zip_path:
                self.log_msg("Compresión cancelada por el usuario.", "warn")
                return

        if task in ("validate", "both"):
            self.audit_results.clear()
            for item in self.tree.get_children():
                self.tree.delete(item)
            for k in self.kpi_vars:
                self.kpi_vars[k].configure(text="0")
            self.clear_log()

        self.set_running(True)
        self.progress.set(0)
        threading.Thread(target=self._worker, args=(task, zip_path), daemon=True).start()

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
                            "Hallazgos detectados",
                            "Se encontraron carpetas sin factura o con errores en nombres/PDFs.\n\n"
                            "¿Desea comprimir la carpeta en ZIP de todas formas?"
                        )
                        done.set()

                    self.after(0, ask)
                    done.wait()
                    if proceed[0]:
                        self._do_compress(zip_path)
                    else:
                        self.after(0, lambda: self.log_msg("Compresión cancelada por el usuario.", "warn"))
        except Exception as e:
            self.after(0, lambda e=e: self.log_msg(f"Error inesperado: {e}", "error"))
        finally:
            self.after(0, lambda: self.set_running(False))
            self.after(0, lambda: self.status_var.set("Proceso finalizado."))

    def _find_event_folders(self, root_folder):
        base = os.path.basename(os.path.normpath(root_folder))
        if PATRON_CARPETA_EVENTO.match(base):
            return [root_folder]

        folders = []
        for r, dirs, _files in os.walk(root_folder):
            for d in dirs:
                if PATRON_CARPETA_EVENTO.match(d):
                    folders.append(os.path.join(r, d))
        if not folders:
            for r, _dirs, files in os.walk(root_folder):
                if any(f.lower().endswith(".pdf") for f in files):
                    folders.append(r)
        return sorted(set(folders))

    def _do_validate(self):
        root_folder = self.selected_folder
        event_folders = self._find_event_folders(root_folder)

        self.after(0, lambda: self.log_msg("═" * 68, "info"))
        self.after(0, lambda: self.log_msg(f"INICIO DE AUDITORÍA ESTRUCTURAL → {root_folder}", "info"))
        self.after(0, lambda: self.log_msg(
            f"Reglas: NIT={self.id_estandar} | Factura obligatoria (FBS/FEB/FEV/FAT) | "
            f"Extras={', '.join(sorted(self.obligatorios_extra)) or 'ninguno'}",
            "sub"
        ))
        self.after(0, lambda: self.log_msg("═" * 68, "info"))

        if not event_folders:
            self.after(0, lambda: self.log_msg("No se encontraron carpetas de evento (EV...).", "warn"))
            return True

        total = len(event_folders)
        self.after(0, lambda: self.progress.set(0))

        ok_folders = 0
        bad_folders = 0
        total_pdfs = 0
        total_corrupt = 0

        for i, folder in enumerate(event_folders, 1):
            folder_name = os.path.basename(os.path.normpath(folder))
            self.after(0, lambda fn=folder_name, idx=i, t=total: self.status_var.set(
                f"Auditando carpeta {idx} de {t}: {fn}"))
            self.after(0, lambda fn=folder_name: self.log_msg(f"► Carpeta: {fn}", "info"))

            result = self._validate_event_folder(folder, folder_name)
            self.audit_results.append(result)
            total_pdfs += result["pdf_count"]
            total_corrupt += result["corrupt_count"]

            if result["ok"]:
                ok_folders += 1
                self.after(0, lambda r=result: self.log_msg(
                    f"   ✔ {r['folder']}: Válida. Factura OK y PDFs correctos ({r['pdf_count']} PDFs).", "ok"))
                self.after(0, lambda r=result: self.tree.insert(
                    "", "end", values=(r["folder"], "✔ OK", r["pdf_count"], "Factura y estructura OK"), tags=("ok",)))
            else:
                bad_folders += 1
                for err in result["errors"]:
                    self.after(0, lambda e=err: self.log_msg(f"   ✖ {e}", "error"))
                first_err = result["errors"][0] if result["errors"] else "Con hallazgos"
                self.after(0, lambda r=result, fe=first_err: self.tree.insert(
                    "", "end", values=(r["folder"], "✖ ERROR", r["pdf_count"], fe[:45]), tags=("error",)))

            self.after(0, lambda v=i, t=total: self.progress.set(v / t))
            self.after(0, lambda idx=i, ok=ok_folders, bad=bad_folders, p=total_pdfs, c=total_corrupt: self._update_kpis(
                idx, ok, bad, p, c))

        self.after(0, lambda: self.log_msg("═" * 68, "info"))
        self.after(0, lambda: self.log_msg(
            f"RESUMEN: {ok_folders} carpetas OK | {bad_folders} con hallazgos | {total_pdfs} PDFs analizados ({total_corrupt} corruptos)",
            "ok" if bad_folders == 0 else "warn"))
        self.after(0, lambda: self.status_var.set(
            f"Auditoría finalizada: {ok_folders} OK, {bad_folders} con hallazgos."))
        return bad_folders == 0

    def _update_kpis(self, folders, ok, bad, pdfs, corrupt):
        self.kpi_vars["folders"].configure(text=str(folders))
        self.kpi_vars["ok"].configure(text=str(ok))
        self.kpi_vars["errors"].configure(text=str(bad))
        self.kpi_vars["pdfs"].configure(text=f"{pdfs} ({corrupt} ✖)" if corrupt else str(pdfs))

    def _validate_event_folder(self, folder, folder_name):
        files = [f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))]
        pdfs = sorted([f for f in files if f.lower().endswith(".pdf")])
        others = [f for f in files if not f.lower().endswith(".pdf")]

        errors = []
        encontrados = {}
        corrupt_count = 0

        if not pdfs:
            errors.append("La carpeta no contiene archivos PDF.")

        for fname in pdfs:
            full = os.path.join(folder, fname)
            stem = os.path.splitext(fname)[0]

            valid_pdf, pdf_errs = self._validate_pdf_integrity(full)
            if not valid_pdf:
                corrupt_count += 1
                errors.append(f"PDF corrupto/ilegible: {fname} → {' | '.join(pdf_errs)}")

            parts = stem.split("_")
            if len(parts) != 3:
                errors.append(f"Nombre inválido (esperado CODIGO_{self.id_estandar}_{folder_name}.pdf): {fname}")
            else:
                code, id_part, folder_part = parts[0].upper(), parts[1], parts[2]
                name_ok = True
                if code not in self.codigos_catalogo:
                    name_ok = False
                    errors.append(f"Código desconocido '{code}' en: {fname}")
                if id_part != self.id_estandar:
                    name_ok = False
                    errors.append(f"NIT incorrecto '{id_part}' (esperado {self.id_estandar}) en: {fname}")
                if folder_part.upper() != folder_name.upper():
                    name_ok = False
                    errors.append(f"Evento en nombre '{folder_part}' no coincide con carpeta '{folder_name}': {fname}")
                if name_ok:
                    encontrados.setdefault(code, []).append(fname)

        for code, lst in encontrados.items():
            if len(lst) > 1:
                errors.append(f"Duplicados para {code}: {', '.join(lst)}")

        # Regla principal: debe haber al menos una FACTURA (FBS / FEB / FEV / FAT)
        if not (GRUPO_FACTURA & set(encontrados.keys())):
            errors.append("FALTA FACTURA OBLIGATORIA: debe incluir al menos uno de [FBS, FEB, FEV, FAT]")

        # Obligatorios extra configurados por el usuario (por defecto ninguno)
        if self.obligatorios_extra:
            faltantes_extra = sorted(self.obligatorios_extra - set(encontrados.keys()))
            if faltantes_extra:
                errors.append(f"FALTAN OBLIGATORIOS EXTRA: {', '.join(faltantes_extra)}")

        if others:
            self.after(0, lambda o=others: self.log_msg(
                f"   ⚠ Archivos no PDF presentes: {', '.join(o)}", "warn"))

        return {
            "folder": folder_name,
            "ok": len(errors) == 0,
            "errors": errors,
            "pdf_count": len(pdfs),
            "corrupt_count": corrupt_count,
            "found_codes": sorted(encontrados.keys()),
            "missing_codes": [] if (GRUPO_FACTURA & set(encontrados.keys())) else ["FACTURA (FBS/FEB/FEV/FAT)"],
            "others": others,
        }

    def _validate_pdf_integrity(self, path):
        errors = []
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
                    errors.append("Cabecera %PDF- ausente")
        except OSError as e:
            return False, [f"No se puede leer: {e}"]

        try:
            with open(path, "rb") as f:
                f.seek(max(0, size - 2048))
                if b"%%EOF" not in f.read():
                    errors.append("Marcador %%EOF ausente (truncado)")
        except OSError as e:
            errors.append(f"No se puede leer el final: {e}")

        try:
            reader = PdfReader(path, strict=False)
            if reader.is_encrypted:
                try:
                    if not reader.decrypt(""):
                        errors.append("PDF protegido con contraseña")
                        return False, errors
                except Exception as e:
                    errors.append(f"Encriptación no soportada: {e}")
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
                    _ = page.mediabox
                    _ = list(page.keys())
                    contents = page.get_contents()
                    if contents is not None:
                        _ = contents.get_data()
                except Exception as e:
                    errors.append(f"Página {idx + 1} ilegible: {e}")
                    if len(errors) > 8:
                        break
        except Exception as e:
            errors.append(f"Error de parseo: {e}")

        return (len(errors) == 0), errors

    def _on_tree_select(self, _event):
        sel = self.tree.selection()
        if not sel:
            return
        folder = self.tree.item(sel[0], "values")[0]
        res = next((r for r in self.audit_results if r["folder"] == folder), None)
        if not res:
            return
        self.log_msg("─" * 50, "sub")
        self.log_msg(f"DETALLE DE {res['folder']}:", "info")
        self.log_msg(f"  Códigos encontrados: {', '.join(res['found_codes']) or 'Ninguno'}", "sub")
        if res["errors"]:
            for e in res["errors"]:
                self.log_msg(f"  • {e}", "error")
        else:
            self.log_msg("  Sin observaciones. Carpeta conforme.", "ok")

    def _do_compress(self, zip_path):
        folder = os.path.normpath(self.selected_folder)
        folder_name = os.path.basename(folder)

        files = []
        for r, _dirs, fns in os.walk(folder):
            for fn in fns:
                full = os.path.join(r, fn)
                files.append((full, os.path.relpath(full, folder)))

        if not files:
            self.after(0, lambda: self.log_msg("La carpeta está vacía; no se crea ZIP.", "warn"))
            return

        total = len(files)
        self.after(0, lambda: self.log_msg("═" * 68, "info"))
        self.after(0, lambda: self.log_msg(f"EMPAQUETANDO ZIP ({total} archivos) → {zip_path}", "info"))

        try:
            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
                for i, (full, rel) in enumerate(files, 1):
                    arcname = os.path.join(folder_name, rel).replace("\\", "/")
                    zf.write(full, arcname=arcname)
                    self.after(0, lambda v=i, t=total: self.progress.set(v / t))
                    self.after(0, lambda i=i, t=total: self.status_var.set(f"Comprimiendo {i} de {t}..."))

            zsize = os.path.getsize(zip_path)
            self.after(0, lambda: self.log_msg(
                f"ZIP generado con éxito: {zip_path} ({self._human(zsize)})", "ok"))
            self.after(0, lambda p=zip_path, zs=zsize: messagebox.showinfo(
                "Compresión Exitosa",
                f"Archivo ZIP creado correctamente:\n\n{p}\n\nTamaño final: {self._human(zs)}"))
        except Exception as e:
            self.after(0, lambda e=e: self.log_msg(f"Error al crear ZIP: {e}", "error"))

    def export_report(self):
        if not self.audit_results:
            messagebox.showwarning("Reporte", "Primero debe ejecutar una validación para generar el reporte.")
            return

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_dir = filedialog.askdirectory(title="Carpeta donde guardar el reporte")
        if not out_dir:
            return

        csv_path = os.path.join(out_dir, f"reporte_auditoria_{ts}.csv")
        txt_path = os.path.join(out_dir, f"reporte_auditoria_{ts}.txt")

        try:
            with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["Carpeta", "Estado", "PDFs", "Corruptos", "Encontrados", "Faltantes", "Observaciones"])
                for r in self.audit_results:
                    w.writerow([
                        r["folder"],
                        "OK" if r["ok"] else "ERROR",
                        r["pdf_count"],
                        r["corrupt_count"],
                        ", ".join(r["found_codes"]),
                        ", ".join(r["missing_codes"]),
                        " | ".join(r["errors"])
                    ])

            with open(txt_path, "w", encoding="utf-8") as f:
                f.write("REPORTE DE AUDITORÍA DOCUMENTAL\n")
                f.write("=" * 70 + "\n")
                f.write(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"NIT Base: {self.id_estandar}\n")
                f.write(f"Factura obligatoria: FBS / FEB / FEV / FAT\n")
                f.write(f"Extras obligatorios: {', '.join(sorted(self.obligatorios_extra)) or 'ninguno'}\n\n")
                for r in self.audit_results:
                    f.write(f"[{'OK' if r['ok'] else 'ERROR'}] {r['folder']} (PDFs: {r['pdf_count']})\n")
                    if r["found_codes"]:
                        f.write(f"   Encontrados: {', '.join(r['found_codes'])}\n")
                    for e in r["errors"]:
                        f.write(f"   - {e}\n")
                    f.write("\n")

            messagebox.showinfo(
                "Reporte Exportado",
                f"Se guardaron los archivos:\n\n• {csv_path}\n• {txt_path}"
            )
            self.log_msg(f"Reporte exportado en: {out_dir}", "ok")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar el reporte:\n{e}")


def main():
    app = PDFValidatorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
