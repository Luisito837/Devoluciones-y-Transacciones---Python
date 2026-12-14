"""Ventana principal de la Fase 1: carga de 3 Excels, procesamiento, tabla y exportación."""

from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Dict, List, Optional

from ..comparator import (
    ESTADO_ANULADO,
    ESTADO_DISCREPANCIA,
    ESTADO_PENDIENTE,
    ESTADO_TRASLADADA,
    ComparisonResult,
    ComparisonRow,
    UnmatchedTargetRow,
    compare_three_excels,
    resolve_origin_context,
)
from ..config_manager import ConfigManager, ContextConfig
from ..excel_reader import ExcelFormatError
from ..exporter import export_comparison_to_excel
from ..filters import (
    DATE_RANGE_OPTIONS,
    RANGO_SEMANA,
    RANGO_TODOS,
    format_date_range_description,
    get_date_range,
)
from .config_dialog import ConfigDialog


TAG_COLORS: Dict[str, tuple[str, str]] = {
    ESTADO_PENDIENTE: ("#FFF3CD", "#664D03"),
    ESTADO_TRASLADADA: ("#D1E7DD", "#0F5132"),
    ESTADO_DISCREPANCIA: ("#F8D7DA", "#842029"),
    ESTADO_ANULADO: ("#E2E3E5", "#41464B"),
}


class MainWindow:
    """Aplicación principal de escritorio para comparar devoluciones de Mobilvendor."""

    def __init__(self, root: tk.Tk, config_manager: Optional[ConfigManager] = None) -> None:
        self.root = root
        self.config_manager = config_manager or ConfigManager()
        self.contexts: List[ContextConfig] = []
        self.selected_files: List[Optional[Path]] = [None, None, None]
        self.last_result: Optional[ComparisonResult] = None
        self._filtered_rows: List[ComparisonRow] = []
        self._row_by_item_id: Dict[str, ComparisonRow] = {}
        self._sort_reverse: Dict[str, bool] = {}
        self._filtered_unmatched: List[UnmatchedTargetRow] = []
        self._unmatched_by_item_id: Dict[str, UnmatchedTargetRow] = {}
        self._unmatched_sort_reverse: Dict[str, bool] = {}

        self.root.title("Comparador de Devoluciones — Mobilvendor (Fase 1)")
        self.root.geometry("1320x820")
        self.root.minsize(1100, 700)
        self.root.configure(bg="#F4F6F9")

        self._configure_styles()

        # Verificar configuración obligatoria al iniciar
        if not self.config_manager.is_configured():
            self.root.withdraw()
            dlg = ConfigDialog(self.root, self.config_manager, mandatory=True)
            self.root.wait_window(dlg)
            if not dlg.saved_contexts:
                self.root.destroy()
                return
            self.root.deiconify()
            self.root.lift()
            self.root.focus_force()

        self.contexts = self.config_manager.load()

        # Variables de interfaz
        self._subtitle_var = tk.StringVar()
        self._rango_subtitle = ""
        self._date_range_var = tk.StringVar(value=RANGO_SEMANA)
        self._context_title_vars = [tk.StringVar() for _ in range(3)]
        self._file_label_vars = [tk.StringVar(value="Ningún archivo seleccionado") for _ in range(3)]
        self._kpi_vars: Dict[str, tk.StringVar] = {
            "semana": tk.StringVar(value="0"),
            "descuentos": tk.StringVar(value="0"),
            "pendientes": tk.StringVar(value="0"),
            "trasladadas": tk.StringVar(value="0"),
            "discrepancias": tk.StringVar(value="0"),
            "anulados": tk.StringVar(value="0"),
            "sin_cruce": tk.StringVar(value="0"),
        }
        self._filter_estado_var = tk.StringVar(value="Todos")
        self._filter_contexto_var = tk.StringVar(value="Todos")
        self._search_var = tk.StringVar(value="")
        self._count_var = tk.StringVar(value="Sin datos procesados")
        self._unmatched_contexto_var = tk.StringVar(value="Todos")
        self._unmatched_search_var = tk.StringVar(value="")
        self._unmatched_count_var = tk.StringVar(value="Sin datos procesados")
        self._detail_var = tk.StringVar(
            value="Selecciona los 3 archivos Excel y pulsa 'Procesar / Comparar'."
        )

        self._build_ui()
        self._refresh_context_labels()

    def _configure_styles(self) -> None:
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("Treeview", rowheight=26, font=("Segoe UI", 9))
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
            background="#E6ECF2",
            foreground="#1E3A5F",
        )

    def _update_rango_subtitle(self) -> None:
        mode = self._date_range_var.get()
        inicio, fin, hoy = get_date_range(mode)
        self._rango_subtitle = format_date_range_description(mode, inicio, fin, hoy)

    def _on_date_range_changed(self) -> None:
        self._update_rango_subtitle()
        self._refresh_context_labels()
        if self.last_result is not None:
            self._detail_var.set(
                "Rango de fechas cambiado. Pulsa '▶ Procesar / Comparar' para recalcular con el nuevo rango."
            )

    def _build_ui(self) -> None:
        self._update_rango_subtitle()

        # --- Barra Superior ---
        topbar = tk.Frame(self.root, bg="#1E3A5F", padx=20, pady=12)
        topbar.pack(fill="x")

        title_box = tk.Frame(topbar, bg="#1E3A5F")
        title_box.pack(side="left", fill="x", expand=True)

        tk.Label(
            title_box,
            text="Comparador de Devoluciones — Mobilvendor (Fase 1)",
            font=("Segoe UI", 14, "bold"),
            bg="#1E3A5F",
            fg="#FFFFFF",
        ).pack(anchor="w")

        tk.Label(
            title_box,
            textvariable=self._subtitle_var,
            font=("Segoe UI", 9),
            bg="#1E3A5F",
            fg="#D9E2EC",
        ).pack(anchor="w", pady=(2, 0))

        tk.Button(
            topbar,
            text="⚙ Configuración / Usuarios y Claves",
            command=self._open_config_modal,
            bg="#2E527D",
            fg="#FFFFFF",
            activebackground="#3B6699",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=14,
            pady=7,
            cursor="hand2",
        ).pack(side="right")

        main_body = tk.Frame(self.root, bg="#F4F6F9", padx=16, pady=12)
        main_body.pack(fill="both", expand=True)

        # --- Sección 1: Carga de los 3 archivos Excel ---
        files_frame = tk.LabelFrame(
            main_body,
            text=" 1. Carga de Reportes Excel (RefundModel.xlsx) ",
            font=("Segoe UI", 10, "bold"),
            bg="#FFFFFF",
            fg="#1E3A5F",
            padx=14,
            pady=10,
            bd=1,
            relief="solid",
        )
        files_frame.pack(fill="x", pady=(0, 10))

        self._file_labels: List[tk.Label] = []
        for idx in range(3):
            row_frame = tk.Frame(files_frame, bg="#FFFFFF")
            row_frame.pack(fill="x", pady=3)

            tk.Label(
                row_frame,
                textvariable=self._context_title_vars[idx],
                font=("Segoe UI", 9, "bold"),
                bg="#FFFFFF",
                fg="#1E3A5F",
                width=30,
                anchor="w",
            ).pack(side="left")

            ttk.Button(
                row_frame,
                text=f"Cargar Excel {idx + 1}",
                command=lambda i=idx: self._select_excel(i),
                width=16,
            ).pack(side="left", padx=(6, 12))

            lbl = tk.Label(
                row_frame,
                textvariable=self._file_label_vars[idx],
                font=("Segoe UI", 9),
                bg="#FFFFFF",
                fg="#627D98",
                anchor="w",
            )
            lbl.pack(side="left", fill="x", expand=True)
            self._file_labels.append(lbl)

        range_row = tk.Frame(files_frame, bg="#FFFFFF")
        range_row.pack(fill="x", pady=(8, 2))

        tk.Label(
            range_row,
            text="Revisar desde:",
            font=("Segoe UI", 9, "bold"),
            bg="#FFFFFF",
            fg="#1E3A5F",
        ).pack(side="left", padx=(0, 10))

        for mode_val, mode_label in DATE_RANGE_OPTIONS:
            tk.Radiobutton(
                range_row,
                text=mode_label,
                value=mode_val,
                variable=self._date_range_var,
                command=self._on_date_range_changed,
                bg="#FFFFFF",
                fg="#102A43",
                activebackground="#FFFFFF",
                activeforeground="#1E3A5F",
                selectcolor="#FFFFFF",
                font=("Segoe UI", 9),
                cursor="hand2",
            ).pack(side="left", padx=(0, 14))

        actions_row = tk.Frame(files_frame, bg="#FFFFFF")
        actions_row.pack(fill="x", pady=(10, 2))

        self._process_btn = tk.Button(
            actions_row,
            text="▶ Procesar / Comparar",
            command=self._process_files,
            bg="#1E3A5F",
            fg="#FFFFFF",
            activebackground="#162D4A",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=18,
            pady=7,
            cursor="hand2",
        )
        self._process_btn.pack(side="left")

        self._export_btn = tk.Button(
            actions_row,
            text="📥 Exportar a Excel (.xlsx)",
            command=self._export_excel,
            bg="#198754",
            fg="#FFFFFF",
            activebackground="#146C43",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=16,
            pady=7,
            cursor="hand2",
            state="disabled",
        )
        self._export_btn.pack(side="left", padx=(10, 0))

        # --- Sección 2: Resumen Numérico (KPIs) ---
        kpi_frame = tk.Frame(main_body, bg="#F4F6F9")
        kpi_frame.pack(fill="x", pady=(0, 10))

        kpi_specs = [
            ("semana", "Leídos en rango", "#FFFFFF", "#1E3A5F"),
            ("descuentos", "Descuentos descartados", "#F3E8FF", "#5B21B6"),
            ("pendientes", "Pendientes por trasladar", "#FFF3CD", "#856404"),
            ("trasladadas", "Ya trasladadas", "#D1E7DD", "#0F5132"),
            ("discrepancias", "Discrepancias", "#F8D7DA", "#842029"),
            ("anulados", "Anulados en origen", "#E2E3E5", "#41464B"),
            ("sin_cruce", "Sin cruce (Destinos)", "#E0F2FE", "#075985"),
        ]
        for idx, (key, title, bg_col, fg_col) in enumerate(kpi_specs):
            card = tk.Frame(kpi_frame, bg=bg_col, bd=1, relief="solid", padx=10, pady=8)
            card.grid(row=0, column=idx, sticky="ew", padx=(0 if idx == 0 else 6, 0))
            kpi_frame.columnconfigure(idx, weight=1)

            tk.Label(card, text=title, font=("Segoe UI", 8, "bold"), bg=bg_col, fg=fg_col).pack(
                anchor="w"
            )
            tk.Label(
                card,
                textvariable=self._kpi_vars[key],
                font=("Segoe UI", 16, "bold"),
                bg=bg_col,
                fg=fg_col,
            ).pack(anchor="w")

        # --- Sección 3 y 4: Pestañas (Comparación Principal + Sin coincidencia de Destinos) ---
        self._notebook = ttk.Notebook(main_body)
        self._notebook.pack(fill="both", expand=True)

        self._tab_comp = tk.Frame(self._notebook, bg="#F4F6F9", padx=4, pady=6)
        self._tab_unmatched = tk.Frame(self._notebook, bg="#F4F6F9", padx=4, pady=6)
        self._notebook.add(self._tab_comp, text="Comparación Origen")
        self._notebook.add(self._tab_unmatched, text="Sin comparación en Origen (Destinos)")

        # === Pestaña 1: Comparación Principal ===
        filter_bar = tk.Frame(self._tab_comp, bg="#FFFFFF", bd=1, relief="solid", padx=12, pady=8)
        filter_bar.pack(fill="x", pady=(0, 8))

        tk.Label(filter_bar, text="Estado:", bg="#FFFFFF", fg="#334E68", font=("Segoe UI", 9, "bold")).pack(
            side="left"
        )
        estado_combo = ttk.Combobox(
            filter_bar,
            textvariable=self._filter_estado_var,
            values=[
                "Todos",
                ESTADO_PENDIENTE,
                ESTADO_TRASLADADA,
                ESTADO_DISCREPANCIA,
                ESTADO_ANULADO,
            ],
            state="readonly",
            width=25,
        )
        estado_combo.pack(side="left", padx=(6, 14))
        estado_combo.bind("<<ComboboxSelected>>", lambda _e: self._apply_table_filters())

        tk.Label(filter_bar, text="Contexto:", bg="#FFFFFF", fg="#334E68", font=("Segoe UI", 9, "bold")).pack(
            side="left"
        )
        self._context_combo = ttk.Combobox(
            filter_bar,
            textvariable=self._filter_contexto_var,
            state="readonly",
            width=20,
        )
        self._context_combo.pack(side="left", padx=(6, 14))
        self._context_combo.bind("<<ComboboxSelected>>", lambda _e: self._apply_table_filters())

        tk.Label(
            filter_bar,
            text="Buscar (RIF, cliente o comentario):",
            bg="#FFFFFF",
            fg="#334E68",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        search_entry = ttk.Entry(filter_bar, textvariable=self._search_var, width=32)
        search_entry.pack(side="left", padx=(6, 8))
        self._search_var.trace_add("write", lambda *_args: self._apply_table_filters())

        ttk.Button(filter_bar, text="Limpiar", command=self._clear_filters).pack(side="left")

        tk.Label(
            filter_bar,
            textvariable=self._count_var,
            bg="#FFFFFF",
            fg="#52606D",
            font=("Segoe UI", 9),
        ).pack(side="right")

        # --- Tabla Comparativa ---
        table_frame = tk.Frame(self._tab_comp, bg="#FFFFFF", bd=1, relief="solid")
        table_frame.pack(fill="both", expand=True)

        columns = (
            "estado",
            "contexto_origen",
            "contextos_cruce",
            "codigo",
            "fecha_creacion",
            "rif",
            "cliente",
            "canal",
            "estatus",
            "total",
            "comentario_limpio",
            "detalle",
        )
        self._tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="browse")

        headings = [
            ("estado", "Estado", 170),
            ("contexto_origen", "Contexto Origen", 130),
            ("contextos_cruce", "Contexto(s) Cruce", 160),
            ("codigo", "Código", 110),
            ("fecha_creacion", "Fecha Creación", 135),
            ("rif", "RIF / ID", 105),
            ("cliente", "Cliente", 200),
            ("canal", "Canal", 75),
            ("estatus", "Estatus", 85),
            ("total", "Total", 95),
            ("comentario_limpio", "Comentario @ / Ref", 240),
            ("detalle", "Detalle Comparación", 300),
        ]
        for col_id, text, width in headings:
            self._tree.heading(col_id, text=text, command=lambda c=col_id: self._sort_by_column(c))
            anchor = "e" if col_id == "total" else "w"
            self._tree.column(col_id, width=width, minwidth=70, anchor=anchor)

        for estado, (bg_col, fg_col) in TAG_COLORS.items():
            self._tree.tag_configure(estado, background=bg_col, foreground=fg_col)

        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self._tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self._tree.xview)
        self._tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self._tree.bind("<<TreeviewSelect>>", self._on_row_selected)

        # === Pestaña 2: Devoluciones de Agrofer / Roco 2013 sin comparación en origen ===
        unmatched_filter_bar = tk.Frame(
            self._tab_unmatched, bg="#FFFFFF", bd=1, relief="solid", padx=12, pady=8
        )
        unmatched_filter_bar.pack(fill="x", pady=(0, 8))

        tk.Label(
            unmatched_filter_bar,
            text="Contexto destino:",
            bg="#FFFFFF",
            fg="#334E68",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")
        self._unmatched_context_combo = ttk.Combobox(
            unmatched_filter_bar,
            textvariable=self._unmatched_contexto_var,
            state="readonly",
            width=20,
        )
        self._unmatched_context_combo.pack(side="left", padx=(6, 14))
        self._unmatched_context_combo.bind(
            "<<ComboboxSelected>>", lambda _e: self._apply_unmatched_filters()
        )

        tk.Label(
            unmatched_filter_bar,
            text="Buscar (RIF, cliente o comentario):",
            bg="#FFFFFF",
            fg="#334E68",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        unmatched_search_entry = ttk.Entry(
            unmatched_filter_bar, textvariable=self._unmatched_search_var, width=32
        )
        unmatched_search_entry.pack(side="left", padx=(6, 8))
        self._unmatched_search_var.trace_add(
            "write", lambda *_args: self._apply_unmatched_filters()
        )

        ttk.Button(
            unmatched_filter_bar, text="Limpiar", command=self._clear_unmatched_filters
        ).pack(side="left")

        tk.Label(
            unmatched_filter_bar,
            textvariable=self._unmatched_count_var,
            bg="#FFFFFF",
            fg="#52606D",
            font=("Segoe UI", 9),
        ).pack(side="right")

        unmatched_table_frame = tk.Frame(
            self._tab_unmatched, bg="#FFFFFF", bd=1, relief="solid"
        )
        unmatched_table_frame.pack(fill="both", expand=True)

        unmatched_cols = (
            "contexto",
            "codigo",
            "fecha_creacion",
            "rif",
            "cliente",
            "canal",
            "estatus",
            "total",
            "comentario_limpio",
            "motivo",
        )
        self._unmatched_tree = ttk.Treeview(
            unmatched_table_frame, columns=unmatched_cols, show="headings", selectmode="browse"
        )
        unmatched_headings = [
            ("contexto", "Contexto Destino", 140),
            ("codigo", "Código", 120),
            ("fecha_creacion", "Fecha Creación", 135),
            ("rif", "RIF / ID", 110),
            ("cliente", "Cliente", 210),
            ("canal", "Canal", 80),
            ("estatus", "Estatus", 90),
            ("total", "Total", 95),
            ("comentario_limpio", "Comentario @ / Ref", 250),
            ("motivo", "Motivo", 280),
        ]
        for col_id, text, width in unmatched_headings:
            self._unmatched_tree.heading(
                col_id, text=text, command=lambda c=col_id: self._sort_unmatched_by_column(c)
            )
            anchor = "e" if col_id == "total" else "w"
            self._unmatched_tree.column(col_id, width=width, minwidth=70, anchor=anchor)

        self._unmatched_tree.tag_configure("UNMATCHED", background="#E0F2FE", foreground="#0C4A6E")

        uy_scroll = ttk.Scrollbar(
            unmatched_table_frame, orient="vertical", command=self._unmatched_tree.yview
        )
        ux_scroll = ttk.Scrollbar(
            unmatched_table_frame, orient="horizontal", command=self._unmatched_tree.xview
        )
        self._unmatched_tree.configure(yscrollcommand=uy_scroll.set, xscrollcommand=ux_scroll.set)

        self._unmatched_tree.grid(row=0, column=0, sticky="nsew")
        uy_scroll.grid(row=0, column=1, sticky="ns")
        ux_scroll.grid(row=1, column=0, sticky="ew")
        unmatched_table_frame.rowconfigure(0, weight=1)
        unmatched_table_frame.columnconfigure(0, weight=1)

        self._unmatched_tree.bind("<<TreeviewSelect>>", self._on_unmatched_selected)

        # --- Barra de detalle inferior ---
        detail_bar = tk.Frame(main_body, bg="#E6ECF2", padx=12, pady=7, bd=1, relief="solid")
        detail_bar.pack(fill="x", pady=(8, 0))
        tk.Label(
            detail_bar,
            textvariable=self._detail_var,
            bg="#E6ECF2",
            fg="#102A43",
            font=("Segoe UI", 9),
            anchor="w",
            justify="left",
            wraplength=1240,
        ).pack(fill="x")

    def _refresh_context_labels(self) -> None:
        self.contexts = self.config_manager.load()
        origin_ctx = resolve_origin_context(self.contexts)
        dest_names = [ctx.nombre for ctx in self.contexts if ctx.id != origin_ctx.id]
        self._subtitle_var.set(
            f"Base: {origin_ctx.nombre} → {' / '.join(dest_names)} | "
            f"{self._rango_subtitle} | Exclusión automática de descuentos"
        )
        for idx, ctx in enumerate(self.contexts):
            role = "Origen" if ctx.id == origin_ctx.id else "Destino"
            self._context_title_vars[idx].set(f"{ctx.nombre} ({ctx.usuario}) [{role}]")
        context_names = ["Todos"] + [ctx.nombre for ctx in self.contexts]
        self._context_combo.configure(values=context_names)
        if self._filter_contexto_var.get() not in context_names:
            self._filter_contexto_var.set("Todos")

        unmatched_names = ["Todos"] + dest_names
        self._unmatched_context_combo.configure(values=unmatched_names)
        if self._unmatched_contexto_var.get() not in unmatched_names:
            self._unmatched_contexto_var.set("Todos")

        comp_count = f" ({len(self.last_result.rows)})" if self.last_result is not None else ""
        unm_count = (
            f" ({len(self.last_result.unmatched_targets)})"
            if self.last_result is not None
            else ""
        )
        self._notebook.tab(self._tab_comp, text=f"Comparación {origin_ctx.nombre}{comp_count}")
        self._notebook.tab(
            self._tab_unmatched,
            text=f"Sin cruce en {origin_ctx.nombre}: {' / '.join(dest_names)}{unm_count}",
        )

    def _open_config_modal(self) -> None:
        dlg = ConfigDialog(self.root, self.config_manager, mandatory=False)
        self.root.wait_window(dlg)
        if dlg.saved_contexts:
            self._refresh_context_labels()

    def _select_excel(self, idx: int) -> None:
        ctx_name = self.contexts[idx].nombre if idx < len(self.contexts) else f"Contexto {idx + 1}"
        file_path = filedialog.askopenfilename(
            parent=self.root,
            title=f"Seleccionar Excel para {ctx_name}",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm"), ("Todos los archivos", "*.*")],
        )
        if not file_path:
            return
        path_obj = Path(file_path)
        self.selected_files[idx] = path_obj
        self._file_label_vars[idx].set(f"✔ {path_obj.name}  ({path_obj.parent})")
        self._file_labels[idx].configure(fg="#0F5132")

    def _process_files(self) -> None:
        missing_idxs = [i + 1 for i, p in enumerate(self.selected_files) if p is None]
        if missing_idxs:
            messagebox.showwarning(
                "Faltan archivos",
                f"Debes cargar los 3 archivos Excel antes de procesar (falta Excel: {', '.join(map(str, missing_idxs))}).",
                parent=self.root,
            )
            return

        paths = [p for p in self.selected_files if p is not None]
        selected_mode = self._date_range_var.get()
        self.root.configure(cursor="watch")
        self.root.update_idletasks()
        try:
            result = compare_three_excels(
                self.contexts,
                paths,
                date_range_mode=selected_mode,
            )
        except (ExcelFormatError, FileNotFoundError, ValueError) as exc:
            messagebox.showerror("Error al procesar Excel", str(exc), parent=self.root)
            return
        except Exception as exc:
            messagebox.showerror("Error inesperado", f"Ocurrió un error procesando los archivos:\n{exc}", parent=self.root)
            return
        finally:
            self.root.configure(cursor="")

        self.last_result = result
        s = result.summary
        self._kpi_vars["semana"].set(str(s.total_leidos_semana))
        self._kpi_vars["descuentos"].set(str(s.descuentos_descartados))
        self._kpi_vars["pendientes"].set(str(s.pendientes_por_trasladar))
        self._kpi_vars["trasladadas"].set(str(s.ya_trasladadas))
        self._kpi_vars["discrepancias"].set(str(s.discrepancias))
        self._kpi_vars["anulados"].set(str(s.anulados_en_origen))
        self._kpi_vars["sin_cruce"].set(str(s.sin_cruce_destinos))

        self._export_btn.configure(state="normal")
        self._refresh_context_labels()
        self._apply_table_filters()
        self._apply_unmatched_filters()

        rango_desc = format_date_range_description(
            s.date_range_mode, s.fecha_inicio, s.fecha_fin, s.fecha_hoy
        )
        if s.fecha_inicio is not None and s.fecha_fin is not None and s.fecha_fin < s.fecha_inicio:
            messagebox.showinfo(
                "Semana actual sin días previos",
                f"Hoy es lunes ({s.fecha_hoy.strftime('%d/%m/%Y')}), por lo que la semana actual "
                "excluyendo hoy aún no tiene días anteriores para procesar.\n\n"
                "Puedes elegir 'Hasta ayer', 'Hasta el mes completo' o 'Revisar todos'.",
                parent=self.root,
            )
        elif s.total_leidos_semana == 0:
            messagebox.showinfo(
                "Sin registros en el rango seleccionado",
                f"No se encontraron registros dentro del rango evaluado:\n{rango_desc}.",
                parent=self.root,
            )
        else:
            destinos = " / ".join(s.contextos_destino_nombres) if s.contextos_destino_nombres else "destinos"
            self._detail_var.set(
                f"Comparación {s.contexto_origen_nombre} → {destinos} ({rango_desc}): "
                f"{s.total_leidos_semana} leídos en rango, {s.descuentos_descartados} descuentos descartados, "
                f"{s.devoluciones_validas} devoluciones de {s.contexto_origen_nombre} comparadas."
            )

    def _apply_table_filters(self) -> None:
        if self.last_result is None:
            return

        estado_sel = self._filter_estado_var.get()
        ctx_sel = self._filter_contexto_var.get()
        query = self._search_var.get().strip().lower()

        filtered: List[ComparisonRow] = []
        for row in self.last_result.rows:
            if estado_sel != "Todos" and row.estado != estado_sel:
                continue
            if ctx_sel != "Todos":
                crossed = any(
                    part.strip().startswith(f"{ctx_sel} (")
                    for part in row.contextos_cruce.split(",")
                )
                if row.contexto_origen != ctx_sel and not crossed:
                    continue
            if query:
                haystack = " ".join(
                    [
                        row.rif_original,
                        row.rif_norm,
                        row.cliente_nombre,
                        row.comentario_limpio,
                        row.comentario_original,
                        row.referencia,
                        row.codigo,
                    ]
                ).lower()
                if query not in haystack:
                    continue
            filtered.append(row)

        self._filtered_rows = filtered
        self._render_table(filtered)
        self._count_var.set(f"Mostrando {len(filtered)} de {len(self.last_result.rows)} devoluciones")

    def _render_table(self, rows: List[ComparisonRow]) -> None:
        self._tree.delete(*self._tree.get_children())
        self._row_by_item_id.clear()

        for row in rows:
            item_id = self._tree.insert(
                "",
                "end",
                values=(
                    row.estado,
                    row.contexto_origen,
                    row.contextos_cruce,
                    row.codigo,
                    row.fecha_creacion,
                    row.rif_original,
                    row.cliente_nombre,
                    row.canal_venta,
                    row.estatus,
                    f"{row.total:,.2f}",
                    row.comentario_limpio,
                    row.detalle,
                ),
                tags=(row.estado,),
            )
            self._row_by_item_id[item_id] = row

    def _clear_filters(self) -> None:
        self._filter_estado_var.set("Todos")
        self._filter_contexto_var.set("Todos")
        self._search_var.set("")
        self._apply_table_filters()

    def _sort_by_column(self, col_id: str) -> None:
        if not self._filtered_rows:
            return
        reverse = self._sort_reverse.get(col_id, False)
        self._sort_reverse[col_id] = not reverse

        key_map = {
            "estado": lambda r: r.estado,
            "contexto_origen": lambda r: r.contexto_origen,
            "contextos_cruce": lambda r: r.contextos_cruce,
            "codigo": lambda r: r.codigo,
            "fecha_creacion": lambda r: r.fecha_creacion,
            "rif": lambda r: r.rif_norm,
            "cliente": lambda r: r.cliente_nombre.lower(),
            "canal": lambda r: r.canal_venta,
            "estatus": lambda r: r.estatus,
            "total": lambda r: r.total,
            "comentario_limpio": lambda r: r.comentario_limpio.lower(),
            "detalle": lambda r: r.detalle.lower(),
        }
        self._filtered_rows.sort(key=key_map[col_id], reverse=reverse)
        self._render_table(self._filtered_rows)

    def _on_row_selected(self, _event: tk.Event) -> None:
        selection = self._tree.selection()
        if not selection:
            return
        row = self._row_by_item_id.get(selection[0])
        if not row:
            return
        self._detail_var.set(
            f"[{row.estado}] {row.contexto_origen} | Código: {row.codigo} | "
            f"RIF: {row.rif_original} (norm: {row.rif_norm}) | Total: {row.total:,.2f} | "
            f"Comentario original: {row.comentario_original or 'N/D'} | {row.detalle}"
        )

    def _apply_unmatched_filters(self) -> None:
        if self.last_result is None:
            return

        ctx_sel = self._unmatched_contexto_var.get()
        query = self._unmatched_search_var.get().strip().lower()

        filtered: List[UnmatchedTargetRow] = []
        for row in self.last_result.unmatched_targets:
            if ctx_sel != "Todos" and row.contexto_nombre != ctx_sel:
                continue
            if query:
                haystack = " ".join(
                    [
                        row.contexto_nombre,
                        row.rif_original,
                        row.rif_norm,
                        row.cliente_nombre,
                        row.comentario_limpio,
                        row.comentario_original,
                        row.referencia,
                        row.codigo,
                    ]
                ).lower()
                if query not in haystack:
                    continue
            filtered.append(row)

        self._filtered_unmatched = filtered
        self._render_unmatched_table(filtered)
        self._unmatched_count_var.set(
            f"Mostrando {len(filtered)} de {len(self.last_result.unmatched_targets)} sin cruce"
        )

    def _render_unmatched_table(self, rows: List[UnmatchedTargetRow]) -> None:
        self._unmatched_tree.delete(*self._unmatched_tree.get_children())
        self._unmatched_by_item_id.clear()

        for row in rows:
            item_id = self._unmatched_tree.insert(
                "",
                "end",
                values=(
                    row.contexto_nombre,
                    row.codigo,
                    row.fecha_creacion,
                    row.rif_original,
                    row.cliente_nombre,
                    row.canal_venta,
                    row.estatus,
                    f"{row.total:,.2f}",
                    row.comentario_limpio,
                    row.motivo,
                ),
                tags=("UNMATCHED",),
            )
            self._unmatched_by_item_id[item_id] = row

    def _clear_unmatched_filters(self) -> None:
        self._unmatched_contexto_var.set("Todos")
        self._unmatched_search_var.set("")
        self._apply_unmatched_filters()

    def _sort_unmatched_by_column(self, col_id: str) -> None:
        if not self._filtered_unmatched:
            return
        reverse = self._unmatched_sort_reverse.get(col_id, False)
        self._unmatched_sort_reverse[col_id] = not reverse

        key_map = {
            "contexto": lambda r: r.contexto_nombre,
            "codigo": lambda r: r.codigo,
            "fecha_creacion": lambda r: r.fecha_creacion,
            "rif": lambda r: r.rif_norm,
            "cliente": lambda r: r.cliente_nombre.lower(),
            "canal": lambda r: r.canal_venta,
            "estatus": lambda r: r.estatus,
            "total": lambda r: r.total,
            "comentario_limpio": lambda r: r.comentario_limpio.lower(),
            "motivo": lambda r: r.motivo.lower(),
        }
        self._filtered_unmatched.sort(key=key_map[col_id], reverse=reverse)
        self._render_unmatched_table(self._filtered_unmatched)

    def _on_unmatched_selected(self, _event: tk.Event) -> None:
        selection = self._unmatched_tree.selection()
        if not selection:
            return
        row = self._unmatched_by_item_id.get(selection[0])
        if not row:
            return
        self._detail_var.set(
            f"[SIN CRUCE] {row.contexto_nombre} | Código: {row.codigo} | "
            f"RIF: {row.rif_original} (norm: {row.rif_norm}) | Total: {row.total:,.2f} | "
            f"Comentario original: {row.comentario_original or 'N/D'} | {row.motivo}"
        )

    def _export_excel(self) -> None:
        if self.last_result is None:
            return

        rows_to_export = self.last_result.rows
        unmatched_to_export = self.last_result.unmatched_targets
        is_filtered = (
            len(self._filtered_rows) != len(self.last_result.rows)
            or len(self._filtered_unmatched) != len(self.last_result.unmatched_targets)
        )
        if is_filtered:
            choice = messagebox.askyesnocancel(
                "Exportar tabla comparativa",
                f"Tienes filtros activos ({len(self._filtered_rows)}/{len(self.last_result.rows)} en comparación, "
                f"{len(self._filtered_unmatched)}/{len(self.last_result.unmatched_targets)} sin cruce).\n\n"
                "• Sí: Exportar solo las filas filtradas visibles.\n"
                "• No: Exportar todas las devoluciones.",
                parent=self.root,
            )
            if choice is None:
                return
            if choice:
                rows_to_export = self._filtered_rows
                unmatched_to_export = self._filtered_unmatched

        s = self.last_result.summary
        if s.date_range_mode == RANGO_TODOS or s.fecha_inicio is None or s.fecha_fin is None:
            default_name = f"Comparacion_Devoluciones_Todos_{s.fecha_hoy.strftime('%Y-%m-%d')}.xlsx"
        elif s.fecha_fin >= s.fecha_inicio:
            default_name = (
                f"Comparacion_Devoluciones_{s.fecha_inicio.strftime('%Y-%m-%d')}_a_{s.fecha_fin.strftime('%Y-%m-%d')}.xlsx"
            )
        else:
            default_name = f"Comparacion_Devoluciones_{s.fecha_hoy.strftime('%Y-%m-%d')}.xlsx"
        dest_path = filedialog.asksaveasfilename(
            parent=self.root,
            title="Guardar comparación en Excel",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Archivo Excel", "*.xlsx")],
        )
        if not dest_path:
            return

        try:
            saved_path = export_comparison_to_excel(
                self.last_result,
                dest_path,
                rows_to_export=rows_to_export,
                unmatched_to_export=unmatched_to_export,
            )
        except Exception as exc:
            messagebox.showerror("Error al exportar", f"No se pudo guardar el archivo:\n{exc}", parent=self.root)
            return

        messagebox.showinfo(
            "Exportación exitosa",
            f"Archivo Excel generado correctamente:\n{saved_path}",
            parent=self.root,
        )
