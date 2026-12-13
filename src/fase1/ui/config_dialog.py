"""Ventana modal de configuración inicial y edición de los 3 usuarios/claves de Mobilvendor."""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk
from typing import List, Optional

from ..config_manager import ConfigManager, ContextConfig


class ConfigDialog(tk.Toplevel):
    """Modal para capturar, visualizar y modificar credenciales de los 3 contextos."""

    def __init__(
        self,
        parent: tk.Misc,
        config_manager: ConfigManager,
        mandatory: bool = False,
    ) -> None:
        super().__init__(parent)
        self.config_manager = config_manager
        self.mandatory = mandatory
        self.saved_contexts: Optional[List[ContextConfig]] = None

        self.title(
            "Configuración Inicial Obligatoria — Mobilvendor"
            if mandatory
            else "Configuración — Usuarios y Claves (Mobilvendor)"
        )
        self.resizable(False, False)
        self.configure(bg="#F4F6F9")

        self._show_passwords_var = tk.BooleanVar(value=False)
        self._name_vars: List[tk.StringVar] = []
        self._user_vars: List[tk.StringVar] = []
        self._pass_vars: List[tk.StringVar] = []
        self._pass_entries: List[ttk.Entry] = []

        self._build_ui()
        self._load_existing()

        # En Windows, transient() sobre un root oculto (withdraw) oculta también el Toplevel.
        if parent.winfo_viewable() and parent.state() != "withdrawn":
            self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self._center_window()
        self.deiconify()
        self.lift()
        self.focus_force()

    def _build_ui(self) -> None:
        container = tk.Frame(self, bg="#F4F6F9", padx=20, pady=16)
        container.pack(fill="both", expand=True)

        header_text = (
            "Configura los 3 contextos de Mobilvendor para continuar"
            if self.mandatory
            else "Usuarios y claves guardados localmente (3 contextos)"
        )
        tk.Label(
            container,
            text=header_text,
            font=("Segoe UI", 12, "bold"),
            bg="#F4F6F9",
            fg="#1E3A5F",
        ).pack(anchor="w")

        tk.Label(
            container,
            text=(
                "Estos datos se almacenan localmente en JSON para identificar cada empresa "
                "y dejar preparada la futura automatización web."
            ),
            font=("Segoe UI", 9),
            bg="#F4F6F9",
            fg="#52606D",
            wraplength=520,
            justify="left",
        ).pack(anchor="w", pady=(4, 12))

        for idx in range(1, 4):
            card = tk.LabelFrame(
                container,
                text=f" Contexto {idx} ",
                font=("Segoe UI", 10, "bold"),
                bg="#FFFFFF",
                fg="#1E3A5F",
                padx=12,
                pady=10,
                bd=1,
                relief="solid",
            )
            card.pack(fill="x", pady=6)

            name_var = tk.StringVar()
            user_var = tk.StringVar()
            pass_var = tk.StringVar()
            self._name_vars.append(name_var)
            self._user_vars.append(user_var)
            self._pass_vars.append(pass_var)

            tk.Label(card, text="Nombre / Etiqueta:", bg="#FFFFFF", fg="#334E68", font=("Segoe UI", 9)).grid(
                row=0, column=0, sticky="w", pady=4, padx=(0, 8)
            )
            ttk.Entry(card, textvariable=name_var, width=42).grid(row=0, column=1, sticky="ew", pady=4)

            tk.Label(card, text="Usuario:", bg="#FFFFFF", fg="#334E68", font=("Segoe UI", 9)).grid(
                row=1, column=0, sticky="w", pady=4, padx=(0, 8)
            )
            ttk.Entry(card, textvariable=user_var, width=42).grid(row=1, column=1, sticky="ew", pady=4)

            tk.Label(card, text="Clave:", bg="#FFFFFF", fg="#334E68", font=("Segoe UI", 9)).grid(
                row=2, column=0, sticky="w", pady=4, padx=(0, 8)
            )
            pass_entry = ttk.Entry(card, textvariable=pass_var, width=42, show="*")
            pass_entry.grid(row=2, column=1, sticky="ew", pady=4)
            self._pass_entries.append(pass_entry)

            card.columnconfigure(1, weight=1)

        options_frame = tk.Frame(container, bg="#F4F6F9")
        options_frame.pack(fill="x", pady=(8, 12))

        ttk.Checkbutton(
            options_frame,
            text="Mostrar contraseñas",
            variable=self._show_passwords_var,
            command=self._toggle_password_visibility,
        ).pack(side="left")

        btn_frame = tk.Frame(container, bg="#F4F6F9")
        btn_frame.pack(fill="x")

        cancel_text = "Salir" if self.mandatory else "Cancelar"
        ttk.Button(btn_frame, text=cancel_text, command=self._on_cancel).pack(side="right", padx=(8, 0))

        save_btn = tk.Button(
            btn_frame,
            text="Guardar Configuración",
            command=self._on_save,
            bg="#1E3A5F",
            fg="#FFFFFF",
            activebackground="#162D4A",
            activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padx=16,
            pady=6,
            cursor="hand2",
        )
        save_btn.pack(side="right")

    def _load_existing(self) -> None:
        contexts = self.config_manager.load()
        for idx, ctx in enumerate(contexts):
            self._name_vars[idx].set(ctx.nombre)
            self._user_vars[idx].set(ctx.usuario)
            self._pass_vars[idx].set(ctx.clave)

    def _toggle_password_visibility(self) -> None:
        show_char = "" if self._show_passwords_var.get() else "*"
        for entry in self._pass_entries:
            entry.configure(show=show_char)

    def _on_save(self) -> None:
        contexts: List[ContextConfig] = []
        for idx in range(3):
            nombre = self._name_vars[idx].get().strip()
            usuario = self._user_vars[idx].get().strip()
            clave = self._pass_vars[idx].get().strip()
            if not nombre or not usuario or not clave:
                messagebox.showwarning(
                    "Campos incompletos",
                    f"Completa el Nombre, Usuario y Clave del Contexto {idx + 1}.",
                    parent=self,
                )
                return
            contexts.append(ContextConfig(id=idx + 1, nombre=nombre, usuario=usuario, clave=clave))

        try:
            self.config_manager.save(contexts)
        except Exception as exc:
            messagebox.showerror("Error al guardar", str(exc), parent=self)
            return

        self.saved_contexts = contexts
        messagebox.showinfo(
            "Configuración guardada",
            "Los 3 usuarios y claves se guardaron correctamente.",
            parent=self,
        )
        self.destroy()

    def _on_cancel(self) -> None:
        if self.mandatory:
            confirm = messagebox.askyesno(
                "Configuración requerida",
                "Debes configurar los 3 usuarios y claves para usar la aplicación.\n"
                "¿Deseas salir del programa?",
                parent=self,
            )
            if not confirm:
                return
        self.saved_contexts = None
        self.destroy()

    def _center_window(self) -> None:
        self.update_idletasks()
        w = self.winfo_reqwidth()
        h = self.winfo_reqheight()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        x = max(0, (screen_w - w) // 2)
        y = max(0, (screen_h - h) // 2)
        self.geometry(f"+{x}+{y}")
