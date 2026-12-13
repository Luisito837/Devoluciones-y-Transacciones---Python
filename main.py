"""Punto de entrada principal para la Fase 1 del Comparador de Devoluciones Mobilvendor."""

from __future__ import annotations

import tkinter as tk

from src.fase1.ui.main_window import MainWindow


def main() -> None:
    root = tk.Tk()
    MainWindow(root)
    if root.winfo_exists():
        root.mainloop()


if __name__ == "__main__":
    main()
