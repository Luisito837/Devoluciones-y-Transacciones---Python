import tkinter as tk
from tkinter import messagebox

def popup(titulo: str, mensaje: str) -> None:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showinfo(titulo, mensaje)
    root.destroy()

def error(titulo: str, mensaje: str) -> None:
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    messagebox.showerror(titulo, mensaje)
    root.destroy()

class Splash:
    def __init__(self, master):
        self.root = master
        self.win = None

    def iniciar(self, texto="Intentando conexión..."):
        self.win = tk.Toplevel(self.root)
        self.win.overrideredirect(True)
        self.win.attributes('-topmost', True)
        self.root.withdraw()
        self.win.configure(bg="#2c3e50")

        # Centrar
        self.win.update_idletasks()
        w, h = 300, 80
        x = (self.root.winfo_screenwidth() - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.win.geometry(f"{w}x{h}+{x}+{y}")

        tk.Label(self.win, text=texto,
                 bg="#2c3e50", fg="white",
                 font=("Arial", 12)).pack(pady=15)

        self.win.update()  # Pinta antes de continuar

    def destruir(self):
        if self.win and self.win.winfo_exists():
            self.win.destroy()
            self.win = None