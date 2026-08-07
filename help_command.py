import tkinter as tk
from tkinter import ttk

def show_help_dialog(parent):
    """Abre una ventana modal con instrucciones de uso del bot."""
    help_win = tk.Toplevel(parent)
    help_win.title("Ayuda & Documentación")
    help_win.geometry("380x240")
    help_win.resizable(False, False)
    help_win.grab_set()  # Mantiene el foco en la ventana modal

    frame = ttk.Frame(help_win, padding=15)
    frame.pack(fill="both", expand=True)

    ttk.Label(frame, text="📖 Guía del Bot", font=("Arial", 11, "bold")).pack(anchor="w", pady=(0, 8))

    help_text = (
        "1. Generar Excel: Procesa los datos matemáticos y genera el archivo .xlsx con colores dinámicos.\n\n"
        "2. Abrir Excel: Abre el archivo generado usando el software por defecto de tu sistema.\n\n"
        "Librerías integradas: tkinter, openpyxl, math, os, subprocess."
    )

    msg_box = tk.Text(frame, wrap="word", height=6, relief="flat", bg=parent.cget("bg"))
    msg_box.insert("1.0", help_text)
    msg_box.config(state="disabled")
    msg_box.pack(fill="both", expand=True)

    ttk.Button(frame, text="Cerrar", command=help_win.destroy).pack(pady=(10, 0))