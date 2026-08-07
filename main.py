import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, colorchooser
from typing import Any

import actions
import help_command
from sync_windows import WindowSyncManager
from logger import logger

def resource_path(relative_path: str) -> str:
    """Obtiene la ruta absoluta al recurso, compatible con entorno de desarrollo y PyInstaller."""
    base_path = getattr(sys, '_MEIPASS', os.path.abspath("."))
    return os.path.join(base_path, relative_path)

class ExcelBotGUI:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel Bot Professional - Con Vista Previa")
        self.root.geometry("880x620")
        self.root.resizable(True, True)

        logger.info("Inicializando la interfaz gráfica principal ExcelBotGUI.")

        icon_path = resource_path("icono.ico")
        if os.path.exists(icon_path):
            try:
                self.root.iconbitmap(icon_path)
            except Exception as e:
                logger.warning(f"No se pudo establecer el icono de la ventana: {e}")

        self.syncer = WindowSyncManager()

        # Variables de control
        self.title_var = tk.StringVar(value="MI REPORTE PERSONALIZADO")
        self.filename_var = tk.StringVar(value="calculos_bot.xlsx")
        self.cols_var = tk.StringVar(value="4")
        self.rows_var = tk.StringVar(value="5")
        self.location_var = tk.StringVar(value="Desktop")
        self.custom_path_var = tk.StringVar(value="")
        self.selected_color = "#4A90E2"         # Color de fondo de celdas
        self.selected_border_color = "#1F4E79"  # Color de bordes por defecto

        # Vincular cambios de texto con la vista previa
        self.cols_var.trace_add("write", self._update_preview_event)
        self.rows_var.trace_add("write", self._update_preview_event)
        self.title_var.trace_add("write", self._update_preview_event)

        self._setup_ui()
        self._update_preview()

    def _setup_ui(self):
        container = ttk.Frame(self.root, padding=15)
        container.pack(fill="both", expand=True)

        left_frame = ttk.Frame(container, padding=(0, 0, 15, 0))
        left_frame.pack(side="left", fill="both", expand=False, padx=(0, 10))

        right_frame = ttk.LabelFrame(container, text=" 👁️ Vista Previa en Tiempo Real ", padding=10)
        right_frame.pack(side="right", fill="both", expand=True)

        # --- SECCIÓN IZQUIERDA: CONTROLES ---
        ttk.Label(left_frame, text="🤖 Configuración", font=("Arial", 12, "bold")).pack(anchor="w", pady=(0, 8))

        # 1. Título superior
        ttk.Label(left_frame, text="Título superior de la hoja:").pack(anchor="w")
        ttk.Entry(left_frame, textvariable=self.title_var, width=38).pack(fill="x", pady=(2, 8))

        # 2. Dimensiones
        dim_frame = ttk.LabelFrame(left_frame, text=" Dimensiones Matriz (W x H) ", padding=8)
        dim_frame.pack(fill="x", pady=(0, 8))

        ttk.Label(dim_frame, text="Columnas (W):").grid(row=0, column=0, sticky="w", padx=3, pady=3)
        ttk.Entry(dim_frame, textvariable=self.cols_var, width=8).grid(row=0, column=1, padx=3, pady=3)

        ttk.Label(dim_frame, text="Filas (H):").grid(row=1, column=0, sticky="w", padx=3, pady=3)
        ttk.Entry(dim_frame, textvariable=self.rows_var, width=8).grid(row=1, column=1, padx=3, pady=3)

        # 3. Selector de Colores (Fondo y Bordes)
        color_frame = ttk.LabelFrame(left_frame, text=" Estilo de Celdas ", padding=8)
        color_frame.pack(fill="x", pady=(0, 8))

        self.btn_color = tk.Button(
            color_frame, 
            text="🎨 Color Fondo Celdas", 
            bg=self.selected_color, 
            fg="white", 
            font=("Arial", 9, "bold"),
            command=self._handle_pick_color
        )
        self.btn_color.pack(fill="x", pady=2)

        self.btn_border_color = tk.Button(
            color_frame, 
            text="✏️ Color de Bordes", 
            bg=self.selected_border_color, 
            fg="white", 
            font=("Arial", 9, "bold"),
            command=self._handle_pick_border_color
        )
        self.btn_border_color.pack(fill="x", pady=2)

        self.lbl_color_hex = ttk.Label(
            color_frame, 
            text=f"Fondo: {self.selected_color} | Borde: {self.selected_border_color}"
        )
        self.lbl_color_hex.pack(anchor="w", pady=(4, 0))

        # 4. Ubicación y Nombre
        ttk.Label(left_frame, text="Nombre del archivo:").pack(anchor="w")
        ttk.Entry(left_frame, textvariable=self.filename_var, width=38).pack(fill="x", pady=(2, 6))

        ttk.Label(left_frame, text="Ubicación de guardado:").pack(anchor="w")
        options = ["Desktop", "Documents", "Downloads", "Otra ruta"]
        self.combo_location = ttk.Combobox(left_frame, textvariable=self.location_var, values=options, state="readonly")
        self.combo_location.pack(fill="x", pady=(2, 4))
        self.combo_location.bind("<<ComboboxSelected>>", self._on_location_change)

        path_frame = ttk.Frame(left_frame)
        path_frame.pack(fill="x", pady=(2, 8))

        self.entry_custom = ttk.Entry(path_frame, textvariable=self.custom_path_var, state="disabled")
        self.entry_custom.pack(side="left", fill="x", expand=True, padx=(0, 4))

        self.btn_browse = ttk.Button(path_frame, text="📁", width=4, command=self._handle_browse, state="disabled")
        self.btn_browse.pack(side="right")

        # Botones de Acción
        self.btn_gen = ttk.Button(left_frame, text="⚡ Generar Excel Definitivo", command=self._handle_generate)
        self.btn_gen.pack(fill="x", pady=3)

        ttk.Button(left_frame, text="📂 Abrir en el Sistema", command=self._handle_open).pack(fill="x", pady=3)
        ttk.Button(left_frame, text="❓ Ayuda", command=self._handle_help).pack(fill="x", pady=3)

        self.lbl_status = ttk.Label(left_frame, text="Estado: Listo", foreground="gray")
        self.lbl_status.pack(anchor="w", pady=(6, 0))

        # --- SECCIÓN DERECHA: VISTA PREVIA ---
        preview_container = ttk.Frame(right_frame)
        preview_container.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(preview_container, bg="#F0F0F0", highlightthickness=1, highlightbackground="#CCCCCC")
        hbar = ttk.Scrollbar(preview_container, orient="horizontal", command=self.canvas.xview)
        vbar = ttk.Scrollbar(preview_container, orient="vertical", command=self.canvas.yview)

        self.canvas.configure(xscrollcommand=hbar.set, yscrollcommand=vbar.set)

        hbar.pack(side="bottom", fill="x")
        vbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

    def _handle_pick_color(self):
        """Abre la paleta de colores para elegir el fondo de celda."""
        color = colorchooser.askcolor(initialcolor=self.selected_color, title="Elegir color de fondo para las celdas")
        if color[1]:
            self.selected_color = color[1]
            self.btn_color.config(bg=self.selected_color, fg=actions.get_contrast_text_color(self.selected_color))
            self._update_color_label()
            self._update_preview()

    def _handle_pick_border_color(self):
        """Abre la paleta de colores para elegir el borde de celda."""
        color = colorchooser.askcolor(initialcolor=self.selected_border_color, title="Elegir color para los bordes")
        if color[1]:
            self.selected_border_color = color[1]
            self.btn_border_color.config(bg=self.selected_border_color, fg=actions.get_contrast_text_color(self.selected_border_color))
            self._update_color_label()
            self._update_preview()

    def _update_color_label(self):
        self.lbl_color_hex.config(text=f"Fondo: {self.selected_color} | Borde: {self.selected_border_color}")

    def _update_preview_event(self, *args):
        self._update_preview()

    def _update_preview(self):
        """Dibuja la matriz en el canvas con color de fondo, bordes y texto dinámicos."""
        if not hasattr(self, "canvas"):
            return

        self.canvas.delete("all")

        try:
            w = int(self.cols_var.get())
            h = int(self.rows_var.get())
            if w < 1 or h < 1:
                return
        except ValueError:
            return

        title_text = self.title_var.get() or "SIN TÍTULO"
        
        cell_w = 70
        cell_h = 28
        start_x = 20
        start_y = 20

        text_color = actions.get_contrast_text_color(self.selected_color)

        # Título superior
        self.canvas.create_text(
            start_x, start_y, 
            text=f"📑 {title_text}", 
            anchor="nw", 
            font=("Arial", 11, "bold"), 
            fill="#1F4E79"
        )

        current_y = start_y + 30

        # Encabezados
        for c in range(w):
            x1 = start_x + (c * cell_w)
            y1 = current_y
            x2 = x1 + cell_w
            y2 = y1 + cell_h
            
            self.canvas.create_rectangle(x1, y1, x2, y2, fill="#1F4E79", outline=self.selected_border_color, width=2)
            self.canvas.create_text((x1 + x2)/2, (y1 + y2)/2, text=f"Col {c+1}", fill="#FFFFFF", font=("Arial", 8, "bold"))

        current_y += cell_h

        # Celdas con fondo y borde dinámicos
        for r in range(h):
            for c in range(w):
                x1 = start_x + (c * cell_w)
                y1 = current_y + (r * cell_h)
                x2 = x1 + cell_w
                y2 = y1 + cell_h

                self.canvas.create_rectangle(x1, y1, x2, y2, fill=self.selected_color, outline=self.selected_border_color, width=1.5)
                self.canvas.create_text((x1 + x2)/2, (y1 + y2)/2, text=f"R{r+1}-C{c+1}", fill=text_color, font=("Arial", 7, "bold"))

        total_w = start_x + (w * cell_w) + 40
        total_h = current_y + (h * cell_h) + 40
        self.canvas.config(scrollregion=(0, 0, total_w, total_h))

    def _on_location_change(self, event=None):
        if self.location_var.get() == "Otra ruta":
            self.entry_custom.config(state="normal")
            self.btn_browse.config(state="normal")
            self.entry_custom.focus()
        else:
            self.entry_custom.config(state="disabled")
            self.btn_browse.config(state="disabled")

    def _handle_browse(self):
        selected_dir = filedialog.askdirectory(title="Seleccionar carpeta de destino")
        if selected_dir:
            self.custom_path_var.set(selected_dir)
            logger.info(f"Carpeta seleccionada mediante filedialog: '{selected_dir}'")

    def _get_target_directory(self) -> str:
        return actions.resolve_target_directory(
            self.location_var.get(),
            self.custom_path_var.get()
        )

    def _handle_generate(self):
        try:
            num_cols = int(self.cols_var.get())
            num_rows = int(self.rows_var.get())
            if num_cols < 1 or num_rows < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("Error de entrada", "Las columnas (W) y filas (H) deben ser enteros mayores a 0.")
            return

        target_dir = self._get_target_directory()
        filename = self.filename_var.get()
        title_text = self.title_var.get()

        logger.info(f"Acción del usuario: Generar Matriz ({num_cols}x{num_rows}) Fondo: {self.selected_color} Borde: {self.selected_border_color} en '{target_dir}'")

        self.lbl_status.config(text="Procesando en segundo plano...", foreground="orange")
        self.btn_gen.config(state="disabled")

        self.syncer.run_async(
            actions.generate_excel_file,
            self._on_generate_complete,
            filename,
            target_dir,
            title_text,
            num_cols,
            num_rows,
            self.selected_color,
            self.selected_border_color
        )

    def _on_generate_complete(self, result: Any):
        self.btn_gen.config(state="normal")
        if isinstance(result, Exception):
            logger.error(f"Fallo reportado a la UI: {result}")
            self.lbl_status.config(text="Error al generar", foreground="red")
            messagebox.showerror("Error", f"No se pudo generar el archivo:\n{result}")
        else:
            logger.info(f"Éxito reportado a la UI. Guardado en '{result}'")
            self.lbl_status.config(text="Matriz generada con éxito", foreground="green")
            messagebox.showinfo("Éxito", f"Excel guardado en:\n{result}")

    def _handle_open(self):
        target_dir = self._get_target_directory()
        filename = self.filename_var.get()

        logger.info(f"Acción del usuario: Abrir Excel ('{filename}') desde '{target_dir}'")
        try:
            actions.open_excel_file(filename, target_dir)
            self.lbl_status.config(text="Archivo abierto", foreground="blue")
        except Exception as e:
            messagebox.showerror("Aviso", str(e))

    def _handle_help(self):
        logger.info("Acción del usuario: Clic en Ayuda")
        help_command.show_help_dialog(self.root)

if __name__ == "__main__":
    logger.info("================ Aplicación Excel Bot Iniciada ================")
    root = tk.Tk()
    app = ExcelBotGUI(root)
    root.mainloop()
    logger.info("================ Aplicación Excel Bot Cerrada ================")