import os
import sys
import subprocess
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from logger import logger

def resolve_target_directory(option: str, custom_path: str = "") -> str:
    """Resuelve la ruta absoluta según la opción seleccionada."""
    user_home = os.path.expanduser("~")
    
    standard_paths = {
        "Desktop": os.path.join(user_home, "Desktop"),
        "Documents": os.path.join(user_home, "Documents"),
        "Downloads": os.path.join(user_home, "Downloads"),
    }

    if option in standard_paths:
        return standard_paths[option]
    elif option == "Otra ruta":
        path = custom_path.strip()
        return path if path else os.getcwd()
    
    return os.getcwd()

def get_contrast_text_color(hex_color: str) -> str:
    """Retorna '#000000' (negro) o '#FFFFFF' (blanco) según el brillo del fondo."""
    hex_color = hex_color.lstrip('#')
    if len(hex_color) != 6:
        return "#000000"
    
    r = int(hex_color[0:2], 16)
    g = int(hex_color[2:4], 16)
    b = int(hex_color[4:6], 16)
    
    luminance = (0.299 * r + 0.587 * g + 0.114 * b)
    return "#000000" if luminance > 140 else "#FFFFFF"

def generate_excel_file(
    filename: str, 
    target_dir: str = "", 
    title_text: str = "REPORTE DE CÁLCULOS", 
    num_cols: int = 4, 
    num_rows: int = 5,
    cell_color_hex: str = "#4A90E2",
    border_color_hex: str = "#CCCCCC"
) -> str:
    """Crea una matriz de Excel de dimensiones (W columnas x H filas) con fondo, bordes y texto personalizables."""
    if not filename.strip():
        filename = "calculos_bot.xlsx"
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    if not target_dir:
        target_dir = os.getcwd()

    num_cols = max(1, int(num_cols))
    num_rows = max(1, int(num_rows))

    os.makedirs(target_dir, exist_ok=True)
    filepath = os.path.abspath(os.path.join(target_dir, filename))

    clean_hex = cell_color_hex.lstrip("#").upper()
    if len(clean_hex) == 6:
        clean_hex = "FF" + clean_hex

    clean_border_hex = border_color_hex.lstrip("#").upper()
    if len(clean_border_hex) == 6:
        clean_border_hex = "FF" + clean_border_hex

    logger.info(f"Generando matriz {num_cols}x{num_rows} [Fondo: #{clean_hex}, Borde: #{clean_border_hex}] en: '{filepath}'")

    try:
        wb = openpyxl.Workbook()
        ws = wb.active

        assert ws is not None, "No se pudo inicializar la hoja activa de Excel"
        ws.title = "Matriz Creada"

        # Título superior
        ws["A1"] = title_text
        ws["A1"].font = Font(size=14, bold=True, color="1F4E79")
        ws["A1"].alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 30.0

        # Configuración de bordes dinámicos
        grid_border = Border(
            left=Side(style='thin', color=clean_border_hex),
            right=Side(style='thin', color=clean_border_hex),
            top=Side(style='thin', color=clean_border_hex),
            bottom=Side(style='thin', color=clean_border_hex)
        )

        # Encabezados
        ws.append([]) 
        headers = [f"Col {i}" for i in range(1, num_cols + 1)]
        ws.append(headers)

        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for col_idx in range(1, num_cols + 1):
            cell = ws.cell(row=3, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = grid_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

        # Formato de celdas internas
        cell_fill = PatternFill(start_color=clean_hex, end_color=clean_hex, fill_type="solid")
        text_contrast_hex = get_contrast_text_color(cell_color_hex).lstrip("#")
        cell_font = Font(color=text_contrast_hex, bold=True)

        for r in range(1, num_rows + 1):
            row_data = [f"R{r}-C{c}" for c in range(1, num_cols + 1)]
            ws.append(row_data)
            row_idx = ws.max_row
            ws.row_dimensions[row_idx].height = 25.0

            for col_idx in range(1, num_cols + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.fill = cell_fill
                cell.font = cell_font
                cell.border = grid_border
                cell.alignment = Alignment(horizontal="center", vertical="center")

        # Ancho de columnas
        for col_idx in range(1, num_cols + 1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = 16.0

        wb.save(filepath)
        logger.info(f"Excel generado exitosamente en: '{filepath}'")
        return filepath

    except Exception as e:
        logger.error(f"Error crítico al generar Excel en '{filepath}': {e}", exc_info=True)
        raise e

def open_excel_file(filename: str, target_dir: str = "") -> str:
    """Abre el archivo Excel desde la ruta especificada."""
    if not filename.endswith(".xlsx"):
        filename += ".xlsx"

    filepath = os.path.abspath(os.path.join(target_dir if target_dir else os.getcwd(), filename))
    logger.info(f"Solicitud para abrir el archivo Excel: '{filepath}'")

    if not os.path.exists(filepath):
        err_msg = f"El archivo '{os.path.basename(filepath)}' no existe en '{os.path.dirname(filepath)}'."
        logger.warning(f"Fallo al abrir archivo: {err_msg}")
        raise FileNotFoundError(err_msg)

    try:
        if sys.platform == "win32":
            os.startfile(filepath)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", filepath])
        else:
            subprocess.Popen(["xdg-open", filepath])

        logger.info(f"Archivo Excel '{filepath}' abierto correctamente.")
        return filepath
    except Exception as e:
        logger.error(f"Error al abrir el archivo Excel '{filepath}': {e}", exc_info=True)
        raise e