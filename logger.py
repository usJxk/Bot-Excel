import logging
import os

LOG_FILE = "bot.log"

def setup_logger() -> logging.Logger:
    """Configura y retorna el logger principal del bot."""
    logger = logging.getLogger("ExcelBot")
    logger.setLevel(logging.INFO)

    # Evitar duplicar handlers si ya está configurado
    if logger.hasHandlers():
        return logger

    # Formato con fecha, hora, nivel de log, archivo, línea y mensaje
    formatter = logging.Formatter(
        "[%(asctime)s] [%(levelname)s] [%(filename)s:%(lineno)d] - %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )

    # Handler para guardar en archivo local 'bot.log'
    file_handler = logging.FileHandler(LOG_FILE, encoding="utf-8")
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(formatter)

    # Handler para mostrar logs en la consola
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

    return logger

# Instancia global reutilizable
logger = setup_logger()