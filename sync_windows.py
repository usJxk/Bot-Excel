import threading
import subprocess
import sys
from typing import Callable, Any

class WindowSyncManager:
    """Maneja la sincronización de tareas de la interfaz gráfica y subprocesos."""

    def __init__(self):
        self._active_threads: list[threading.Thread] = []

    def run_async(self, target_func: Callable[..., Any], on_complete: Callable[[Any], None] | None = None, *args: Any) -> None:
        """Ejecuta una función pesada en segundo plano para no bloquear Tkinter."""
        def worker():
            try:
                result = target_func(*args)
                if on_complete:
                    on_complete(result)
            except Exception as e:
                if on_complete:
                    on_complete(e)

        thread = threading.Thread(target=worker, daemon=True)
        self._active_threads.append(thread)
        thread.start()

    @staticmethod
    def sync_system_focus(window_title: str) -> bool:
        """Sincroniza o trae al frente una ventana por título (Windows/Linux/Mac)."""
        if sys.platform == "win32":
            try:
                # Comando PowerShell rápido para reenfocar procesos si fuera necesario
                cmd = f'powershell "(New-Object -ComObject WScript.Shell).AppActivate(\'{window_title}\')"'
                subprocess.run(cmd, shell=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return True
            except Exception:
                return False
        return False