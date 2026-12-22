"""Instrumentación de arranque para apps Tkinter.

Uso mínimo:
    from debug_arranque import instalar_debug_arranque, dbg, marcar_ventana_modal
    instalar_debug_arranque()

Luego dentro del arranque:
    dbg('inicio _main')
    app = GestorApp()
    dbg('GestorApp creado')
    app.mainloop()

Y dentro de __init__:
    dbg('antes de super().__init__')
    super().__init__()
    dbg('despues de super().__init__')

También se puede usar:
    marcar_ventana_modal(ventana, self)
para forzar visibilidad de login/diálogos.
"""

from __future__ import annotations

import faulthandler
import os
import sys
import threading
from datetime import datetime
from pathlib import Path
from typing import Optional

_DEBUG_LOG = Path("debug_arranque_log.txt")
_TRACE_DUMP = Path("arranque_debug_trace.txt")
_INSTALADO = False


def _timestamp() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def dbg(msg: str) -> None:
    """Escribe una marca de tiempo al log de arranque."""
    try:
        with _DEBUG_LOG.open("a", encoding="utf-8") as f:
            f.write(f"{_timestamp()} | {msg}\n")
            f.flush()
    except Exception:
        pass


class _TeeStderr:
    """Duplica stderr a consola y archivo para no perder tracebacks."""

    def __init__(self, original, extra_stream):
        self.original = original
        self.extra_stream = extra_stream

    def write(self, data):
        try:
            self.original.write(data)
            self.original.flush()
        except Exception:
            pass
        try:
            self.extra_stream.write(data)
            self.extra_stream.flush()
        except Exception:
            pass

    def flush(self):
        try:
            self.original.flush()
        except Exception:
            pass
        try:
            self.extra_stream.flush()
        except Exception:
            pass

    def fileno(self):
        try:
            return self.extra_stream.fileno()
        except Exception:
            pass
        try:
            return self.original.fileno()
        except Exception:
            pass
        raise OSError("stderr duplicado sin fileno disponible")


_TRACE_FILE_HANDLE = None


def instalar_debug_arranque(segundos: int = 20, repeat: bool = True) -> None:
    """Activa faulthandler y redirige stderr a archivo.

    - genera debug_arranque_log.txt con marcas dbg(...)
    - genera arranque_debug_trace.txt con traceback silencioso si se cuelga
    """
    global _INSTALADO, _TRACE_FILE_HANDLE
    if _INSTALADO:
        return
    _INSTALADO = True

    dbg("instalar_debug_arranque: inicio")

    try:
        _TRACE_FILE_HANDLE = _TRACE_DUMP.open("a", encoding="utf-8")
        sys.stderr = _TeeStderr(sys.stderr, _TRACE_FILE_HANDLE)
        dbg("instalar_debug_arranque: stderr duplicado")
    except Exception as e:
        dbg(f"instalar_debug_arranque: no se pudo duplicar stderr: {e!r}")

    try:
        faulthandler.enable(all_threads=True, file=sys.stderr)
        dbg("instalar_debug_arranque: faulthandler.enable OK")
    except Exception as e:
        dbg(f"instalar_debug_arranque: faulthandler.enable ERROR: {e!r}")

    try:
        faulthandler.dump_traceback_later(segundos, repeat=repeat, file=sys.stderr)
        dbg(f"instalar_debug_arranque: dump_traceback_later OK ({segundos}s repeat={repeat})")
    except Exception as e:
        dbg(f"instalar_debug_arranque: dump_traceback_later ERROR: {e!r}")

    _instalar_excepthook()
    _marcar_hilo_principal()


def desinstalar_debug_arranque() -> None:
    try:
        faulthandler.cancel_dump_traceback_later()
    except Exception:
        pass
    dbg("desinstalar_debug_arranque")


def _instalar_excepthook() -> None:
    def _hook(exc_type, exc, tb):
        dbg(f"EXCEPCION NO CAPTURADA: {exc_type.__name__}: {exc}")
        import traceback

        traceback.print_exception(exc_type, exc, tb, file=sys.stderr)

    sys.excepthook = _hook
    dbg("instalar_debug_arranque: sys.excepthook OK")


def _marcar_hilo_principal() -> None:
    t = threading.current_thread()
    dbg(f"hilo principal: nombre={t.name!r} ident={t.ident}")


def marcar_ventana_modal(ventana, parent: Optional[object] = None) -> None:
    """Compatibilidad histórica.

    Desde V119VF las ventanas internas del programa no deben bloquear al resto.
    Se mantiene el foco visual, pero se evita dejar un grab activo.
    """
    try:
        if parent is not None:
            ventana.transient(parent)
    except Exception as e:
        dbg(f"marcar_ventana_modal transient ERROR: {e!r}")
    else:
        dbg("marcar_ventana_modal transient OK")

    try:
        ventana.lift()
        ventana.focus_force()
        try:
            ventana.attributes("-topmost", False)
        except Exception:
            pass
        try:
            current = ventana.grab_current()
            if current is not None:
                current.grab_release()
        except Exception:
            pass
    except Exception as e:
        dbg(f"marcar_ventana_modal focus/no-bloqueo ERROR: {e!r}")
    else:
        dbg("marcar_ventana_modal OK sin grab/topmost")

def limpiar_logs_previos() -> None:
    for p in (_DEBUG_LOG, _TRACE_DUMP):
        try:
            if p.exists():
                p.unlink()
        except Exception:
            pass


def log_bloque(nombre: str):
    """Context manager simple para rodear bloques de arranque.

    Ejemplo:
        with log_bloque('cargar config'):
            ...
    """
    class _Ctx:
        def __enter__(self):
            dbg(f"INICIO: {nombre}")
            return self

        def __exit__(self, exc_type, exc, tb):
            if exc_type:
                dbg(f"ERROR EN {nombre}: {exc_type.__name__}: {exc}")
            else:
                dbg(f"FIN: {nombre}")
            return False

    return _Ctx()
