# -*- coding: utf-8 -*-
"""Lanzador supervisado para PROGRAMA GESTION 4.

Desde V119A el supervisor no solo espera la salida del proceso hijo: también
vigila si el proceso sigue vivo pero la ventana deja de existir/verse. Si la
ventana desaparece sin cierre normal, registra el motivo y reinicia el hijo.
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path

# ====================== V119UY2: compatibilidad EXE PyInstaller ======================
def _is_frozen_exe_v119uy2() -> bool:
    return bool(getattr(sys, "frozen", False))


def _app_dir_v119uy2() -> Path:
    if _is_frozen_exe_v119uy2():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir_v119uy2() -> Path:
    # En PyInstaller onedir los archivos agregados como datas suelen quedar en sys._MEIPASS.
    try:
        return Path(getattr(sys, "_MEIPASS", str(_app_dir_v119uy2()))).resolve()
    except Exception:
        return _app_dir_v119uy2()


_APP_DIR = _app_dir_v119uy2()
_RESOURCE_DIR = _resource_dir_v119uy2()
_MAIN = _RESOURCE_DIR / "gestorfacturaa_pro03_paso3d.py"
if not _MAIN.exists():
    _MAIN = _APP_DIR / "gestorfacturaa_pro03_paso3d.py"
_VERSION = "PRO_16_FIX_V119VD2_INSTALADOR_ICONO_ACCESOS_FIX"
# ====================== FIN V119UY2: compatibilidad EXE PyInstaller ======================


def _base_dir() -> Path:
    appdata = os.environ.get("APPDATA") or ""
    if appdata:
        return Path(appdata) / "GestionVaritambo"
    return _APP_DIR


def _crash_dir() -> Path:
    path = _base_dir() / "LOGS" / "CRASH"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _fatal_flag_path() -> Path:
    return _crash_dir() / "desactivar_tareas_fondo_v119if.flag"

def _marcar_fallo_fatal(rc: int, detalle: str = "") -> None:
    try:
        _fatal_flag_path().write_text(
            datetime.now().strftime("%Y-%m-%d %H:%M:%S") + f" | returncode={rc} | " + str(detalle or "") + "\n",
            encoding="utf-8",
            errors="replace",
        )
    except Exception:
        pass


def _log(evento: str, detalle: str = "") -> None:
    try:
        path = _crash_dir() / "supervisor_v119a.txt"
        with path.open("a", encoding="utf-8", errors="replace") as fh:
            fh.write("\n" + "=" * 90 + "\n")
            fh.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " | " + str(evento or "") + "\n")
            if detalle:
                fh.write(str(detalle) + "\n")
    except Exception:
        pass
    try:
        path_old = _crash_dir() / "supervisor_v118zzz.txt"
        with path_old.open("a", encoding="utf-8", errors="replace") as fh:
            fh.write("\n" + "=" * 90 + "\n")
            fh.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " | V119A_" + str(evento or "") + "\n")
            if detalle:
                fh.write(str(detalle) + "\n")
    except Exception:
        pass


# ====================== V119IH: backup automático externo al proceso Tkinter ======================
def _backup_dir_v119ih() -> Path:
    path = _base_dir() / "BACKUPS" / "SISTEMA"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _backup_marker_v119ih() -> Path:
    return _backup_dir_v119ih() / "estado_backup_v118zzu.json"


def _backup_log_v119ih(evento: str, detalle: str = "") -> None:
    linea = datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " | " + str(evento or "") + " | " + str(detalle or "") + "\n"
    for name in ("backup_auto_v119ih.txt", "backup_auto_v119ig.txt", "backup_auto_v118zzu.txt"):
        try:
            path = _crash_dir() / name
            with path.open("a", encoding="utf-8", errors="replace") as fh:
                if name == "backup_auto_v118zzu.txt":
                    fh.write(linea.replace(" | ", " | V119IH_", 1))
                else:
                    fh.write(linea)
        except Exception:
            pass


def _backup_read_marker_v119ih() -> dict:
    try:
        p = _backup_marker_v119ih()
        if p.exists():
            import json
            return json.loads(p.read_text(encoding="utf-8", errors="replace")) or {}
    except Exception as exc:
        _backup_log_v119ih("MARKER_READ_ERROR", type(exc).__name__ + ": " + str(exc))
    return {}


def _backup_write_marker_v119ih(data: dict) -> None:
    try:
        import json
        p = _backup_marker_v119ih()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(dict(data or {}), ensure_ascii=False, indent=2), encoding="utf-8", errors="replace")
    except Exception as exc:
        _backup_log_v119ih("MARKER_WRITE_ERROR", type(exc).__name__ + ": " + str(exc))


def _backup_list_auto_today_v119ih() -> list[Path]:
    today = datetime.now().strftime("%Y%m%d")
    try:
        return sorted(_backup_dir_v119ih().glob(f"BACKUP_AUTOMATICO_BACKEND_{today}_*.zip"), key=lambda p: p.stat().st_mtime, reverse=True)
    except Exception:
        return []


def _backup_needed_v119ih() -> tuple[bool, str]:
    try:
        marker = _backup_read_marker_v119ih()
        last = marker.get("last_success") or {}
        if str(last.get("motivo") or "") == "automatico" and str(last.get("date") or "") == datetime.now().strftime("%Y-%m-%d"):
            p = Path(str(last.get("path") or ""))
            if p.exists() and p.stat().st_size > 0:
                return False, "Ya existe backup automático correcto de hoy."
        autos = _backup_list_auto_today_v119ih()
        if autos:
            return False, "Ya se encontró backup automático de hoy en carpeta."
    except Exception as exc:
        _backup_log_v119ih("AUTO_NEED_CHECK_ERROR", type(exc).__name__ + ": " + str(exc))
    return True, "No hay backup automático correcto de hoy."


def _backup_lock_path_v119ih() -> Path:
    return _backup_dir_v119ih() / "backup_automatico_v119ih_externo.lock"


def _backup_acquire_lock_v119ih() -> bool:
    p = _backup_lock_path_v119ih()
    try:
        if p.exists() and time.time() - p.stat().st_mtime > 10800:
            p.unlink(missing_ok=True)
    except Exception:
        pass
    try:
        fd = os.open(str(p), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        with os.fdopen(fd, "w", encoding="utf-8", errors="replace") as fh:
            fh.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S") + f" | pid={os.getpid()}\n")
        return True
    except FileExistsError:
        return False
    except Exception as exc:
        _backup_log_v119ih("LOCK_ERROR", type(exc).__name__ + ": " + str(exc))
        return False


def _backup_release_lock_v119ih() -> None:
    try:
        _backup_lock_path_v119ih().unlink(missing_ok=True)
    except Exception:
        pass


def _backup_cleanup_old_auto_v119ih(keep: int = 14) -> None:
    try:
        rows = sorted(_backup_dir_v119ih().glob("BACKUP_AUTOMATICO_BACKEND_*.zip"), key=lambda p: p.stat().st_mtime, reverse=True)
        for p in rows[int(keep):]:
            try:
                p.unlink()
                _backup_log_v119ih("AUTO_BACKUP_ANTIGUO_ELIMINADO", str(p))
            except Exception as exc:
                _backup_log_v119ih("AUTO_BACKUP_NO_ELIMINADO", f"{p} | {type(exc).__name__}: {exc}")
    except Exception:
        pass


def _backup_worker_v119ih() -> int:
    # Este proceso NO importa Tkinter ni abre la app. Si falla nativamente, no tumba la ventana principal.
    if not _backup_acquire_lock_v119ih():
        _backup_log_v119ih("AUTO_BACKUP_OMITIDO", "Existe lock de backup externo; se evita duplicado.")
        return 0
    try:
        needed, msg = _backup_needed_v119ih()
        _backup_log_v119ih("AUTO_BACKUP_CHECK", msg)
        if not needed:
            return 0
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out = _backup_dir_v119ih() / f"BACKUP_AUTOMATICO_BACKEND_{stamp}.zip"
        _backup_log_v119ih("BACKUP_INICIO", f"motivo=automatico_externo | salida={out}")
        try:
            sys.path.insert(0, str(_APP_DIR))
            sys.path.insert(0, str(_RESOURCE_DIR))
            from gv_data_backend import create_data_backend
            backend = create_data_backend()
            result_path = Path(backend.create_backup_zip(output_path=str(out)))
        except Exception as exc:
            _backup_log_v119ih("BACKUP_ERROR", type(exc).__name__ + ": " + str(exc))
            marker = _backup_read_marker_v119ih()
            err = {
                "ok": False,
                "motivo": "automatico",
                "generated_at": datetime.now().isoformat(timespec="seconds"),
                "error": type(exc).__name__ + ": " + str(exc),
                "version": "PRO_16_FIX_V119UJ2_SYNC_AUTO_SIN_CONGELAR_UI",
            }
            hist = list(marker.get("history") or [])
            hist.insert(0, err)
            marker.update({"version": err["version"], "last_error": err, "history": hist[:25]})
            _backup_write_marker_v119ih(marker)
            return 2
        try:
            import json, zipfile
            with zipfile.ZipFile(result_path, "a", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("BACKUP_SISTEMA/backup_info_v119ih.json", json.dumps({
                    "version": "PRO_16_FIX_V119UJ2_SYNC_AUTO_SIN_CONGELAR_UI",
                    "motivo": "automatico_externo",
                    "generated_at": datetime.now().isoformat(timespec="seconds"),
                    "base_dir": str(_base_dir()),
                    "app_dir": str(_APP_DIR),
                    "nota": "Backup automático ejecutado fuera del proceso Tkinter por sistema.py.",
                }, ensure_ascii=False, indent=2))
            with zipfile.ZipFile(result_path, "r") as zf:
                bad = zf.testzip()
                if bad:
                    raise RuntimeError("ZIP generado con error en: " + str(bad))
        except Exception as exc:
            _backup_log_v119ih("BACKUP_VERIFY_ERROR", type(exc).__name__ + ": " + str(exc))
            return 3
        stat = result_path.stat()
        row = {
            "ok": True,
            "motivo": "automatico",
            "path": str(result_path.resolve()),
            "size": int(stat.st_size),
            "generated_at": datetime.now().isoformat(timespec="seconds"),
            "date": datetime.now().strftime("%Y-%m-%d"),
            "version": "PRO_16_FIX_V119UJ2_SYNC_AUTO_SIN_CONGELAR_UI",
        }
        marker = _backup_read_marker_v119ih()
        hist = list(marker.get("history") or [])
        hist.insert(0, row)
        marker.update({"version": row["version"], "last_success": row, "last_error": "", "history": hist[:25]})
        _backup_write_marker_v119ih(marker)
        _backup_cleanup_old_auto_v119ih(keep=14)
        _backup_log_v119ih("AUTO_BACKUP_OK", f"path={row['path']} | size={row['size']}")
        return 0
    except Exception as exc:
        _backup_log_v119ih("AUTO_BACKUP_ERROR", type(exc).__name__ + ": " + str(exc))
        return 4
    finally:
        _backup_release_lock_v119ih()


def _programar_backup_externo_v119ih(delay_seconds: int = 180) -> None:
    def _launcher() -> None:
        try:
            delay = max(30, int(delay_seconds or 180))
            _backup_log_v119ih("AUTO_BACKUP_EXTERNO_PROGRAMADO", f"delay_seconds={delay}")
            time.sleep(delay)
            if _is_frozen_exe_v119uy2():
                cmd = [sys.executable, "--auto-backup-v119ih-worker"]
            else:
                cmd = [sys.executable, str(Path(__file__).resolve()), "--auto-backup-v119ih-worker"]
            env = os.environ.copy()
            env["PG4_BACKUP_EXTERNO_V119IH"] = "1"
            _backup_log_v119ih("AUTO_BACKUP_EXTERNO_LANZADO", "cmd=" + " ".join(cmd))
            proc = subprocess.run(cmd, cwd=str(_APP_DIR), env=env, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900)
            if proc.stdout:
                _backup_log_v119ih("AUTO_BACKUP_EXTERNO_STDOUT", proc.stdout[-1500:])
            if proc.stderr:
                _backup_log_v119ih("AUTO_BACKUP_EXTERNO_STDERR", proc.stderr[-1500:])
            _backup_log_v119ih("AUTO_BACKUP_EXTERNO_FIN", f"returncode={proc.returncode}")
        except subprocess.TimeoutExpired:
            _backup_log_v119ih("AUTO_BACKUP_EXTERNO_TIMEOUT", "Se superaron 900 segundos; se abandona el proceso de backup externo.")
        except Exception as exc:
            _backup_log_v119ih("AUTO_BACKUP_EXTERNO_ERROR", type(exc).__name__ + ": " + str(exc))
    try:
        threading.Thread(target=_launcher, daemon=True).start()
    except Exception as exc:
        _backup_log_v119ih("AUTO_BACKUP_EXTERNO_NO_PROGRAMADO", type(exc).__name__ + ": " + str(exc))
# ====================== FIN V119IH: backup automático externo ======================



def _read_text(path: Path, max_chars: int = 4000) -> str:
    try:
        if path.exists():
            return path.read_text(encoding="utf-8", errors="replace")[-max_chars:]
    except Exception:
        pass
    return ""


def _mtime_age(path: Path) -> float | None:
    try:
        if path.exists():
            return max(0.0, time.time() - path.stat().st_mtime)
    except Exception:
        pass
    return None


def _leer_ultimo_estado() -> str:
    return _read_text(_crash_dir() / "ultimo_estado_v118zzn.txt")


def _leer_estado_ventana() -> str:
    txt = _read_text(_crash_dir() / "estado_ventana_v119a.txt")
    if txt:
        return txt
    return _read_text(_crash_dir() / "estado_ventana_v118zzz.txt")


def _pump_stream(stream, log_name: str) -> None:
    try:
        out_path = _crash_dir() / log_name
        with out_path.open("a", encoding="utf-8", errors="replace") as fh:
            while True:
                line = stream.readline()
                if not line:
                    break
                try:
                    fh.write(line); fh.flush()
                except Exception:
                    pass
                try:
                    if log_name.endswith("stdout.log"):
                        sys.stdout.write(line); sys.stdout.flush()
                    else:
                        sys.stderr.write(line); sys.stderr.flush()
                except Exception:
                    pass
    except Exception as exc:
        _log("PUMP_STREAM_ERROR", type(exc).__name__ + ": " + str(exc))


def _visible_windows_for_pid(pid: int) -> list[str]:
    if os.name != "nt":
        return []
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        titles: list[str] = []

        EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

        def callback(hwnd, lparam):
            try:
                if not user32.IsWindowVisible(hwnd):
                    return True
                proc_id = wintypes.DWORD()
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(proc_id))
                if int(proc_id.value) != int(pid):
                    return True
                length = user32.GetWindowTextLengthW(hwnd)
                buff = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buff, length + 1)
                title = (buff.value or "").strip()
                # Una ventana minimizada sigue contando como visible. Una ventana sin título
                # también cuenta si Windows la informa visible para ese proceso.
                titles.append(title or "(ventana visible sin título)")
            except Exception:
                pass
            return True

        user32.EnumWindows(EnumWindowsProc(callback), 0)
        return titles
    except Exception:
        return []


def _terminar_hijo(proc: subprocess.Popen, motivo: str, detalle: str = "") -> int:
    try:
        _log("HIJO_TERMINAR", str(motivo or "") + ("\n" + str(detalle) if detalle else ""))
    except Exception:
        pass
    try:
        proc.terminate()
    except Exception:
        pass
    try:
        return int(proc.wait(timeout=12) or 0)
    except Exception:
        pass
    try:
        proc.kill()
    except Exception:
        pass
    try:
        return int(proc.wait(timeout=8) or 0)
    except Exception:
        return 97


def _ejecutar_hijo() -> int:
    env = os.environ.copy()
    env["PG4_SUPERVISOR"] = "1"
    env["PG4_SUPERVISOR_VERSION"] = _VERSION
    env["PG4_SAFE_MODE_V119IF"] = "1"
    env["PG4_SUPERVISOR_PASSIVE_V119IL"] = "1"
    env["PG4_AUTO_BACKUP_SAFE_V119IG"] = "0"
    env["PG4_AUTO_BACKUP_EXTERNAL_V119IH"] = "1"
    env["PG4_SUPERVISOR_PARENT_PID"] = str(os.getpid())
    env["PYTHONUNBUFFERED"] = "1"
    cmd = [sys.executable, str(_MAIN)]
    _log("HIJO_INICIO", "cmd=" + " ".join(cmd))
    proc = subprocess.Popen(
        cmd,
        cwd=str(_APP_DIR),
        env=env,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
    )
    threads = []
    if proc.stdout is not None:
        t = threading.Thread(target=_pump_stream, args=(proc.stdout, "supervisor_hijo_stdout.log"), daemon=True)
        t.start(); threads.append(t)
    if proc.stderr is not None:
        t = threading.Thread(target=_pump_stream, args=(proc.stderr, "supervisor_hijo_stderr.log"), daemon=True)
        t.start(); threads.append(t)

    inicio = time.time()
    primer_ventana_visible = False
    sin_ventana_desde: float | None = None
    ultimo_log_watchdog = 0.0
    supervisor_pasivo = True

    while True:
        rc = proc.poll()
        if rc is not None:
            for t in threads:
                try:
                    t.join(timeout=1.5)
                except Exception:
                    pass
            return int(rc or 0)

        ahora = time.time()
        estado_ventana = _leer_estado_ventana()
        ultimo_estado = _leer_ultimo_estado()
        edad_estado_ventana = _mtime_age(_crash_dir() / "estado_ventana_v119a.txt")
        edad_proceso = _mtime_age(_crash_dir() / "proceso_hijo_v119a.txt")
        if supervisor_pasivo:
            ventanas = []
            hay_ventana_visible = True
            primer_ventana_visible = True
            sin_ventana_desde = None
        else:
            ventanas = _visible_windows_for_pid(proc.pid)
            hay_ventana_visible = bool(ventanas) if os.name == "nt" else True
            if hay_ventana_visible:
                primer_ventana_visible = True
                sin_ventana_desde = None
            else:
                if sin_ventana_desde is None:
                    sin_ventana_desde = ahora

        # Caso fuerte: el propio estado de la app dice que había sesión activa y la ventana raíz
        # no existe o está inaccesible. Se reinicia para recuperar la aplicación.
        if (not supervisor_pasivo) and "sesion_operativa=True" in estado_ventana and (
            "root_exists=False" in estado_ventana or "root_exists_error=" in estado_ventana
        ):
            detalle = "ESTADO_VENTANA:\n" + estado_ventana + "\nULTIMO_ESTADO:\n" + ultimo_estado
            return _terminar_hijo(proc, "root_no_existe_reportado_por_hijo", detalle) or 88

        # Windows: si alguna vez hubo ventana visible y después no queda ninguna ventana visible
        # del proceso durante varios segundos, para el usuario el programa se cerró/ocultó.
        if (not supervisor_pasivo) and os.name == "nt" and primer_ventana_visible and not hay_ventana_visible:
            segundos_sin = ahora - (sin_ventana_desde or ahora)
            if segundos_sin >= 20:
                detalle = (
                    f"pid={proc.pid} | segundos_sin_ventana={segundos_sin:.1f}\n"
                    f"ESTADO_VENTANA:\n{estado_ventana}\nULTIMO_ESTADO:\n{ultimo_estado}"
                )
                return _terminar_hijo(proc, "sin_ventanas_visibles", detalle) or 88

        # Si nunca aparece estado de ventana desde mainloop y ya pasó mucho tiempo, el hijo
        # probablemente quedó vivo sin UI útil. Esto se registra y se reinicia.
        if (not supervisor_pasivo) and os.name == "nt" and not primer_ventana_visible and (ahora - inicio) >= 180:
            detalle = (
                f"pid={proc.pid} | no_aparecio_ventana_visible_en_segundos={ahora-inicio:.1f}\n"
                f"edad_estado_ventana={edad_estado_ventana}\nedad_proceso_hijo={edad_proceso}\n"
                f"ESTADO_VENTANA:\n{estado_ventana}\nULTIMO_ESTADO:\n{ultimo_estado}"
            )
            return _terminar_hijo(proc, "sin_ventana_visible_en_arranque", detalle) or 88

        if ahora - ultimo_log_watchdog >= 30:
            ultimo_log_watchdog = ahora
            _log(
                "WATCHDOG_HIJO_VIVO",
                f"pid={proc.pid} | modo_pasivo_v119il={supervisor_pasivo} | ventanas_visibles={'pasivo' if supervisor_pasivo else (len(ventanas) if os.name == 'nt' else 'n/a')} | "
                f"primer_ventana_visible={primer_ventana_visible} | "
                f"edad_estado_ventana={edad_estado_ventana} | edad_proceso_hijo={edad_proceso}"
            )
        time.sleep(5.0)




# ====================== V119II: backup automático externo PRE-ARRANQUE ======================
def _backup_prearranque_v119ii() -> None:
    """Ejecuta el backup automático diario antes de abrir la app Tkinter.

    Objetivo: conservar backup automático, pero sin procesos/hilos de backup en paralelo
    con la ventana principal. Si falla, se registra y se continúa con el arranque.
    """
    try:
        _backup_log_v119ih("V119II_PREARRANQUE_INICIO", "Se revisa/genera backup automático antes de iniciar la ventana principal.")
        if _is_frozen_exe_v119uy2():
            cmd = [sys.executable, "--auto-backup-v119ih-worker"]
        else:
            cmd = [sys.executable, str(Path(__file__).resolve()), "--auto-backup-v119ih-worker"]
        env = os.environ.copy()
        env["PG4_BACKUP_PREARRANQUE_V119II"] = "1"
        env["PG4_BACKUP_EXTERNO_V119IH"] = "1"
        proc = subprocess.run(
            cmd,
            cwd=str(_APP_DIR),
            env=env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=900,
        )
        if proc.stdout:
            _backup_log_v119ih("V119II_PREARRANQUE_STDOUT", proc.stdout[-1500:])
        if proc.stderr:
            _backup_log_v119ih("V119II_PREARRANQUE_STDERR", proc.stderr[-1500:])
        _backup_log_v119ih("V119II_PREARRANQUE_FIN", f"returncode={proc.returncode}")
    except subprocess.TimeoutExpired:
        _backup_log_v119ih("V119II_PREARRANQUE_TIMEOUT", "Se superaron 900 segundos; se continúa abriendo el programa sin backup.")
    except BaseException as exc:
        _backup_log_v119ih("V119II_PREARRANQUE_ERROR", type(exc).__name__ + ": " + str(exc))
# ====================== FIN V119II: backup automático externo PRE-ARRANQUE ======================

def _ejecutar_main_embebido_v119uy2() -> int:
    """Ejecuta la app principal dentro del EXE PyInstaller.

    En un EXE congelado sys.executable ya no es un interprete Python normal.
    Por eso no se debe lanzar [sys.executable, gestorfacturaa...py].
    Se ejecuta el archivo principal con runpy, manteniendo las variables de entorno
    que usa el programa para modo seguro/supervisor pasivo.
    """
    import runpy
    try:
        sys.path.insert(0, str(_RESOURCE_DIR))
        sys.path.insert(0, str(_APP_DIR))
    except Exception:
        pass
    os.environ["PG4_SUPERVISOR"] = "1"
    os.environ["PG4_SUPERVISOR_VERSION"] = _VERSION
    os.environ["PG4_SAFE_MODE_V119IF"] = "1"
    os.environ["PG4_SUPERVISOR_PASSIVE_V119IL"] = "1"
    os.environ["PG4_AUTO_BACKUP_SAFE_V119IG"] = "0"
    os.environ["PG4_AUTO_BACKUP_EXTERNAL_V119IH"] = "1"
    os.environ["PG4_SUPERVISOR_PARENT_PID"] = str(os.getpid())
    os.environ["PYTHONUNBUFFERED"] = "1"
    _log("MODO_EXE_FROZEN_V119UY2", f"main={_MAIN} | app_dir={_APP_DIR} | resource_dir={_RESOURCE_DIR}")
    runpy.run_path(str(_MAIN), run_name="__main__")
    return 0


def main() -> int:
    if "--auto-backup-v119ih-worker" in sys.argv:
        return _backup_worker_v119ih()
    if "--directo" in sys.argv:
        import runpy
        _log("MODO_DIRECTO", "Se ejecuta sin supervisor por parámetro --directo.")
        runpy.run_path(str(_MAIN), run_name="__main__")
        return 0
    if _is_frozen_exe_v119uy2():
        _log("EXE_FROZEN_INICIO", _VERSION + " | sin subproceso hijo para evitar relanzar el mismo EXE")
        # V_FIX_EXE_ARRANQUE_LENTO: antes esto bloqueaba la apertura de la
        # ventana (hasta 900s) esperando un backup que en el EXE implica
        # relanzar una copia entera del programa como subproceso, mucho más
        # pesada de levantar que "python.exe script.py" en modo código. Ahora
        # corre en paralelo, sin retrasar la apertura de la ventana principal.
        threading.Thread(target=_backup_prearranque_v119ii, daemon=True).start()
        return _ejecutar_main_embebido_v119uy2()

    _log("SUPERVISOR_INICIO", _VERSION + " | modo_pasivo_v119il=True")
    threading.Thread(target=_backup_prearranque_v119ii, daemon=True).start()
    reinicios = 0
    max_reinicios = 3
    while True:
        inicio = time.time()
        try:
            rc = _ejecutar_hijo()
        except KeyboardInterrupt:
            _log("SUPERVISOR_KEYBOARD_INTERRUPT", "Se interrumpió desde teclado.")
            return 130
        except Exception as exc:
            rc = 99
            _log("SUPERVISOR_EXCEPTION", type(exc).__name__ + ": " + str(exc))
        duracion = time.time() - inicio
        ultimo_estado = _leer_ultimo_estado()
        estado_ventana = _leer_estado_ventana()
        detalle = f"returncode={rc} | duracion_seg={duracion:.1f} | reinicios={reinicios}"
        if ultimo_estado:
            detalle += "\nULTIMO_ESTADO:\n" + ultimo_estado
        if estado_ventana:
            detalle += "\nESTADO_VENTANA:\n" + estado_ventana
        _log("HIJO_SALIO", detalle)
        if rc in (3221225477, -1073741819):
            _marcar_fallo_fatal(rc, "Salida fatal tipo access violation; V119IL supervisor pasivo activo, backup pre-arranque, sin sondeos de ventana.")
            _log("FALLO_FATAL_ACCESS_VIOLATION", f"returncode={rc}; V119IL: supervisor pasivo activo; backup pre-arranque; sin BNA automático ni sondeos externos de ventana.")
        if rc == 0:
            _log("SUPERVISOR_FIN_NORMAL", "El programa terminó con código 0. No se reinicia.")
            return 0
        if "cierre_solicitado=True" in ultimo_estado or "cierre_solicitado=True" in estado_ventana:
            _log("SUPERVISOR_FIN_CON_CIERRE_SOLICITADO", "El último estado indica cierre solicitado. No se reinicia.")
            return rc
        reinicios += 1
        if reinicios > max_reinicios:
            _log("SUPERVISOR_SIN_MAS_REINICIOS", "Se alcanzó el máximo de reinicios automáticos.")
            return rc
        espera = min(10, 2 + reinicios * 2)
        _log("SUPERVISOR_REINICIO_AUTOMATICO", f"El proceso hijo salió o fue recuperado por watchdog. Reintento {reinicios}/{max_reinicios} en {espera}s.")
        time.sleep(espera)


if __name__ == "__main__":
    raise SystemExit(main())
