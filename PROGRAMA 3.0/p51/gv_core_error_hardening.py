# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import sys
import tempfile
import threading
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any

from gv_core_config import APP_DIR, BASE_DIR, CARPETA_BACKUPS, CARPETA_LOGS
from gv_core_logs import list_recent_logs, log_event, summarize_logs
from gv_core_packaging import current_release_info

ERROR_HARDENING_RELEASE_ID = 'PRO_10_PASO10F_V87'
ERROR_HARDENING_TITLE = 'PRO_10 Paso 10F - cierre técnico de versión madura'
ERROR_HARDENING_BASE_ZIP = 'PRO_10_PASO10E_endurecimiento_errores_v86.zip'

CARPETA_ERRORES = os.path.join(BASE_DIR, 'ERRORES')
CARPETA_REPORTES_ERRORES = os.path.join(BASE_DIR, 'REPORTES', 'ENDURECIMIENTO_ERRORES')

_ORIGINAL_SYS_EXCEPTHOOK = getattr(sys, 'excepthook', None)
_ORIGINAL_THREADING_EXCEPTHOOK = getattr(threading, 'excepthook', None)


def _now() -> str:
    return datetime.now().isoformat(timespec='seconds')


def _stamp() -> str:
    return datetime.now().strftime('%Y%m%d_%H%M%S')


def _ensure_dir(path: str) -> str:
    os.makedirs(path, exist_ok=True)
    return path


def _safe_name(text: str, max_len: int = 80) -> str:
    cleaned = ''.join(ch if ch.isalnum() or ch in ('-', '_') else '_' for ch in str(text or '').strip())
    cleaned = cleaned.strip('_') or 'ERROR'
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len]
    return cleaned


def _trace_text(exc_type, exc_value, exc_traceback) -> str:
    try:
        return ''.join(traceback.format_exception(exc_type, exc_value, exc_traceback))
    except Exception:
        return f'{getattr(exc_type, "__name__", str(exc_type))}: {exc_value}'


def write_error_trace(origin: str, exc_type, exc_value, exc_traceback, extra: str = '') -> str:
    _ensure_dir(CARPETA_ERRORES)
    filename = f"{_stamp()}_{_safe_name(origin)}.txt"
    path = os.path.join(CARPETA_ERRORES, filename)
    trace = _trace_text(exc_type, exc_value, exc_traceback)
    with open(path, 'w', encoding='utf-8', errors='ignore') as fh:
        fh.write(f'Fecha: {_now()}\n')
        fh.write(f'Origen: {origin}\n')
        fh.write(f'Tipo: {getattr(exc_type, "__name__", str(exc_type))}\n')
        fh.write(f'Mensaje: {exc_value}\n')
        if extra:
            fh.write(f'Detalle: {extra}\n')
        fh.write('\nTRACEBACK\n')
        fh.write(trace)
    try:
        log_event('ERRORES', f'Excepción registrada: {origin}', detalle=f'{type(exc_value).__name__}: {exc_value}', level='ERROR')
    except Exception:
        pass
    return path


def list_recent_error_files(limit: int = 20) -> list[dict[str, Any]]:
    _ensure_dir(CARPETA_ERRORES)
    rows: list[dict[str, Any]] = []
    for name in os.listdir(CARPETA_ERRORES):
        path = os.path.join(CARPETA_ERRORES, name)
        if not os.path.isfile(path):
            continue
        try:
            stat = os.stat(path)
            rows.append({
                'name': name,
                'path': path,
                'size': int(stat.st_size),
                'modified_at': datetime.fromtimestamp(stat.st_mtime).isoformat(timespec='seconds'),
            })
        except Exception:
            pass
    rows.sort(key=lambda row: row.get('modified_at', ''), reverse=True)
    return rows[: max(1, int(limit or 20))]


def _read_text(path: str, max_chars: int = 4000) -> str:
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as fh:
            return fh.read(max(128, int(max_chars or 4000))).strip()
    except Exception as exc:
        return f'No se pudo leer: {type(exc).__name__}: {exc}'


def _writable_probe(path: str) -> dict[str, Any]:
    try:
        _ensure_dir(path)
        with tempfile.NamedTemporaryFile('w', encoding='utf-8', delete=False, dir=path, prefix='gv_probe_', suffix='.tmp') as fh:
            fh.write('ok\n')
            tmp_path = fh.name
        os.remove(tmp_path)
        return {'path': os.path.abspath(path), 'ok': True, 'error': ''}
    except Exception as exc:
        return {'path': os.path.abspath(path), 'ok': False, 'error': f'{type(exc).__name__}: {exc}'}


def _backend_snapshot(app=None) -> dict[str, Any]:
    info: dict[str, Any] = {'available': False, 'status': {}, 'integrity': {}, 'explain': []}
    backend = getattr(app, 'data_backend', None) if app is not None else None
    if backend is None:
        return info
    info['available'] = True
    try:
        status = backend.status()
        info['status'] = status if isinstance(status, dict) else {'value': status}
    except Exception as exc:
        info['status_error'] = f'{type(exc).__name__}: {exc}'
    try:
        integrity = backend.validate_integrity()
        info['integrity'] = integrity if isinstance(integrity, dict) else {'value': integrity}
    except Exception as exc:
        info['integrity_error'] = f'{type(exc).__name__}: {exc}'
    try:
        explain = backend.explain_status()
        info['explain'] = explain if isinstance(explain, list) else [str(explain)]
    except Exception as exc:
        info['explain_error'] = f'{type(exc).__name__}: {exc}'
    return info


def install_runtime_hooks(app=None) -> dict[str, Any]:
    result = {'ui_hook': False, 'sys_hook': False, 'thread_hook': False}
    _ensure_dir(CARPETA_ERRORES)

    if app is not None and not getattr(app, '_pro10e_error_hooks_installed', False):
        def _ui_callback_exception(exc_type, exc_value, exc_traceback):
            path = write_error_trace('TK_CALLBACK', exc_type, exc_value, exc_traceback)
            try:
                from tkinter import messagebox
                messagebox.showerror(
                    'Error',
                    'Ocurrió un error inesperado.\n\n'
                    f'{getattr(exc_type, "__name__", str(exc_type))}: {exc_value}\n\n'
                    f'Se registró el detalle en:\n{path}',
                    parent=app,
                )
            except Exception:
                pass

        try:
            app.report_callback_exception = _ui_callback_exception
            app._pro10e_error_hooks_installed = True
            app._pro10e_error_folder = CARPETA_ERRORES
            result['ui_hook'] = True
        except Exception:
            pass

    def _sys_excepthook(exc_type, exc_value, exc_traceback):
        if exc_type in (KeyboardInterrupt, SystemExit) or isinstance(exc_value, (KeyboardInterrupt, SystemExit)):
            try:
                if callable(_ORIGINAL_SYS_EXCEPTHOOK):
                    _ORIGINAL_SYS_EXCEPTHOOK(exc_type, exc_value, exc_traceback)
            except Exception:
                pass
            return
        path = write_error_trace('PYTHON_FATAL', exc_type, exc_value, exc_traceback)
        try:
            if app is not None:
                from tkinter import messagebox
                messagebox.showerror(
                    'Error fatal',
                    'Se produjo un error no controlado.\n\n'
                    f'{getattr(exc_type, "__name__", str(exc_type))}: {exc_value}\n\n'
                    f'Se registró el detalle en:\n{path}',
                    parent=app,
                )
        except Exception:
            pass
        try:
            if callable(_ORIGINAL_SYS_EXCEPTHOOK):
                _ORIGINAL_SYS_EXCEPTHOOK(exc_type, exc_value, exc_traceback)
        except Exception:
            pass


    try:
        sys.excepthook = _sys_excepthook
        result['sys_hook'] = True
    except Exception:
        pass

    if hasattr(threading, 'excepthook'):
        def _threading_excepthook(args):
            try:
                path = write_error_trace(f'THREAD_{getattr(args, "thread", None) and args.thread.name or "SIN_NOMBRE"}', args.exc_type, args.exc_value, args.exc_traceback)
                try:
                    log_event('ERRORES', 'Excepción en hilo', detalle=path, level='ERROR')
                except Exception:
                    pass
            finally:
                try:
                    if callable(_ORIGINAL_THREADING_EXCEPTHOOK):
                        _ORIGINAL_THREADING_EXCEPTHOOK(args)
                except Exception:
                    pass
        try:
            threading.excepthook = _threading_excepthook
            result['thread_hook'] = True
        except Exception:
            pass

    try:
        log_event('ERRORES', 'Hooks de endurecimiento instalados', detalle=json.dumps(result, ensure_ascii=False), level='INFO')
    except Exception:
        pass
    return result


def run_error_hardening_checks(app=None, include_backend: bool = True) -> dict[str, Any]:
    _ensure_dir(CARPETA_ERRORES)
    _ensure_dir(CARPETA_REPORTES_ERRORES)
    reportes_dir = os.path.join(BASE_DIR, 'REPORTES')
    paths = {
        'programa': APP_DIR,
        'datos': BASE_DIR,
        'logs': CARPETA_LOGS,
        'backups': CARPETA_BACKUPS,
        'errores': CARPETA_ERRORES,
        'reportes': reportes_dir,
        'reportes_errores': CARPETA_REPORTES_ERRORES,
    }
    writable = {key: _writable_probe(path) for key, path in paths.items()}
    startup_error_path = os.path.join(BASE_DIR, 'ERROR_INICIO.txt')
    theme_error_path = os.path.join(BASE_DIR, 'ERROR_TEMA_TTKBOOTSTRAP.txt')
    recent_error_files = list_recent_error_files(limit=10)
    log_rows = list_recent_logs(limit=30)
    recent_error_logs = [row for row in log_rows if 'ERROR' in str(row.get('name', '')).upper() or 'TRACE' in str(row.get('name', '')).upper()][:10]

    data: dict[str, Any] = {
        'generated_at': _now(),
        'release': current_release_info(APP_DIR, BASE_DIR),
        'step': {
            'release_id': ERROR_HARDENING_RELEASE_ID,
            'title': ERROR_HARDENING_TITLE,
            'base_zip': ERROR_HARDENING_BASE_ZIP,
        },
        'python': {
            'version': sys.version,
            'executable': sys.executable,
            'platform': sys.platform,
        },
        'hooks': {
            'ui_installed': bool(app is not None and getattr(app, '_pro10e_error_hooks_installed', False)),
            'sys_hook': bool(getattr(sys, 'excepthook', None)),
            'thread_hook': bool(getattr(threading, 'excepthook', None)) if hasattr(threading, 'excepthook') else False,
        },
        'paths': paths,
        'writable': writable,
        'logs_summary': summarize_logs(limit=200),
        'recent_error_files': recent_error_files,
        'recent_error_logs': recent_error_logs,
        'startup_error': {
            'exists': os.path.exists(startup_error_path),
            'path': startup_error_path,
            'preview': _read_text(startup_error_path, 3000) if os.path.exists(startup_error_path) else '',
        },
        'theme_error': {
            'exists': os.path.exists(theme_error_path),
            'path': theme_error_path,
            'preview': _read_text(theme_error_path, 3000) if os.path.exists(theme_error_path) else '',
        },
        'backend': _backend_snapshot(app) if include_backend else {'available': False},
    }

    issues: list[str] = []
    for key, probe in writable.items():
        if not probe.get('ok'):
            issues.append(f'No se pudo escribir en {key}: {probe.get("error", "")}')
    if data['startup_error']['exists']:
        issues.append('Existe ERROR_INICIO.txt en la carpeta de datos.')
    if data['theme_error']['exists']:
        issues.append('Existe ERROR_TEMA_TTKBOOTSTRAP.txt en la carpeta de datos.')
    if recent_error_files:
        issues.append(f'Se encontraron {len(recent_error_files)} archivos recientes en ERRORES.')
    if not data['hooks']['ui_installed'] and app is not None:
        issues.append('El hook visual de Tkinter no quedó instalado.')
    backend = data.get('backend') or {}
    integrity = backend.get('integrity') or {}
    if isinstance(integrity, dict) and (integrity.get('errors') or integrity.get('warnings')):
        issues.append('La validación de integridad del backend reportó observaciones.')
    data['issues'] = issues
    data['ok'] = not issues
    return data


def format_error_hardening_report(data: dict[str, Any]) -> str:
    data = dict(data or {})
    lines: list[str] = []
    lines.append('PRO_10 Paso 10E - endurecimiento de errores')
    lines.append('=' * 58)
    lines.append('')
    lines.append(f"Generado: {data.get('generated_at', '')}")
    step = data.get('step') or {}
    lines.append(f"Release: {step.get('release_id', '')}")
    lines.append(f"Base: {step.get('base_zip', '')}")
    lines.append('')
    lines.append('Estado general')
    lines.append('-' * 58)
    lines.append(f"OK general: {'SI' if data.get('ok') else 'NO'}")
    hooks = data.get('hooks') or {}
    lines.append(f"Hook Tkinter: {'SI' if hooks.get('ui_installed') else 'NO'}")
    lines.append(f"Hook sys.excepthook: {'SI' if hooks.get('sys_hook') else 'NO'}")
    lines.append(f"Hook threading: {'SI' if hooks.get('thread_hook') else 'NO'}")
    lines.append('')

    issues = data.get('issues') or []
    lines.append('Observaciones')
    lines.append('-' * 58)
    if issues:
        for item in issues:
            lines.append(f'- {item}')
    else:
        lines.append('- Sin observaciones.')
    lines.append('')

    lines.append('Rutas y escritura')
    lines.append('-' * 58)
    writable = data.get('writable') or {}
    for key in ['programa', 'datos', 'logs', 'backups', 'errores', 'reportes', 'reportes_errores']:
        probe = writable.get(key) or {}
        ok = 'OK' if probe.get('ok') else 'ERROR'
        lines.append(f"- {key}: {ok} | {probe.get('path', '')}")
        if probe.get('error'):
            lines.append(f"  {probe.get('error')}")
    lines.append('')

    lines.append('Logs y errores')
    lines.append('-' * 58)
    logs_summary = data.get('logs_summary') or {}
    lines.append(f"Archivos de log relevados: {logs_summary.get('files', 0)}")
    lines.append(f"Tamaño total aproximado: {logs_summary.get('total_size', 0)} bytes")
    latest = logs_summary.get('latest') or {}
    if latest:
        lines.append(f"Último log: {latest.get('name', '')} | {latest.get('modified_at', '')}")
    recent_error_files = data.get('recent_error_files') or []
    if recent_error_files:
        lines.append('')
        lines.append('Archivos recientes en ERRORES:')
        for row in recent_error_files:
            lines.append(f"- {row.get('name', '')} | {row.get('modified_at', '')} | {row.get('size', 0)} bytes")
    recent_error_logs = data.get('recent_error_logs') or []
    if recent_error_logs:
        lines.append('')
        lines.append('Logs recientes con nombre de error/trace:')
        for row in recent_error_logs:
            lines.append(f"- {row.get('name', '')} | {row.get('modified_at', '')}")
    lines.append('')

    startup_error = data.get('startup_error') or {}
    theme_error = data.get('theme_error') or {}
    lines.append('Errores persistidos especiales')
    lines.append('-' * 58)
    lines.append(f"ERROR_INICIO.txt: {'SI' if startup_error.get('exists') else 'NO'}")
    if startup_error.get('exists') and startup_error.get('preview'):
        lines.append(startup_error.get('preview', '')[:1200])
    lines.append(f"ERROR_TEMA_TTKBOOTSTRAP.txt: {'SI' if theme_error.get('exists') else 'NO'}")
    if theme_error.get('exists') and theme_error.get('preview'):
        lines.append(theme_error.get('preview', '')[:1200])
    lines.append('')

    backend = data.get('backend') or {}
    lines.append('Backend')
    lines.append('-' * 58)
    lines.append(f"Disponible: {'SI' if backend.get('available') else 'NO'}")
    status = backend.get('status') or {}
    if isinstance(status, dict):
        for key in ['mode', 'driver', 'connected', 'healthy', 'collections_count']:
            if key in status:
                lines.append(f"- {key}: {status.get(key)}")
    if backend.get('status_error'):
        lines.append(f"- status_error: {backend.get('status_error')}")
    integrity = backend.get('integrity') or {}
    if isinstance(integrity, dict):
        if 'ok' in integrity:
            lines.append(f"- integridad_ok: {integrity.get('ok')}")
        if integrity.get('warnings'):
            lines.append(f"- warnings: {len(integrity.get('warnings') or [])}")
        if integrity.get('errors'):
            lines.append(f"- errors: {len(integrity.get('errors') or [])}")
    if backend.get('integrity_error'):
        lines.append(f"- integrity_error: {backend.get('integrity_error')}")
    explain = backend.get('explain') or []
    if explain:
        lines.append('')
        lines.append('Resumen backend:')
        for item in explain[:20]:
            lines.append(f'- {item}')
    return '\n'.join(lines).strip() + '\n'


def export_error_hardening_bundle(app=None, include_backend: bool = True, output_dir: str | None = None) -> dict[str, Any]:
    data = run_error_hardening_checks(app=app, include_backend=include_backend)
    out_dir = _ensure_dir(output_dir or CARPETA_REPORTES_ERRORES)
    stamp = _stamp()
    txt_path = os.path.join(out_dir, f'ENDURECIMIENTO_ERRORES_{stamp}.txt')
    json_path = os.path.join(out_dir, f'ENDURECIMIENTO_ERRORES_{stamp}.json')
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write(format_error_hardening_report(data))
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    try:
        log_event('ERRORES', 'Reporte de endurecimiento exportado', detalle=txt_path, level='INFO')
    except Exception:
        pass
    return {
        'ok': True,
        'data': data,
        'txt_path': os.path.abspath(txt_path),
        'json_path': os.path.abspath(json_path),
        'output_dir': os.path.abspath(out_dir),
    }
