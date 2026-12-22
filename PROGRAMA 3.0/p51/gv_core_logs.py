# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import traceback
from datetime import datetime
from typing import Any

from gv_core_config import CARPETA_LOGS


def _sanitize_fragment(s: str, max_len: int = 80) -> str:
    s = (s or "").strip()
    s = re.sub(r'[<>:"/\\|?*]', '', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s[:max_len] if len(s) > max_len else s


def _log_timestamp() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _log_daily_path(modulo: str) -> str:
    safe_mod = _sanitize_fragment((modulo or "GENERAL").replace(" ", "_"), max_len=40) or "GENERAL"
    return os.path.join(CARPETA_LOGS, f"{safe_mod}_{datetime.now().strftime('%Y%m%d')}.log")


def log_event(modulo: str, mensaje: str, detalle: str = "", level: str = "INFO") -> str:
    os.makedirs(CARPETA_LOGS, exist_ok=True)
    path = _log_daily_path(modulo)
    lineas = [f"[{_log_timestamp()}] [{(level or 'INFO').upper()}] {mensaje}"]
    if detalle:
        lineas.append(str(detalle))
    lineas.append("")
    with open(path, 'a', encoding='utf-8', errors='ignore') as f:
        f.write("\n".join(lineas))
    return path


def log_exception(modulo: str, nombre_base: str, exc: Exception | None = None, detalle: str = "") -> str:
    os.makedirs(CARPETA_LOGS, exist_ok=True)
    safe_name = _sanitize_fragment((nombre_base or 'ERROR_TRACE').replace(' ', '_'), max_len=80) or 'ERROR_TRACE'
    path = os.path.join(CARPETA_LOGS, f"{safe_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
    with open(path, 'w', encoding='utf-8', errors='ignore') as f:
        f.write(f"Fecha: {_log_timestamp()}\n")
        f.write(f"Módulo: {modulo}\n")
        if detalle:
            f.write(f"Detalle: {detalle}\n")
        if exc is not None:
            f.write(f"Error: {type(exc).__name__}: {exc}\n\n")
        f.write(traceback.format_exc())
    try:
        log_event(modulo, f"Error registrado en {os.path.basename(path)}", detalle=detalle or (str(exc) if exc else ''), level="ERROR")
    except Exception:
        pass
    return path


def list_recent_logs(limit: int = 20) -> list[dict[str, Any]]:
    os.makedirs(CARPETA_LOGS, exist_ok=True)
    rows = []
    for name in os.listdir(CARPETA_LOGS):
        path = os.path.join(CARPETA_LOGS, name)
        if not os.path.isfile(path):
            continue
        try:
            stat = os.stat(path)
            rows.append({
                'name': name,
                'path': path,
                'size': stat.st_size,
                'modified_at': datetime.fromtimestamp(stat.st_mtime).isoformat(timespec='seconds'),
            })
        except Exception:
            pass
    rows.sort(key=lambda x: x.get('modified_at', ''), reverse=True)
    return rows[: max(1, int(limit or 20))]


def read_log_tail(path: str, max_lines: int = 120) -> str:
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as fh:
            lines = fh.readlines()
        return ''.join(lines[-max(1, int(max_lines or 120)):]).strip()
    except Exception as exc:
        return f"No se pudo leer el log: {type(exc).__name__}: {exc}"


def recent_logs_snapshot(limit_files: int = 5, tail_lines: int = 40) -> list[dict[str, Any]]:
    snap = []
    for row in list_recent_logs(limit=limit_files):
        snap.append({
            'name': row.get('name', ''),
            'path': row.get('path', ''),
            'modified_at': row.get('modified_at', ''),
            'size': row.get('size', 0),
            'tail': read_log_tail(row.get('path', ''), max_lines=tail_lines),
        })
    return snap


def summarize_logs(limit: int = 100) -> dict[str, Any]:
    rows = list_recent_logs(limit=max(1, int(limit or 100)))
    total_size = 0
    by_ext: dict[str, dict[str, Any]] = {}
    for row in rows:
        size = int(row.get('size') or 0)
        total_size += size
        name = str(row.get('name') or '')
        ext = os.path.splitext(name)[1].lower() or '(sin extensión)'
        bucket = by_ext.setdefault(ext, {'count': 0, 'size': 0})
        bucket['count'] += 1
        bucket['size'] += size
    return {
        'files': len(rows),
        'total_size': total_size,
        'by_extension': by_ext,
        'latest': rows[0] if rows else None,
    }


def cleanup_old_logs(max_age_days: int = 30, keep_recent: int = 10) -> dict[str, Any]:
    os.makedirs(CARPETA_LOGS, exist_ok=True)
    max_age_days = max(0, int(max_age_days or 0))
    keep_recent = max(0, int(keep_recent or 0))
    rows = list_recent_logs(limit=10_000)
    now_ts = datetime.now().timestamp()
    cutoff = now_ts - (max_age_days * 86400)
    keep_paths = {row.get('path') for row in rows[:keep_recent] if row.get('path')}
    result = {
        'deleted': [],
        'kept': [],
        'errors': [],
        'cutoff': datetime.fromtimestamp(cutoff).isoformat(timespec='seconds') if max_age_days > 0 else '(sin corte)',
        'max_age_days': max_age_days,
        'keep_recent': keep_recent,
    }
    for row in rows:
        path = row.get('path') or ''
        if not path or path in keep_paths:
            result['kept'].append(row)
            continue
        try:
            stat = os.stat(path)
            too_old = (max_age_days <= 0) or (stat.st_mtime < cutoff)
            if not too_old:
                result['kept'].append(row)
                continue
            os.remove(path)
            result['deleted'].append(row)
        except Exception as exc:
            result['errors'].append({'path': path, 'error': f"{type(exc).__name__}: {exc}"})
    return result
