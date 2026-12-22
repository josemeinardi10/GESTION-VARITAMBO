# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import os
import socket
import time
import hashlib
import threading
import zipfile
from datetime import datetime
from typing import Any

import gv_core_config as cfg

CARPETA_CONCURRENCIA = os.path.join(cfg.BASE_DIR, 'CONCURRENCIA')
CARPETA_BLOQUEOS = os.path.join(CARPETA_CONCURRENCIA, 'BLOQUEOS')
CARPETA_REPORTES_CONCURRENCIA = os.path.join(cfg.BASE_DIR, 'REPORTES', 'CONCURRENCIA')
ARCHIVO_SESIONES = os.path.join(CARPETA_CONCURRENCIA, 'sesiones_activas.json')

DEFAULT_SESSION_TTL = 180
DEFAULT_LOCK_STALE = 600
DEFAULT_UI_LOCK_STALE = 8 * 3600


def _now() -> datetime:
    return datetime.now()


def _now_iso() -> str:
    return _now().strftime('%Y-%m-%d %H:%M:%S')


def _safe_name(value: str) -> str:
    text = ''.join(ch.lower() if ch.isalnum() else '_' for ch in str(value or '').strip())
    while '__' in text:
        text = text.replace('__', '_')
    return text.strip('_') or 'lock'


def _lock_path(lock_name: str) -> str:
    os.makedirs(CARPETA_BLOQUEOS, exist_ok=True)
    return os.path.join(CARPETA_BLOQUEOS, f'{_safe_name(lock_name)}.lock.json')


def _read_json(path: str, default: Any):
    try:
        with open(path, 'r', encoding='utf-8') as fh:
            return json.load(fh)
    except Exception:
        return default


def _write_json_atomic(path: str, data: Any) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)
    os.replace(tmp, path)
    return path


def _parse_dt(value: Any) -> datetime | None:
    text = str(value or '').strip()
    if not text:
        return None
    for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%dT%H:%M:%S', '%Y-%m-%d'):
        try:
            return datetime.strptime(text, fmt)
        except Exception:
            pass
    try:
        return datetime.fromisoformat(text)
    except Exception:
        return None


def _age_seconds(fecha: Any) -> float:
    dt = _parse_dt(fecha)
    if dt is None:
        return 10 ** 9
    try:
        return max(0.0, (_now() - dt).total_seconds())
    except Exception:
        return 10 ** 9


def build_actor(usuario: dict[str, Any] | None = None, *, app_instance_id: str = '', scope: str = '') -> dict[str, Any]:
    usuario = dict(usuario or {})
    host = ''
    try:
        host = socket.gethostname()
    except Exception:
        host = ''
    actor = {
        'owner_id': str(app_instance_id or f'pid-{os.getpid()}'),
        'app_instance_id': str(app_instance_id or f'pid-{os.getpid()}'),
        'pid': int(os.getpid()),
        'host': str(host or ''),
        'usuario_id': int(usuario.get('id') or 0),
        'usuario': str(usuario.get('usuario') or '').strip(),
        'nombre': str(usuario.get('nombre') or '').strip(),
        'rol': str(usuario.get('rol') or '').strip(),
        'scope': str(scope or '').strip(),
    }
    return actor


def register_session(actor: dict[str, Any], *, current_tab: str = '', extra: dict[str, Any] | None = None, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    actor = dict(actor or {})
    if not actor.get('owner_id'):
        raise ValueError('Actor inválido para registrar sesión.')
    data = _read_json(ARCHIVO_SESIONES, {'items': []})
    items = data.get('items') if isinstance(data, dict) else []
    if not isinstance(items, list):
        items = []
    cleaned = []
    owner_id = str(actor.get('owner_id') or '').strip()
    now_iso = _now_iso()
    found = False
    for raw in items:
        if not isinstance(raw, dict):
            continue
        age = _age_seconds(raw.get('last_seen'))
        if age > max(30, int(ttl_seconds)):
            continue
        if str(raw.get('owner_id') or '').strip() == owner_id:
            raw = dict(raw)
            raw.update(actor)
            raw['last_seen'] = now_iso
            raw['current_tab'] = str(current_tab or raw.get('current_tab') or '')
            raw['extra'] = dict(extra or raw.get('extra') or {})
            found = True
        cleaned.append(raw)
    if not found:
        cleaned.insert(0, {
            **actor,
            'opened_at': now_iso,
            'last_seen': now_iso,
            'current_tab': str(current_tab or ''),
            'extra': dict(extra or {}),
        })
    payload = {'items': sorted(cleaned, key=lambda it: str(it.get('last_seen') or ''), reverse=True)}
    _write_json_atomic(ARCHIVO_SESIONES, payload)
    return payload


def unregister_session(owner_id: str) -> dict[str, Any]:
    owner_id = str(owner_id or '').strip()
    data = _read_json(ARCHIVO_SESIONES, {'items': []})
    items = data.get('items') if isinstance(data, dict) else []
    cleaned = [it for it in items if isinstance(it, dict) and str(it.get('owner_id') or '').strip() != owner_id]
    payload = {'items': cleaned}
    _write_json_atomic(ARCHIVO_SESIONES, payload)
    return payload


def list_sessions(ttl_seconds: int = DEFAULT_SESSION_TTL) -> list[dict[str, Any]]:
    data = _read_json(ARCHIVO_SESIONES, {'items': []})
    items = data.get('items') if isinstance(data, dict) else []
    out = []
    changed = False
    for raw in items:
        if not isinstance(raw, dict):
            changed = True
            continue
        age = _age_seconds(raw.get('last_seen'))
        if age > max(30, int(ttl_seconds)):
            changed = True
            continue
        row = dict(raw)
        row['age_seconds'] = int(age)
        out.append(row)
    out.sort(key=lambda it: str(it.get('last_seen') or ''), reverse=True)
    if changed:
        _write_json_atomic(ARCHIVO_SESIONES, {'items': [{k: v for k, v in it.items() if k != 'age_seconds'} for it in out]})
    return out


def cleanup_sessions(ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    items = list_sessions(ttl_seconds=ttl_seconds)
    payload = {'items': [{k: v for k, v in it.items() if k != 'age_seconds'} for it in items]}
    _write_json_atomic(ARCHIVO_SESIONES, payload)
    return {'ok': True, 'count': len(items), 'path': ARCHIVO_SESIONES}


def acquire_lock(lock_name: str, actor: dict[str, Any], *, timeout_seconds: float = 0.0, stale_seconds: int = DEFAULT_LOCK_STALE, detail: str = '') -> tuple[bool, dict[str, Any]]:
    actor = dict(actor or {})
    owner_id = str(actor.get('owner_id') or '').strip()
    if not owner_id:
        raise ValueError('Actor inválido para bloqueo.')
    path = _lock_path(lock_name)
    deadline = time.monotonic() + max(0.0, float(timeout_seconds or 0.0))
    while True:
        now_iso = _now_iso()
        metadata = {
            'lock_name': str(lock_name or '').strip(),
            'path': path,
            'owner_id': owner_id,
            'app_instance_id': str(actor.get('app_instance_id') or owner_id),
            'pid': int(actor.get('pid') or os.getpid()),
            'host': str(actor.get('host') or ''),
            'usuario_id': int(actor.get('usuario_id') or 0),
            'usuario': str(actor.get('usuario') or '').strip(),
            'nombre': str(actor.get('nombre') or '').strip(),
            'rol': str(actor.get('rol') or '').strip(),
            'scope': str(actor.get('scope') or '').strip(),
            'detail': str(detail or ''),
            'acquired_at': now_iso,
            'last_seen': now_iso,
        }
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            try:
                with os.fdopen(fd, 'w', encoding='utf-8') as fh:
                    json.dump(metadata, fh, ensure_ascii=False, indent=2)
            except Exception:
                try:
                    os.close(fd)
                except Exception:
                    pass
                raise
            return True, metadata
        except FileExistsError:
            current = _read_json(path, {})
            current_owner = str((current or {}).get('owner_id') or '').strip()
            if current_owner == owner_id:
                current = dict(current or {})
                current.update({'last_seen': now_iso, 'detail': str(detail or current.get('detail') or '')})
                _write_json_atomic(path, current)
                return True, current
            if _age_seconds((current or {}).get('last_seen') or (current or {}).get('acquired_at')) > max(5, int(stale_seconds)):
                try:
                    os.remove(path)
                    continue
                except Exception:
                    pass
            if time.monotonic() >= deadline:
                return False, current if isinstance(current, dict) else {}
            time.sleep(0.2)
        except Exception:
            current = _read_json(path, {})
            if time.monotonic() >= deadline:
                return False, current if isinstance(current, dict) else {}
            time.sleep(0.2)


def release_lock(lock_name: str, owner_id: str) -> bool:
    owner_id = str(owner_id or '').strip()
    path = _lock_path(lock_name)
    current = _read_json(path, {})
    if not os.path.exists(path):
        return True
    if owner_id and str((current or {}).get('owner_id') or '').strip() not in ('', owner_id):
        return False
    try:
        os.remove(path)
        return True
    except FileNotFoundError:
        return True
    except Exception:
        return False


def list_locks(*, cleanup_stale: bool = True, stale_seconds: int = DEFAULT_UI_LOCK_STALE) -> list[dict[str, Any]]:
    os.makedirs(CARPETA_BLOQUEOS, exist_ok=True)
    out: list[dict[str, Any]] = []
    for name in sorted(os.listdir(CARPETA_BLOQUEOS)):
        if not name.lower().endswith('.lock.json'):
            continue
        path = os.path.join(CARPETA_BLOQUEOS, name)
        meta = _read_json(path, {})
        if not isinstance(meta, dict):
            meta = {'lock_name': name, 'path': path}
        age = _age_seconds(meta.get('last_seen') or meta.get('acquired_at'))
        meta = dict(meta)
        meta['age_seconds'] = int(age)
        meta['path'] = path
        if cleanup_stale and age > max(5, int(stale_seconds)):
            try:
                os.remove(path)
                continue
            except Exception:
                pass
        out.append(meta)
    out.sort(key=lambda it: (str(it.get('lock_name') or ''), str(it.get('acquired_at') or '')))
    return out


def cleanup_stale_locks(*, stale_seconds: int = DEFAULT_UI_LOCK_STALE) -> dict[str, Any]:
    locks = list_locks(cleanup_stale=True, stale_seconds=stale_seconds)
    return {'ok': True, 'count': len(locks), 'path': CARPETA_BLOQUEOS}


def build_status_snapshot(*, session_ttl: int = DEFAULT_SESSION_TTL, stale_seconds: int = DEFAULT_UI_LOCK_STALE) -> dict[str, Any]:
    sessions = list_sessions(ttl_seconds=session_ttl)
    locks = list_locks(cleanup_stale=True, stale_seconds=stale_seconds)
    return {
        'generated_at': _now_iso(),
        'base_dir': cfg.BASE_DIR,
        'sessions': sessions,
        'locks': locks,
        'summary': {
            'sesiones_activas': len(sessions),
            'bloqueos_activos': len(locks),
        },
    }


def exportar_reporte_concurrencia(*, output_dir: str | None = None, session_ttl: int = DEFAULT_SESSION_TTL, stale_seconds: int = DEFAULT_UI_LOCK_STALE) -> dict[str, Any]:
    snapshot = build_status_snapshot(session_ttl=session_ttl, stale_seconds=stale_seconds)
    out_dir = output_dir or CARPETA_REPORTES_CONCURRENCIA
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base = os.path.join(out_dir, f'CONCURRENCIA_{stamp}')
    json_path = base + '.json'
    txt_path = base + '.txt'
    zip_path = base + '.zip'
    _write_json_atomic(json_path, snapshot)
    lines = [
        'CONCURRENCIA Y BLOQUEOS',
        f"Generado: {snapshot.get('generated_at', '')}",
        f"Base: {snapshot.get('base_dir', '')}",
        '',
        'RESUMEN',
        f"- Sesiones activas: {snapshot.get('summary', {}).get('sesiones_activas', 0)}",
        f"- Bloqueos activos: {snapshot.get('summary', {}).get('bloqueos_activos', 0)}",
        '',
        'SESIONES ACTIVAS',
    ]
    for row in snapshot.get('sessions') or []:
        lines.append(
            f"- {row.get('usuario', '') or '(sin usuario)'} | Rol={row.get('rol', '') or '-'} | Host={row.get('host', '') or '-'} | PID={row.get('pid', '') or '-'} | Última señal={row.get('last_seen', '')} | Pestaña={row.get('current_tab', '') or '-'}"
        )
    lines.extend(['', 'BLOQUEOS ACTIVOS'])
    for row in snapshot.get('locks') or []:
        lines.append(
            f"- {row.get('lock_name', '')} | Usuario={row.get('usuario', '') or '-'} | Host={row.get('host', '') or '-'} | PID={row.get('pid', '') or '-'} | Desde={row.get('acquired_at', '')} | Edad={row.get('age_seconds', 0)}s | Detalle={row.get('detail', '') or '-'}"
        )
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(lines).strip() + '\n')
    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(json_path, arcname=os.path.basename(json_path))
        zf.write(txt_path, arcname=os.path.basename(txt_path))
    return {
        'ok': True,
        'json_path': json_path,
        'txt_path': txt_path,
        'zip_path': zip_path,
        'snapshot': snapshot,
    }


# === PRO_12 Paso 12D: sesiones multiusuario más reales ===

def _normalize_session_row(raw: dict[str, Any] | None, *, now_iso: str | None = None) -> dict[str, Any]:
    row = dict(raw or {})
    extra = row.get('extra') if isinstance(row.get('extra'), dict) else {}
    now_iso = str(now_iso or _now_iso())
    opened_at = str(row.get('opened_at') or extra.get('opened_at') or row.get('last_seen') or now_iso)
    last_seen = str(row.get('last_seen') or extra.get('last_seen') or opened_at or now_iso)
    last_activity_at = str(row.get('last_activity_at') or extra.get('last_activity_at') or last_seen or opened_at)
    login_at = str(row.get('login_at') or extra.get('login_at') or opened_at)
    current_tab = str(row.get('current_tab') or extra.get('current_tab') or '')
    current_window = str(row.get('current_window') or extra.get('current_window') or current_tab)
    session_state = str(row.get('session_state') or extra.get('session_state') or 'ACTIVA').strip().upper() or 'ACTIVA'
    session_note = str(row.get('session_note') or extra.get('session_note') or '')
    try:
        same_user_other_sessions = int(row.get('same_user_other_sessions') or extra.get('same_user_other_sessions') or 0)
    except Exception:
        same_user_other_sessions = 0
    row.update({
        'opened_at': opened_at,
        'last_seen': last_seen,
        'last_activity_at': last_activity_at,
        'login_at': login_at,
        'current_tab': current_tab,
        'current_window': current_window,
        'session_state': session_state,
        'session_note': session_note,
        'same_user_other_sessions': max(0, same_user_other_sessions),
    })
    return row


def register_session(actor: dict[str, Any], *, current_tab: str = '', extra: dict[str, Any] | None = None, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    actor = dict(actor or {})
    if not actor.get('owner_id'):
        raise ValueError('Actor inválido para registrar sesión.')
    extra = dict(extra or {})
    data = _read_json(ARCHIVO_SESIONES, {'items': []})
    items = data.get('items') if isinstance(data, dict) else []
    if not isinstance(items, list):
        items = []
    cleaned = []
    owner_id = str(actor.get('owner_id') or '').strip()
    now_iso = _now_iso()
    found = False
    for raw in items:
        if not isinstance(raw, dict):
            continue
        age = _age_seconds(raw.get('last_seen'))
        if age > max(30, int(ttl_seconds)):
            continue
        row = _normalize_session_row(raw, now_iso=now_iso)
        if str(row.get('owner_id') or '').strip() == owner_id:
            row.update(actor)
            row['last_seen'] = now_iso
            row['current_tab'] = str(current_tab or extra.get('current_tab') or row.get('current_tab') or '')
            row['current_window'] = str(extra.get('current_window') or row.get('current_window') or row.get('current_tab') or '')
            row['last_activity_at'] = str(extra.get('last_activity_at') or row.get('last_activity_at') or now_iso)
            row['login_at'] = str(extra.get('login_at') or row.get('login_at') or row.get('opened_at') or now_iso)
            row['opened_at'] = str(row.get('opened_at') or now_iso)
            row['session_state'] = str(extra.get('session_state') or row.get('session_state') or 'ACTIVA').strip().upper() or 'ACTIVA'
            row['session_note'] = str(extra.get('session_note') or row.get('session_note') or '')
            try:
                row['same_user_other_sessions'] = int(extra.get('same_user_other_sessions') or row.get('same_user_other_sessions') or 0)
            except Exception:
                row['same_user_other_sessions'] = 0
            merged_extra = dict(row.get('extra') or {}) if isinstance(row.get('extra'), dict) else {}
            merged_extra.update(extra)
            row['extra'] = merged_extra
            found = True
        cleaned.append(row)
    if not found:
        row = _normalize_session_row({
            **actor,
            'opened_at': str(extra.get('opened_at') or now_iso),
            'last_seen': now_iso,
            'last_activity_at': str(extra.get('last_activity_at') or now_iso),
            'login_at': str(extra.get('login_at') or extra.get('opened_at') or now_iso),
            'current_tab': str(current_tab or extra.get('current_tab') or ''),
            'current_window': str(extra.get('current_window') or current_tab or ''),
            'session_state': str(extra.get('session_state') or 'ACTIVA').strip().upper() or 'ACTIVA',
            'session_note': str(extra.get('session_note') or ''),
            'same_user_other_sessions': int(extra.get('same_user_other_sessions') or 0),
            'extra': dict(extra),
        }, now_iso=now_iso)
        cleaned.insert(0, row)
    payload = {'items': sorted(cleaned, key=lambda it: str(it.get('last_seen') or ''), reverse=True)}
    _write_json_atomic(ARCHIVO_SESIONES, payload)
    return payload


def list_sessions(ttl_seconds: int = DEFAULT_SESSION_TTL) -> list[dict[str, Any]]:
    data = _read_json(ARCHIVO_SESIONES, {'items': []})
    items = data.get('items') if isinstance(data, dict) else []
    out = []
    changed = False
    for raw in items:
        if not isinstance(raw, dict):
            changed = True
            continue
        age = _age_seconds(raw.get('last_seen'))
        if age > max(30, int(ttl_seconds)):
            changed = True
            continue
        row = _normalize_session_row(raw)
        row['age_seconds'] = int(age)
        out.append(row)
    out.sort(key=lambda it: str(it.get('last_seen') or ''), reverse=True)
    if changed:
        _write_json_atomic(ARCHIVO_SESIONES, {'items': [{k: v for k, v in it.items() if k != 'age_seconds'} for it in out]})
    return out


def find_sessions_for_user(usuario: str, *, exclude_owner_id: str = '', ttl_seconds: int = DEFAULT_SESSION_TTL) -> list[dict[str, Any]]:
    usuario_key = str(usuario or '').strip().lower()
    if not usuario_key:
        return []
    exclude_owner_id = str(exclude_owner_id or '').strip()
    out = []
    for row in list_sessions(ttl_seconds=ttl_seconds):
        if str(row.get('usuario') or '').strip().lower() != usuario_key:
            continue
        if exclude_owner_id and str(row.get('owner_id') or '').strip() == exclude_owner_id:
            continue
        out.append(row)
    return out


def build_status_snapshot(*, session_ttl: int = DEFAULT_SESSION_TTL, stale_seconds: int = DEFAULT_UI_LOCK_STALE) -> dict[str, Any]:
    sessions = list_sessions(ttl_seconds=session_ttl)
    locks = list_locks(cleanup_stale=True, stale_seconds=stale_seconds)
    by_user: dict[str, list[dict[str, Any]]] = {}
    for row in sessions:
        key = str(row.get('usuario') or '').strip().lower()
        if not key:
            continue
        by_user.setdefault(key, []).append(row)
    duplicated_users = {k: rows for k, rows in by_user.items() if len(rows) > 1}
    return {
        'generated_at': _now_iso(),
        'base_dir': cfg.BASE_DIR,
        'sessions': sessions,
        'locks': locks,
        'summary': {
            'sesiones_activas': len(sessions),
            'bloqueos_activos': len(locks),
            'usuarios_unicos': len(by_user),
            'usuarios_con_multiples_sesiones': len(duplicated_users),
            'sesiones_en_conflicto': sum(len(rows) for rows in duplicated_users.values()),
        },
    }


def exportar_reporte_concurrencia(*, output_dir: str | None = None, session_ttl: int = DEFAULT_SESSION_TTL, stale_seconds: int = DEFAULT_UI_LOCK_STALE) -> dict[str, Any]:
    snapshot = build_status_snapshot(session_ttl=session_ttl, stale_seconds=stale_seconds)
    out_dir = output_dir or CARPETA_REPORTES_CONCURRENCIA
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base = os.path.join(out_dir, f'CONCURRENCIA_{stamp}')
    json_path = base + '.json'
    txt_path = base + '.txt'
    zip_path = base + '.zip'
    _write_json_atomic(json_path, snapshot)
    lines = [
        'CONCURRENCIA Y BLOQUEOS',
        f"Generado: {snapshot.get('generated_at', '')}",
        f"Base: {snapshot.get('base_dir', '')}",
        '',
        'RESUMEN',
        f"- Sesiones activas: {snapshot.get('summary', {}).get('sesiones_activas', 0)}",
        f"- Usuarios únicos: {snapshot.get('summary', {}).get('usuarios_unicos', 0)}",
        f"- Usuarios con múltiples sesiones: {snapshot.get('summary', {}).get('usuarios_con_multiples_sesiones', 0)}",
        f"- Bloqueos activos: {snapshot.get('summary', {}).get('bloqueos_activos', 0)}",
        '',
        'SESIONES ACTIVAS',
    ]
    for row in snapshot.get('sessions') or []:
        lines.append(
            f"- {row.get('usuario', '') or '(sin usuario)'} | Rol={row.get('rol', '') or '-'} | Estado={row.get('session_state', '') or '-'} | Host={row.get('host', '') or '-'} | PID={row.get('pid', '') or '-'} | Abierta={row.get('opened_at', '') or '-'} | Actividad={row.get('last_activity_at', '') or '-'} | Pestaña={row.get('current_tab', '') or '-'} | Ventana={row.get('current_window', '') or '-'}"
        )
    lines.extend(['', 'BLOQUEOS ACTIVOS'])
    for row in snapshot.get('locks') or []:
        lines.append(
            f"- {row.get('lock_name', '')} | Usuario={row.get('usuario', '') or '-'} | Host={row.get('host', '') or '-'} | PID={row.get('pid', '') or '-'} | Desde={row.get('acquired_at', '')} | Edad={row.get('age_seconds', 0)}s | Detalle={row.get('detail', '') or '-'}"
        )
    with open(txt_path, 'w', encoding='utf-8') as fh:
        fh.write('\n'.join(lines).strip() + '\n')
    with zipfile.ZipFile(zip_path, 'w', compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(json_path, arcname=os.path.basename(json_path))
        zf.write(txt_path, arcname=os.path.basename(txt_path))
    return {
        'ok': True,
        'json_path': json_path,
        'txt_path': txt_path,
        'zip_path': zip_path,
        'snapshot': snapshot,
    }


# === PRO_12 Paso 12D FIX V97C: sesión exclusiva real por usuario ===
CARPETA_USUARIOS_ACTIVOS = os.path.join(CARPETA_CONCURRENCIA, 'USUARIOS_ACTIVOS')
PG_TABLA_USUARIOS_ACTIVOS = 'app_user_sessions'


def _backend_pg_claims_info() -> dict[str, Any] | None:
    try:
        from gv_data_backend import detect_postgres_driver, load_backend_config
        cfg_pg = load_backend_config()
        if str(getattr(cfg_pg, 'mode', '') or '').strip().lower() != 'postgres':
            return None
        driver = str(detect_postgres_driver() or '').strip().lower()
        if driver not in ('psycopg', 'psycopg2'):
            return None
        return {'config': cfg_pg, 'driver': driver}
    except Exception:
        return None


def _backend_pg_connect_claims():
    info = _backend_pg_claims_info()
    if not info:
        return None, None
    cfg_pg = info['config']
    kwargs = {
        'host': getattr(cfg_pg, 'host', None) or '127.0.0.1',
        'port': int(getattr(cfg_pg, 'port', 5432) or 5432),
        'dbname': getattr(cfg_pg, 'dbname', None) or 'gestion_varitambo',
        'user': getattr(cfg_pg, 'user', None) or 'postgres',
        'password': getattr(cfg_pg, 'password', None) or '',
        'sslmode': getattr(cfg_pg, 'sslmode', None) or 'prefer',
        'connect_timeout': 4,
    }
    if info['driver'] == 'psycopg':
        import psycopg
        return psycopg.connect(**kwargs), info
    import psycopg2
    return psycopg2.connect(**kwargs), info


def _backend_pg_claims_table_sql(info: dict[str, Any]) -> tuple[str, str, str]:
    from gv_data_repositories import _quote_ident
    cfg_pg = info['config']
    schema = _quote_ident(str(getattr(cfg_pg, 'schema', None) or 'public').strip() or 'public')
    table = _quote_ident(PG_TABLA_USUARIOS_ACTIVOS)
    qualified = f'{schema}.{table}'
    return schema, table, qualified


def _backend_pg_ensure_claims_storage(conn, info: dict[str, Any]) -> str:
    from gv_data_repositories import _quote_ident
    schema, table, qualified = _backend_pg_claims_table_sql(info)
    idx_name = _quote_ident(f'{PG_TABLA_USUARIOS_ACTIVOS}_last_seen_idx')
    sql = f"""
    create schema if not exists {schema};
    create table if not exists {qualified} (
        usuario text primary key,
        owner_id text not null,
        app_instance_id text not null,
        pid integer not null default 0,
        host text not null default '',
        usuario_id integer not null default 0,
        nombre text not null default '',
        rol text not null default '',
        scope text not null default '',
        opened_at timestamptz not null default now(),
        last_seen timestamptz not null default now(),
        extra jsonb not null default '{{}}'::jsonb
    );
    create index if not exists {idx_name}
        on {qualified} (last_seen);
    """
    cur = conn.cursor()
    try:
        cur.execute(sql)
        conn.commit()
    finally:
        try:
            cur.close()
        except Exception:
            pass
    return qualified


def _backend_pg_cleanup_user_claims(conn, info: dict[str, Any], ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    qualified = _backend_pg_ensure_claims_storage(conn, info)
    ttl = max(30, int(ttl_seconds or DEFAULT_SESSION_TTL))
    cur = conn.cursor()
    try:
        cur.execute(f"delete from {qualified} where last_seen < (now() - make_interval(secs => %s))", (ttl,))
        removed = int(getattr(cur, 'rowcount', 0) or 0)
        conn.commit()
        return {'removed': removed, 'kept': None, 'backend': 'postgres'}
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        try:
            cur.close()
        except Exception:
            pass


def _backend_pg_claim_row_from_db(row: Any, columns: list[str]) -> dict[str, Any] | None:
    if row is None:
        return None
    data = {str(col): value for col, value in zip(columns, row)}
    extra = data.get('extra') if isinstance(data.get('extra'), dict) else {}
    opened_at = data.get('opened_at')
    last_seen = data.get('last_seen')
    if hasattr(opened_at, 'strftime'):
        opened_at = opened_at.strftime('%Y-%m-%d %H:%M:%S')
    if hasattr(last_seen, 'strftime'):
        last_seen = last_seen.strftime('%Y-%m-%d %H:%M:%S')
    try:
        pid = int(data.get('pid') or 0)
    except Exception:
        pid = 0
    try:
        usuario_id = int(data.get('usuario_id') or 0)
    except Exception:
        usuario_id = 0
    return _normalize_claim({
        'usuario': str(data.get('usuario') or '').strip(),
        'owner_id': str(data.get('owner_id') or '').strip(),
        'app_instance_id': str(data.get('app_instance_id') or '').strip(),
        'pid': pid,
        'host': str(data.get('host') or '').strip(),
        'usuario_id': usuario_id,
        'nombre': str(data.get('nombre') or '').strip(),
        'rol': str(data.get('rol') or '').strip(),
        'scope': str(data.get('scope') or '').strip(),
        'opened_at': str(opened_at or ''),
        'last_seen': str(last_seen or ''),
        'extra': extra if isinstance(extra, dict) else {},
    })


def _backend_pg_find_user_claim(usuario: str, *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any] | None:
    usuario = str(usuario or '').strip()
    if not usuario:
        return None
    conn = None
    try:
        conn, info = _backend_pg_connect_claims()
        if conn is None or info is None:
            return None
        _backend_pg_cleanup_user_claims(conn, info, ttl_seconds=ttl_seconds)
        qualified = _backend_pg_claims_table_sql(info)[2]
        cur = conn.cursor()
        try:
            cur.execute(
                f"""
                select usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
                  from {qualified}
                 where lower(usuario) = lower(%s)
                 limit 1
                """,
                (usuario,),
            )
            row = cur.fetchone()
            columns = [desc[0] for desc in (cur.description or [])]
            return _backend_pg_claim_row_from_db(row, columns)
        finally:
            try:
                cur.close()
            except Exception:
                pass
    finally:
        try:
            if conn is not None:
                conn.close()
        except Exception:
            pass


def _backend_pg_claim_user_session(actor: dict[str, Any], *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    actor = dict(actor or {})
    usuario = str(actor.get('usuario') or '').strip()
    owner_id = str(actor.get('owner_id') or actor.get('app_instance_id') or '').strip()
    if not usuario or not owner_id:
        return {'ok': False, 'claimed': False, 'conflict': None, 'reason': 'invalid_actor'}
    conn = None
    try:
        conn, info = _backend_pg_connect_claims()
        if conn is None or info is None:
            return {'ok': False, 'claimed': False, 'conflict': None, 'reason': 'backend_unavailable'}
        _backend_pg_cleanup_user_claims(conn, info, ttl_seconds=ttl_seconds)
        qualified = _backend_pg_claims_table_sql(info)[2]
        ttl = max(30, int(ttl_seconds or DEFAULT_SESSION_TTL))
        fallback_no_advisory = bool(actor.get('_fallback_no_advisory_lock'))
        extra = {
            'base_dir': cfg.BASE_DIR,
            'claim_backend': 'postgres_no_advisory_lock' if fallback_no_advisory else 'postgres',
        }
        if fallback_no_advisory:
            extra['fallback_no_advisory_lock'] = True
            extra['fallback_reason'] = str(actor.get('_fallback_reason') or 'sin_reclamo_advisory_lock_ocupado')
        cur = conn.cursor()
        try:
            cur.execute(
                f"""
                insert into {qualified} (
                    usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
                )
                values (%s, %s, %s, %s, %s, %s, %s, %s, %s, now(), now(), %s::jsonb)
                on conflict (usuario) do update
                   set owner_id = excluded.owner_id,
                       app_instance_id = excluded.app_instance_id,
                       pid = excluded.pid,
                       host = excluded.host,
                       usuario_id = excluded.usuario_id,
                       nombre = excluded.nombre,
                       rol = excluded.rol,
                       scope = excluded.scope,
                       opened_at = case
                           when {qualified}.owner_id = excluded.owner_id then {qualified}.opened_at
                           else now()
                       end,
                       last_seen = now(),
                       extra = case
                           when {qualified}.owner_id = excluded.owner_id
                            and ({qualified}.extra ? 'fallback_no_advisory_lock')
                           then {qualified}.extra || excluded.extra || '{{"fallback_no_advisory_lock": true, "claim_backend": "postgres_no_advisory_lock"}}'::jsonb
                           else excluded.extra
                       end
                 where {qualified}.owner_id = excluded.owner_id
                    or {qualified}.last_seen < (now() - make_interval(secs => %s))
                returning usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
                """,
                (
                    usuario,
                    owner_id,
                    str(actor.get('app_instance_id') or owner_id),
                    int(actor.get('pid') or os.getpid()),
                    str(actor.get('host') or ''),
                    int(actor.get('usuario_id') or 0),
                    str(actor.get('nombre') or ''),
                    str(actor.get('rol') or ''),
                    str(actor.get('scope') or ''),
                    json.dumps(extra, ensure_ascii=False, allow_nan=False),
                    ttl,
                ),
            )
            row = cur.fetchone()
            columns = [desc[0] for desc in (cur.description or [])]
            if row is not None:
                conn.commit()
                claim = _backend_pg_claim_row_from_db(row, columns)
                return {'ok': True, 'claimed': True, 'conflict': None, 'claim': claim, 'backend': 'postgres'}
            cur.execute(
                f"""
                select usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
                  from {qualified}
                 where lower(usuario) = lower(%s)
                 limit 1
                """,
                (usuario,),
            )
            row = cur.fetchone()
            columns = [desc[0] for desc in (cur.description or [])]
            conn.commit()
            return {'ok': False, 'claimed': False, 'conflict': _backend_pg_claim_row_from_db(row, columns), 'backend': 'postgres', 'reason': 'occupied'}
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise
        finally:
            try:
                cur.close()
            except Exception:
                pass
    finally:
        try:
            if conn is not None:
                conn.close()
        except Exception:
            pass


def _backend_pg_release_user_session(*, usuario: str = '', owner_id: str = '') -> dict[str, Any]:
    conn = None
    usuario = str(usuario or '').strip()
    owner_id = str(owner_id or '').strip()
    try:
        conn, info = _backend_pg_connect_claims()
        if conn is None or info is None:
            return {'removed': 0, 'checked': 0, 'owner_id': owner_id, 'usuario': usuario, 'backend': 'postgres'}
        qualified = _backend_pg_claims_table_sql(info)[2]
        cur = conn.cursor()
        try:
            if usuario and owner_id:
                cur.execute(f"delete from {qualified} where lower(usuario) = lower(%s) and owner_id = %s", (usuario, owner_id))
            elif usuario:
                cur.execute(f"delete from {qualified} where lower(usuario) = lower(%s)", (usuario,))
            elif owner_id:
                cur.execute(f"delete from {qualified} where owner_id = %s", (owner_id,))
            else:
                cur.execute(f"delete from {qualified}")
            removed = int(getattr(cur, 'rowcount', 0) or 0)
            conn.commit()
            return {'removed': removed, 'checked': removed, 'owner_id': owner_id, 'usuario': usuario, 'backend': 'postgres'}
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
            raise
        finally:
            try:
                cur.close()
            except Exception:
                pass
    finally:
        try:
            if conn is not None:
                conn.close()
        except Exception:
            pass


_PG_EXCLUSIVE_LOCKS: dict[tuple[str, str], Any] = {}
_PG_EXCLUSIVE_LOCKS_MUTEX = threading.Lock()


def _pg_lock_key_pair(usuario: str) -> tuple[int, int]:
    base = str(usuario or '').strip().lower().encode('utf-8', errors='ignore')
    ns_raw = int.from_bytes(hashlib.sha1(b'PROGRAMA_GESTION_4_USER_LOCK').digest()[:4], 'big', signed=False)
    key_raw = int.from_bytes(hashlib.sha1(base).digest()[:4], 'big', signed=False)
    def _to_i32(value: int) -> int:
        value = int(value) & 0xFFFFFFFF
        return value if value < 0x80000000 else value - 0x100000000
    return _to_i32(ns_raw), _to_i32(key_raw)


def _backend_pg_force_claim_user_session(conn, info: dict[str, Any], actor: dict[str, Any], *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any] | None:
    actor = dict(actor or {})
    usuario = str(actor.get('usuario') or '').strip()
    owner_id = str(actor.get('owner_id') or actor.get('app_instance_id') or '').strip()
    if not usuario or not owner_id:
        return None
    qualified = _backend_pg_ensure_claims_storage(conn, info)
    ttl = max(30, int(ttl_seconds or DEFAULT_SESSION_TTL))
    extra = {'base_dir': cfg.BASE_DIR, 'claim_backend': 'postgres', 'exclusive_lock': True}
    cur = conn.cursor()
    try:
        cur.execute(
            f"""
            insert into {qualified} (
                usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
            )
            values (%s, %s, %s, %s, %s, %s, %s, %s, %s, now(), now(), %s::jsonb)
            on conflict (usuario) do update
               set owner_id = excluded.owner_id,
                   app_instance_id = excluded.app_instance_id,
                   pid = excluded.pid,
                   host = excluded.host,
                   usuario_id = excluded.usuario_id,
                   nombre = excluded.nombre,
                   rol = excluded.rol,
                   scope = excluded.scope,
                   opened_at = case
                       when {qualified}.owner_id = excluded.owner_id then {qualified}.opened_at
                       else now()
                   end,
                   last_seen = now(),
                   extra = excluded.extra
             where {qualified}.owner_id = excluded.owner_id
                or {qualified}.last_seen < (now() - make_interval(secs => %s))
            returning usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
            """,
            (
                usuario,
                owner_id,
                str(actor.get('app_instance_id') or owner_id),
                int(actor.get('pid') or os.getpid()),
                str(actor.get('host') or ''),
                int(actor.get('usuario_id') or 0),
                str(actor.get('nombre') or ''),
                str(actor.get('rol') or ''),
                str(actor.get('scope') or ''),
                json.dumps(extra, ensure_ascii=False, allow_nan=False),
                ttl,
            ),
        )
        row = cur.fetchone()
        columns = [desc[0] for desc in (cur.description or [])]
        return _backend_pg_claim_row_from_db(row, columns)
    finally:
        try:
            cur.close()
        except Exception:
            pass


def try_claim_user_session_exclusive(actor: dict[str, Any], *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    actor = dict(actor or {})
    usuario = str(actor.get('usuario') or '').strip()
    owner_id = str(actor.get('owner_id') or actor.get('app_instance_id') or '').strip()
    if not usuario or not owner_id:
        return {'ok': False, 'claimed': False, 'conflict': None, 'reason': 'invalid_actor'}
    info = _backend_pg_claims_info()
    if not info:
        return {'ok': False, 'claimed': False, 'conflict': None, 'reason': 'backend_unavailable'}
    key = (usuario.lower(), owner_id)
    with _PG_EXCLUSIVE_LOCKS_MUTEX:
        held = _PG_EXCLUSIVE_LOCKS.get(key)
    if held is not None:
        try:
            claim = _backend_pg_find_user_claim(usuario, ttl_seconds=ttl_seconds)
        except Exception:
            claim = None
        return {'ok': True, 'claimed': True, 'conflict': None, 'claim': claim, 'backend': 'postgres', 'reason': 'already_held'}
    conn = None
    try:
        conn, info2 = _backend_pg_connect_claims()
        if conn is None or info2 is None:
            return {'ok': False, 'claimed': False, 'conflict': None, 'reason': 'backend_unavailable'}
        try:
            conn.autocommit = True
        except Exception:
            pass
        try:
            _backend_pg_cleanup_user_claims(conn, info2, ttl_seconds=ttl_seconds)
        except Exception:
            pass
        k1, k2 = _pg_lock_key_pair(usuario)
        cur = conn.cursor()
        try:
            cur.execute('select pg_try_advisory_lock(%s, %s)', (k1, k2))
            row = cur.fetchone()
            locked = bool((row or [False])[0])
        finally:
            try:
                cur.close()
            except Exception:
                pass
        if not locked:
            try:
                conflict = _backend_pg_find_user_claim(usuario, ttl_seconds=ttl_seconds)
            except Exception:
                conflict = None
            # FIX V118ZZC: si PostgreSQL informa que el advisory lock está ocupado
            # pero no existe ningún reclamo activo para el usuario, podía quedar una
            # sesión fantasma que bloqueaba el login aunque el programa estuviera cerrado.
            # En ese caso recuperamos por la tabla de sesiones, dejando una marca especial
            # para que otras instancias no la pisen mientras esté viva.
            if not isinstance(conflict, dict) or not conflict:
                try:
                    actor_fallback = dict(actor or {})
                    actor_fallback['_fallback_no_advisory_lock'] = True
                    actor_fallback['_fallback_reason'] = 'sin_reclamo_advisory_lock_ocupado'
                    fallback = _backend_pg_claim_user_session(actor_fallback, ttl_seconds=ttl_seconds)
                    if bool((fallback or {}).get('claimed')):
                        fallback = dict(fallback or {})
                        fallback['reason'] = 'recovered_sin_reclamo_advisory_lock_ocupado'
                        fallback['recovered_without_advisory_lock'] = True
                        try:
                            conn.close()
                        except Exception:
                            pass
                        return fallback
                except Exception:
                    pass
            try:
                conn.close()
            except Exception:
                pass
            return {'ok': False, 'claimed': False, 'conflict': conflict, 'backend': 'postgres', 'reason': 'occupied'}
        claim = None
        try:
            claim = _backend_pg_force_claim_user_session(conn, info2, actor, ttl_seconds=ttl_seconds)
        except Exception:
            claim = None
        if not isinstance(claim, dict) or not claim:
            try:
                cur = conn.cursor()
                try:
                    cur.execute('select pg_advisory_unlock(%s, %s)', (k1, k2))
                    cur.fetchone()
                finally:
                    try:
                        cur.close()
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                conflict = _backend_pg_find_user_claim(usuario, ttl_seconds=ttl_seconds)
            except Exception:
                conflict = None
            try:
                conn.close()
            except Exception:
                pass
            return {'ok': False, 'claimed': False, 'conflict': conflict, 'backend': 'postgres', 'reason': 'occupied'}
        with _PG_EXCLUSIVE_LOCKS_MUTEX:
            _PG_EXCLUSIVE_LOCKS[key] = conn
        return {'ok': True, 'claimed': True, 'conflict': None, 'claim': claim, 'backend': 'postgres'}
    except Exception:
        try:
            if conn is not None:
                conn.close()
        except Exception:
            pass
        raise


def release_user_session_exclusive(*, usuario: str = '', owner_id: str = '') -> dict[str, Any]:
    usuario_txt = str(usuario or '').strip().lower()
    owner_txt = str(owner_id or '').strip()
    removed = 0
    targets = []
    with _PG_EXCLUSIVE_LOCKS_MUTEX:
        for key, conn in list(_PG_EXCLUSIVE_LOCKS.items()):
            ukey, okey = key
            if usuario_txt and ukey != usuario_txt:
                continue
            if owner_txt and okey != owner_txt:
                continue
            targets.append((key, conn))
            del _PG_EXCLUSIVE_LOCKS[key]
    for (ukey, _okey), conn in targets:
        try:
            cur = conn.cursor()
            try:
                k1, k2 = _pg_lock_key_pair(ukey)
                cur.execute('select pg_advisory_unlock(%s, %s)', (k1, k2))
                cur.fetchone()
            finally:
                try:
                    cur.close()
                except Exception:
                    pass
        except Exception:
            pass
        try:
            conn.close()
        except Exception:
            pass
        removed += 1
    return {'released': removed, 'usuario': usuario_txt, 'owner_id': owner_txt, 'backend': 'postgres'}


def _user_claim_path(usuario: str) -> str:
    os.makedirs(CARPETA_USUARIOS_ACTIVOS, exist_ok=True)
    return os.path.join(CARPETA_USUARIOS_ACTIVOS, f'{_safe_name(usuario)}.session.json')


def _user_guard_path(usuario: str) -> str:
    os.makedirs(CARPETA_USUARIOS_ACTIVOS, exist_ok=True)
    return os.path.join(CARPETA_USUARIOS_ACTIVOS, f'{_safe_name(usuario)}.guard')


def _acquire_guard(path: str, timeout_seconds: float = 3.0, sleep_seconds: float = 0.05) -> int:
    deadline = time.time() + max(0.2, float(timeout_seconds or 0.0))
    flags = os.O_CREAT | os.O_EXCL | os.O_WRONLY
    last_exc = None
    while time.time() < deadline:
        try:
            fd = os.open(path, flags)
            os.write(fd, str(os.getpid()).encode('utf-8', errors='ignore'))
            return fd
        except FileExistsError as exc:
            last_exc = exc
            time.sleep(max(0.01, float(sleep_seconds or 0.01)))
        except Exception as exc:
            last_exc = exc
            break
    if last_exc is not None:
        raise last_exc
    raise TimeoutError('No se pudo tomar el guard de sesión.')


def _release_guard(path: str, fd: int | None = None) -> None:
    try:
        if fd is not None:
            os.close(fd)
    except Exception:
        pass
    try:
        if os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def _normalize_claim(row: dict[str, Any] | None, *, now_iso: str = '') -> dict[str, Any]:
    row = dict(row or {})
    now_iso = str(now_iso or _now_iso())
    opened_at = str(row.get('opened_at') or row.get('last_seen') or now_iso)
    last_seen = str(row.get('last_seen') or opened_at or now_iso)
    row.update({
        'owner_id': str(row.get('owner_id') or row.get('app_instance_id') or ''),
        'app_instance_id': str(row.get('app_instance_id') or row.get('owner_id') or ''),
        'usuario': str(row.get('usuario') or '').strip(),
        'nombre': str(row.get('nombre') or '').strip(),
        'rol': str(row.get('rol') or '').strip(),
        'host': str(row.get('host') or '').strip(),
        'opened_at': opened_at,
        'last_seen': last_seen,
    })
    try:
        row['pid'] = int(row.get('pid') or 0)
    except Exception:
        row['pid'] = 0
    try:
        row['usuario_id'] = int(row.get('usuario_id') or 0)
    except Exception:
        row['usuario_id'] = 0
    return row


def cleanup_user_claims(ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    info = _backend_pg_claims_info()
    if info:
        conn = None
        try:
            conn, info2 = _backend_pg_connect_claims()
            if conn is not None and info2 is not None:
                return _backend_pg_cleanup_user_claims(conn, info2, ttl_seconds=ttl_seconds)
        finally:
            try:
                if conn is not None:
                    conn.close()
            except Exception:
                pass
    os.makedirs(CARPETA_USUARIOS_ACTIVOS, exist_ok=True)
    removed = 0
    kept = 0
    for name in os.listdir(CARPETA_USUARIOS_ACTIVOS):
        if not name.lower().endswith('.session.json'):
            continue
        path = os.path.join(CARPETA_USUARIOS_ACTIVOS, name)
        row = _read_json(path, {})
        if not isinstance(row, dict):
            try:
                os.remove(path)
                removed += 1
            except Exception:
                pass
            continue
        age = _age_seconds(row.get('last_seen'))
        if age > max(30, int(ttl_seconds)):
            try:
                os.remove(path)
                removed += 1
            except Exception:
                pass
            continue
        kept += 1
    return {'removed': removed, 'kept': kept, 'dir': CARPETA_USUARIOS_ACTIVOS, 'backend': 'local'}


def find_user_claim(usuario: str, *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any] | None:
    info = _backend_pg_claims_info()
    if info:
        try:
            row = _backend_pg_find_user_claim(usuario, ttl_seconds=ttl_seconds)
            if row:
                return row
        except Exception:
            pass
    usuario = str(usuario or '').strip()
    if not usuario:
        return None
    cleanup_user_claims(ttl_seconds=ttl_seconds)
    path = _user_claim_path(usuario)
    row = _read_json(path, {})
    if not isinstance(row, dict):
        return None
    if _age_seconds(row.get('last_seen')) > max(30, int(ttl_seconds)):
        try:
            os.remove(path)
        except Exception:
            pass
        return None
    return _normalize_claim(row)


def claim_user_session(actor: dict[str, Any], *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    info = _backend_pg_claims_info()
    if info:
        try:
            result = _backend_pg_claim_user_session(actor, ttl_seconds=ttl_seconds)
            if str(result.get('backend') or '') == 'postgres':
                return result
        except Exception:
            pass
    actor = dict(actor or {})
    usuario = str(actor.get('usuario') or '').strip()
    owner_id = str(actor.get('owner_id') or actor.get('app_instance_id') or '').strip()
    if not usuario or not owner_id:
        return {'ok': False, 'claimed': False, 'conflict': None, 'reason': 'invalid_actor'}
    cleanup_user_claims(ttl_seconds=ttl_seconds)
    claim_path = _user_claim_path(usuario)
    guard_path = _user_guard_path(usuario)
    now_iso = _now_iso()
    fd = None
    try:
        fd = _acquire_guard(guard_path)
        existing = _read_json(claim_path, {})
        if isinstance(existing, dict) and existing:
            existing = _normalize_claim(existing, now_iso=now_iso)
            same_owner = str(existing.get('owner_id') or '').strip() == owner_id
            age = _age_seconds(existing.get('last_seen'))
            if same_owner or age > max(30, int(ttl_seconds)):
                pass
            else:
                return {'ok': False, 'claimed': False, 'conflict': existing, 'path': claim_path, 'reason': 'occupied', 'backend': 'local'}
        payload = _normalize_claim({
            **actor,
            'owner_id': owner_id,
            'app_instance_id': str(actor.get('app_instance_id') or owner_id),
            'opened_at': str((existing or {}).get('opened_at') or now_iso) if isinstance(existing, dict) else now_iso,
            'last_seen': now_iso,
            'extra': {'base_dir': cfg.BASE_DIR, 'claim_backend': 'local'},
        }, now_iso=now_iso)
        _write_json_atomic(claim_path, payload)
        return {'ok': True, 'claimed': True, 'conflict': None, 'path': claim_path, 'claim': payload, 'backend': 'local'}
    finally:
        _release_guard(guard_path, fd)


def touch_user_session(actor: dict[str, Any], *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    return claim_user_session(actor, ttl_seconds=ttl_seconds)


def release_user_session(*, usuario: str = '', owner_id: str = '') -> dict[str, Any]:
    try:
        release_user_session_exclusive(usuario=usuario, owner_id=owner_id)
    except Exception:
        pass
    pg_result = None
    info = _backend_pg_claims_info()
    if info:
        try:
            pg_result = _backend_pg_release_user_session(usuario=usuario, owner_id=owner_id)
        except Exception:
            pg_result = None
    owner_id = str(owner_id or '').strip()
    removed = 0
    checked = 0
    targets = []
    usuario = str(usuario or '').strip()
    if usuario:
        targets.append(_user_claim_path(usuario))
    else:
        os.makedirs(CARPETA_USUARIOS_ACTIVOS, exist_ok=True)
        for name in os.listdir(CARPETA_USUARIOS_ACTIVOS):
            if name.lower().endswith('.session.json'):
                targets.append(os.path.join(CARPETA_USUARIOS_ACTIVOS, name))
    for path in targets:
        checked += 1
        row = _read_json(path, {})
        if not isinstance(row, dict) or not row:
            try:
                if os.path.exists(path):
                    os.remove(path)
                    removed += 1
            except Exception:
                pass
            continue
        current_owner = str(row.get('owner_id') or row.get('app_instance_id') or '').strip()
        if owner_id and current_owner != owner_id:
            continue
        try:
            os.remove(path)
            removed += 1
        except Exception:
            pass
    if isinstance(pg_result, dict):
        return {
            'removed': int(pg_result.get('removed') or 0) + removed,
            'checked': int(pg_result.get('checked') or 0) + checked,
            'owner_id': owner_id,
            'usuario': usuario,
            'backend': 'postgres+local' if removed else 'postgres',
        }
    return {'removed': removed, 'checked': checked, 'owner_id': owner_id, 'usuario': usuario, 'backend': 'local'}


# === PRO_13 Paso 13D V104: sesiones multi-PC operativas ===
PRO13D_SESSION_HEARTBEAT_SECONDS = 30
PRO13D_EXCLUSIVE_CLAIM_TTL_SECONDS = 180
PRO13D_RECOVERY_GRACE_SECONDS = 75


def session_runtime_policy() -> dict[str, Any]:
    return {
        'heartbeat_seconds': int(PRO13D_SESSION_HEARTBEAT_SECONDS),
        'exclusive_ttl_seconds': int(PRO13D_EXCLUSIVE_CLAIM_TTL_SECONDS),
        'recovery_grace_seconds': int(PRO13D_RECOVERY_GRACE_SECONDS),
        'backend': 'postgres+local',
    }


def _pid_seems_alive(pid: Any) -> bool | None:
    try:
        value = int(pid or 0)
    except Exception:
        value = 0
    if value <= 0:
        return None
    try:
        os.kill(value, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except Exception:
        return None


def _backend_pg_probe_lock_state(conn, usuario: str) -> dict[str, Any]:
    usuario_txt = str(usuario or '').strip()
    if not usuario_txt:
        return {'ok': False, 'lock_free': None, 'reason': 'usuario_vacio'}
    k1, k2 = _pg_lock_key_pair(usuario_txt)
    cur = conn.cursor()
    try:
        cur.execute('select pg_try_advisory_lock(%s, %s)', (k1, k2))
        row = cur.fetchone()
        lock_free = bool((row or [False])[0])
        if lock_free:
            try:
                cur.execute('select pg_advisory_unlock(%s, %s)', (k1, k2))
                cur.fetchone()
            except Exception:
                pass
        return {'ok': True, 'lock_free': lock_free, 'k1': k1, 'k2': k2}
    finally:
        try:
            cur.close()
        except Exception:
            pass


_old_backend_pg_force_claim_user_session_pro13d = _backend_pg_force_claim_user_session


def _backend_pg_force_claim_user_session(conn, info: dict[str, Any], actor: dict[str, Any], *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any] | None:
    actor = dict(actor or {})
    usuario = str(actor.get('usuario') or '').strip()
    owner_id = str(actor.get('owner_id') or actor.get('app_instance_id') or '').strip()
    if not usuario or not owner_id:
        return None
    qualified = _backend_pg_ensure_claims_storage(conn, info)
    cur = conn.cursor()
    try:
        prev_owner = ''
        prev_app_instance = ''
        prev_last_seen = ''
        prev_host = ''
        prev_extra = {}
        try:
            cur.execute(
                f"""
                select owner_id, app_instance_id, last_seen, host, extra
                  from {qualified}
                 where lower(usuario) = lower(%s)
                 limit 1
                """,
                (usuario,),
            )
            row_prev = cur.fetchone()
            if row_prev:
                prev_owner = str((row_prev[0] or '')).strip()
                prev_app_instance = str((row_prev[1] or '')).strip()
                prev_last_seen = str((row_prev[2] or '')).strip()
                prev_host = str((row_prev[3] or '')).strip()
                prev_extra = row_prev[4] if isinstance(row_prev[4], dict) else {}
        except Exception:
            prev_owner = ''
            prev_app_instance = ''
            prev_last_seen = ''
            prev_host = ''
            prev_extra = {}
        fallback_activo = bool((prev_extra or {}).get('fallback_no_advisory_lock'))
        if prev_owner and prev_owner != owner_id and fallback_activo and _age_seconds(prev_last_seen) <= max(30, int(ttl_seconds or DEFAULT_SESSION_TTL)):
            return None
        takeover = bool(prev_owner and prev_owner != owner_id)
        extra = {
            'base_dir': cfg.BASE_DIR,
            'claim_backend': 'postgres',
            'exclusive_lock': True,
            'takeover': takeover,
            'recovered_previous_owner': prev_owner,
            'recovered_previous_app_instance': prev_app_instance,
            'recovered_previous_host': prev_host,
            'recovered_previous_last_seen': prev_last_seen,
        }
        cur.execute(
            f"""
            insert into {qualified} (
                usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
            )
            values (%s, %s, %s, %s, %s, %s, %s, %s, %s, now(), now(), %s::jsonb)
            on conflict (usuario) do update
               set owner_id = excluded.owner_id,
                   app_instance_id = excluded.app_instance_id,
                   pid = excluded.pid,
                   host = excluded.host,
                   usuario_id = excluded.usuario_id,
                   nombre = excluded.nombre,
                   rol = excluded.rol,
                   scope = excluded.scope,
                   opened_at = case
                       when {qualified}.owner_id = excluded.owner_id then {qualified}.opened_at
                       else now()
                   end,
                   last_seen = now(),
                   extra = excluded.extra
            returning usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
            """,
            (
                usuario,
                owner_id,
                str(actor.get('app_instance_id') or owner_id),
                int(actor.get('pid') or os.getpid()),
                str(actor.get('host') or ''),
                int(actor.get('usuario_id') or 0),
                str(actor.get('nombre') or ''),
                str(actor.get('rol') or ''),
                str(actor.get('scope') or ''),
                json.dumps(extra, ensure_ascii=False, allow_nan=False),
            ),
        )
        row = cur.fetchone()
        columns = [desc[0] for desc in (cur.description or [])]
        claim = _backend_pg_claim_row_from_db(row, columns)
        if isinstance(claim, dict):
            claim['takeover'] = takeover
            if takeover:
                claim['recovered_previous_owner'] = prev_owner
                claim['recovered_previous_host'] = prev_host
                claim['recovered_previous_last_seen'] = prev_last_seen
        return claim
    finally:
        try:
            cur.close()
        except Exception:
            pass


_old_cleanup_user_claims_pro13d = cleanup_user_claims


def cleanup_user_claims(ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    info = _backend_pg_claims_info()
    if info:
        conn = None
        try:
            conn, info2 = _backend_pg_connect_claims()
            if conn is not None and info2 is not None:
                base = _backend_pg_cleanup_user_claims(conn, info2, ttl_seconds=ttl_seconds)
                qualified = _backend_pg_claims_table_sql(info2)[2]
                ttl = max(30, int(ttl_seconds or DEFAULT_SESSION_TTL))
                cur = conn.cursor()
                removed_orphan = 0
                checked_orphan = 0
                try:
                    cur.execute(
                        f"""
                        select usuario, owner_id, app_instance_id, pid, host, usuario_id, nombre, rol, scope, opened_at, last_seen, extra
                          from {qualified}
                         where last_seen < (now() - make_interval(secs => %s))
                         order by last_seen asc
                        """,
                        (max(30, min(ttl, int(PRO13D_RECOVERY_GRACE_SECONDS))),),
                    )
                    rows = cur.fetchall() or []
                    columns = [desc[0] for desc in (cur.description or [])]
                    for raw in rows:
                        checked_orphan += 1
                        claim = _backend_pg_claim_row_from_db(raw, columns) or {}
                        usuario_txt = str(claim.get('usuario') or '').strip()
                        if not usuario_txt:
                            continue
                        probe = _backend_pg_probe_lock_state(conn, usuario_txt)
                        if not bool(probe.get('ok')) or not bool(probe.get('lock_free')):
                            continue
                        owner_txt = str(claim.get('owner_id') or '').strip()
                        try:
                            cur2 = conn.cursor()
                            try:
                                cur2.execute(
                                    f"delete from {qualified} where lower(usuario) = lower(%s) and owner_id = %s",
                                    (usuario_txt, owner_txt),
                                )
                                removed_orphan += int(getattr(cur2, 'rowcount', 0) or 0)
                            finally:
                                try:
                                    cur2.close()
                                except Exception:
                                    pass
                        except Exception:
                            pass
                    try:
                        conn.commit()
                    except Exception:
                        pass
                finally:
                    try:
                        cur.close()
                    except Exception:
                        pass
                out = dict(base or {})
                out['removed_orphan'] = int(removed_orphan)
                out['checked_orphan'] = int(checked_orphan)
                out['removed'] = int(out.get('removed') or 0) + int(removed_orphan)
                return out
        finally:
            try:
                if conn is not None:
                    conn.close()
            except Exception:
                pass
    return _old_cleanup_user_claims_pro13d(ttl_seconds=ttl_seconds)


def inspect_user_claim_state(usuario: str, *, ttl_seconds: int = DEFAULT_SESSION_TTL) -> dict[str, Any]:
    usuario_txt = str(usuario or '').strip()
    if not usuario_txt:
        return {'ok': False, 'usuario': usuario_txt, 'state': 'sin_usuario'}
    claim = find_user_claim(usuario_txt, ttl_seconds=ttl_seconds) or {}
    out = {
        'ok': True,
        'usuario': usuario_txt,
        'claim': claim if isinstance(claim, dict) else {},
        'age_seconds': _age_seconds((claim or {}).get('last_seen')) if claim else None,
        'state': 'sin_reclamo' if not claim else 'desconocido',
        'lock_free': None,
        'recoverable': False,
        'same_host': False,
        'pid_alive': None,
        'ttl_seconds': int(ttl_seconds or DEFAULT_SESSION_TTL),
        'policy': session_runtime_policy(),
    }
    if not claim:
        return out
    current_host = ''
    try:
        current_host = socket.gethostname()
    except Exception:
        current_host = ''
    same_host = str(claim.get('host') or '').strip().lower() == str(current_host or '').strip().lower() and bool(current_host)
    pid_alive = _pid_seems_alive(claim.get('pid')) if same_host else None
    out['same_host'] = same_host
    out['pid_alive'] = pid_alive
    if same_host and pid_alive is False:
        out['state'] = 'huella_local_sin_proceso'
        out['recoverable'] = True
        return out
    claim_extra = claim.get('extra') if isinstance(claim.get('extra'), dict) else {}
    if bool((claim_extra or {}).get('fallback_no_advisory_lock')) and out['age_seconds'] is not None and float(out['age_seconds'] or 0) < max(30, int(ttl_seconds or DEFAULT_SESSION_TTL)):
        out['state'] = 'reclamo_fallback_activo'
        out['recoverable'] = False
        return out
    info = _backend_pg_claims_info()
    if info:
        conn = None
        try:
            conn, info2 = _backend_pg_connect_claims()
            if conn is not None and info2 is not None:
                probe = _backend_pg_probe_lock_state(conn, usuario_txt)
                out['lock_free'] = probe.get('lock_free')
                if bool(probe.get('ok')) and bool(probe.get('lock_free')):
                    out['state'] = 'reclamo_sin_lock_activo'
                    out['recoverable'] = True
                else:
                    out['state'] = 'lock_activo'
                return out
        finally:
            try:
                if conn is not None:
                    conn.close()
            except Exception:
                pass
    if out['age_seconds'] is not None and float(out['age_seconds'] or 0) >= max(30, int(PRO13D_RECOVERY_GRACE_SECONDS)):
        out['state'] = 'reclamo_posible_vencido'
        out['recoverable'] = True
    else:
        out['state'] = 'reclamo_reciente'
    return out
