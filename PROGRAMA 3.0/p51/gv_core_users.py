# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import hashlib
import hmac
import json
import os
import secrets
from datetime import datetime
from typing import Any

import gv_core_config as cfg

ARCHIVO_USUARIO_SESION = getattr(cfg, 'ARCHIVO_USUARIO_SESION', os.path.join(cfg.BASE_DIR, 'usuario_sesion.json'))


def _now_iso() -> str:
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _blank_payload() -> dict[str, Any]:
    return {'_meta': {'next_id': 1}, 'items': []}


def _pbkdf2(password: str, salt_hex: str, iterations: int = 120_000) -> str:
    pwd = (password or '').encode('utf-8')
    salt = bytes.fromhex(str(salt_hex or ''))
    digest = hashlib.pbkdf2_hmac('sha256', pwd, salt, int(iterations))
    return digest.hex()


def hash_password(password: str, *, salt_hex: str | None = None, iterations: int = 120_000) -> dict[str, Any]:
    salt_hex = str(salt_hex or secrets.token_hex(16))
    return {
        'password_salt': salt_hex,
        'password_iter': int(iterations),
        'password_hash': _pbkdf2(password, salt_hex, int(iterations)),
    }


def verify_password(user: dict[str, Any], password: str) -> bool:
    salt_hex = str((user or {}).get('password_salt') or '')
    stored = str((user or {}).get('password_hash') or '')
    iterations = int((user or {}).get('password_iter') or 120_000)
    if not salt_hex or not stored:
        return False
    probe = _pbkdf2(password, salt_hex, iterations)
    try:
        return hmac.compare_digest(probe, stored)
    except Exception:
        return probe == stored


def _normalize_user(user: dict[str, Any]) -> dict[str, Any]:
    item = dict(user or {})
    item['id'] = int(item.get('id') or 0)
    item['usuario'] = str(item.get('usuario') or '').strip()
    item['nombre'] = str(item.get('nombre') or '').strip() or item['usuario']
    item['rol'] = str(item.get('rol') or 'Administrador').strip() or 'Administrador'
    item['activo'] = bool(item.get('activo', True))
    item['password_hash'] = str(item.get('password_hash') or '')
    item['password_salt'] = str(item.get('password_salt') or '')
    item['password_iter'] = int(item.get('password_iter') or 120_000)
    item['forzar_cambio_clave'] = bool(item.get('forzar_cambio_clave', False))
    item['creado_at'] = str(item.get('creado_at') or _now_iso())
    item['actualizado_at'] = str(item.get('actualizado_at') or item['creado_at'])
    item['ultimo_acceso'] = str(item.get('ultimo_acceso') or '')
    item['observaciones'] = str(item.get('observaciones') or '').strip()
    return item


def ensure_users_payload(payload: Any) -> dict[str, Any]:
    data = copy.deepcopy(payload) if isinstance(payload, dict) else _blank_payload()
    meta = data.setdefault('_meta', {})
    if not isinstance(meta, dict):
        meta = {}
        data['_meta'] = meta
    meta['next_id'] = int(meta.get('next_id') or 1)
    admin_recovery = meta.get('admin_recovery')
    if not isinstance(admin_recovery, dict):
        admin_recovery = {}
    meta['admin_recovery'] = {
        'enabled': bool(admin_recovery.get('enabled', False)),
        'code_hash': str(admin_recovery.get('code_hash') or ''),
        'code_salt': str(admin_recovery.get('code_salt') or ''),
        'code_iter': int(admin_recovery.get('code_iter') or 120_000),
        'created_at': str(admin_recovery.get('created_at') or ''),
        'updated_at': str(admin_recovery.get('updated_at') or ''),
        'last_used_at': str(admin_recovery.get('last_used_at') or ''),
    }
    items = data.get('items')
    if not isinstance(items, list):
        items = []
    clean: list[dict[str, Any]] = []
    max_id = 0
    seen = set()
    for raw in items:
        if not isinstance(raw, dict):
            continue
        item = _normalize_user(raw)
        if item['id'] <= 0:
            continue
        key = item['usuario'].strip().lower()
        if not key or key in seen:
            continue
        seen.add(key)
        max_id = max(max_id, item['id'])
        clean.append(item)
    if not clean:
        admin = create_user_record(1, 'admin', 'Administrador', 'Administrador', 'admin', activo=True, observaciones='Usuario inicial del sistema')
        clean = [admin]
        max_id = 1
    meta['next_id'] = max(int(meta.get('next_id') or 1), max_id + 1)
    data['items'] = sorted(clean, key=lambda it: ((not bool(it.get('activo', True))), str(it.get('usuario') or '').lower()))
    return data


def create_user_record(user_id: int, usuario: str, nombre: str, rol: str, password: str, *, activo: bool = True, observaciones: str = '') -> dict[str, Any]:
    base = {
        'id': int(user_id),
        'usuario': str(usuario or '').strip(),
        'nombre': str(nombre or '').strip() or str(usuario or '').strip(),
        'rol': str(rol or 'Administrador').strip() or 'Administrador',
        'activo': bool(activo),
        'forzar_cambio_clave': False,
        'creado_at': _now_iso(),
        'actualizado_at': _now_iso(),
        'ultimo_acceso': '',
        'observaciones': str(observaciones or '').strip(),
    }
    base.update(hash_password(password))
    return _normalize_user(base)


def list_users(payload: Any) -> list[dict[str, Any]]:
    return copy.deepcopy(ensure_users_payload(payload).get('items') or [])


def find_user(payload: Any, user_id: int | None = None, usuario: str | None = None) -> dict[str, Any] | None:
    items = ensure_users_payload(payload).get('items') or []
    usuario_key = str(usuario or '').strip().lower()
    for item in items:
        if user_id is not None and int(item.get('id') or 0) == int(user_id):
            return copy.deepcopy(item)
        if usuario_key and str(item.get('usuario') or '').strip().lower() == usuario_key:
            return copy.deepcopy(item)
    return None


def upsert_user(payload: Any, *, user_id: int | None = None, usuario: str, nombre: str, rol: str, activo: bool = True, password: str | None = None, observaciones: str = '') -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_users_payload(payload)
    items = list(data.get('items') or [])
    usuario_key = str(usuario or '').strip().lower()
    if not usuario_key:
        raise ValueError('El usuario no puede estar vacío.')
    for item in items:
        if str(item.get('usuario') or '').strip().lower() == usuario_key and int(item.get('id') or 0) != int(user_id or 0):
            raise ValueError('Ya existe un usuario con ese nombre.')
    now = _now_iso()
    target = None
    for item in items:
        if user_id is not None and int(item.get('id') or 0) == int(user_id):
            target = item
            break
    if target is None:
        new_id = int(data.setdefault('_meta', {}).get('next_id') or 1)
        data['_meta']['next_id'] = new_id + 1
        target = create_user_record(new_id, usuario, nombre, rol, password or 'admin', activo=activo, observaciones=observaciones)
        if not password:
            target.update(hash_password('admin'))
        target['creado_at'] = now
        items.append(target)
    else:
        target['usuario'] = str(usuario or '').strip()
        target['nombre'] = str(nombre or '').strip() or target['usuario']
        target['rol'] = str(rol or 'Administrador').strip() or 'Administrador'
        target['activo'] = bool(activo)
        target['observaciones'] = str(observaciones or '').strip()
        target['actualizado_at'] = now
        if password is not None and str(password) != '':
            target.update(hash_password(password))
    data['items'] = ensure_users_payload({'_meta': data.get('_meta', {}), 'items': items})['items']
    out = find_user(data, user_id=target.get('id')) or _normalize_user(target)
    return data, out


def reset_password(payload: Any, user_id: int, password: str) -> tuple[dict[str, Any], dict[str, Any]]:
    if not str(password or ''):
        raise ValueError('La clave no puede estar vacía.')
    data = ensure_users_payload(payload)
    found = None
    for item in data.get('items') or []:
        if int(item.get('id') or 0) == int(user_id):
            item.update(hash_password(password))
            item['actualizado_at'] = _now_iso()
            found = item
            break
    if found is None:
        raise ValueError('Usuario no encontrado.')
    return data, copy.deepcopy(found)


def set_active(payload: Any, user_id: int, activo: bool) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_users_payload(payload)
    found = None
    for item in data.get('items') or []:
        if int(item.get('id') or 0) == int(user_id):
            if not activo and str(item.get('rol') or '').strip().lower() == 'administrador':
                admins = [u for u in data.get('items') or [] if bool(u.get('activo', True)) and str(u.get('rol') or '').strip().lower() == 'administrador' and int(u.get('id') or 0) != int(user_id)]
                if not admins:
                    raise ValueError('No se puede desactivar el único administrador activo.')
            item['activo'] = bool(activo)
            item['actualizado_at'] = _now_iso()
            found = item
            break
    if found is None:
        raise ValueError('Usuario no encontrado.')
    return data, copy.deepcopy(found)


def delete_user(payload: Any, user_id: int, *, current_user_id: int | None = None) -> dict[str, Any]:
    data = ensure_users_payload(payload)
    items = list(data.get('items') or [])
    kept = []
    removed = None
    for item in items:
        if int(item.get('id') or 0) == int(user_id):
            removed = item
            continue
        kept.append(item)
    if removed is None:
        raise ValueError('Usuario no encontrado.')
    if current_user_id is not None and int(user_id) == int(current_user_id):
        raise ValueError('No se puede eliminar el usuario actual.')
    if str(removed.get('rol') or '').strip().lower() == 'administrador':
        admins = [u for u in kept if bool(u.get('activo', True)) and str(u.get('rol') or '').strip().lower() == 'administrador']
        if not admins:
            raise ValueError('No se puede eliminar el único administrador activo.')
    data['items'] = kept
    return ensure_users_payload(data)


def authenticate(payload: Any, usuario: str, password: str) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_users_payload(payload)
    found = None
    for item in data.get('items') or []:
        if str(item.get('usuario') or '').strip().lower() == str(usuario or '').strip().lower():
            found = item
            break
    if found is None:
        raise ValueError('Usuario no encontrado.')
    if not bool(found.get('activo', True)):
        raise ValueError('El usuario está inactivo.')
    if not verify_password(found, password or ''):
        raise ValueError('Clave incorrecta.')
    found['ultimo_acceso'] = _now_iso()
    found['actualizado_at'] = _now_iso()
    return data, copy.deepcopy(found)


def get_admin_recovery_info(payload: Any) -> dict[str, Any]:
    data = ensure_users_payload(payload)
    return copy.deepcopy((data.get('_meta') or {}).get('admin_recovery') or {})


def admin_recovery_is_configured(payload: Any) -> bool:
    info = get_admin_recovery_info(payload)
    return bool(info.get('enabled')) and bool(info.get('code_hash')) and bool(info.get('code_salt'))


def generate_admin_recovery_code() -> str:
    chunks = []
    for _idx in range(4):
        chunks.append(secrets.token_hex(3).upper())
    return 'ADM-' + '-'.join(chunks)


def set_admin_recovery_code(payload: Any, code: str) -> tuple[dict[str, Any], dict[str, Any]]:
    code = str(code or '').strip()
    if len(code) < 12:
        raise ValueError('El código de recuperación debe tener al menos 12 caracteres.')
    data = ensure_users_payload(payload)
    meta = data.setdefault('_meta', {})
    info = dict(meta.get('admin_recovery') or {})
    hashed = hash_password(code)
    now = _now_iso()
    created_at = str(info.get('created_at') or now)
    info.update({
        'enabled': True,
        'code_hash': str(hashed.get('password_hash') or ''),
        'code_salt': str(hashed.get('password_salt') or ''),
        'code_iter': int(hashed.get('password_iter') or 120_000),
        'created_at': created_at,
        'updated_at': now,
        'last_used_at': str(info.get('last_used_at') or ''),
    })
    meta['admin_recovery'] = info
    return data, copy.deepcopy(info)


def _verify_admin_recovery_code(info: dict[str, Any], code: str) -> bool:
    probe_user = {
        'password_salt': str((info or {}).get('code_salt') or ''),
        'password_hash': str((info or {}).get('code_hash') or ''),
        'password_iter': int((info or {}).get('code_iter') or 120_000),
    }
    return verify_password(probe_user, code)


def _find_admin_target(data: dict[str, Any], admin_usuario: str = 'admin') -> dict[str, Any] | None:
    wanted = str(admin_usuario or '').strip().lower()
    fallback = None
    for item in data.get('items') or []:
        if str(item.get('rol') or '').strip().lower() != 'administrador':
            continue
        if wanted and str(item.get('usuario') or '').strip().lower() == wanted:
            return copy.deepcopy(item)
        if fallback is None:
            fallback = copy.deepcopy(item)
    return fallback


def reset_admin_password_with_recovery(payload: Any, code: str, new_password: str, *, admin_usuario: str = 'admin') -> tuple[dict[str, Any], dict[str, Any]]:
    code = str(code or '').strip()
    if not code:
        raise ValueError('Ingresá el código de recuperación.')
    if not str(new_password or ''):
        raise ValueError('La nueva clave no puede estar vacía.')
    data = ensure_users_payload(payload)
    info = dict((data.get('_meta') or {}).get('admin_recovery') or {})
    if not bool(info.get('enabled')) or not str(info.get('code_hash') or '').strip() or not str(info.get('code_salt') or '').strip():
        raise ValueError('No hay un código de recuperación de administrador configurado.')
    if not _verify_admin_recovery_code(info, code):
        raise ValueError('Código de recuperación incorrecto.')
    admin_user = _find_admin_target(data, admin_usuario=admin_usuario)
    if not admin_user:
        raise ValueError('No se encontró un usuario administrador para recuperar.')
    info['last_used_at'] = _now_iso()
    data.setdefault('_meta', {})['admin_recovery'] = info
    data, updated = reset_password(data, int(admin_user.get('id') or 0), new_password)
    return data, updated


def default_current_user(payload: Any) -> dict[str, Any]:
    data = ensure_users_payload(payload)
    items = data.get('items') or []
    for item in items:
        if bool(item.get('activo', True)) and str(item.get('rol') or '').strip().lower() == 'administrador':
            return copy.deepcopy(item)
    for item in items:
        if bool(item.get('activo', True)):
            return copy.deepcopy(item)
    return copy.deepcopy(items[0])


def load_session(path: str = ARCHIVO_USUARIO_SESION) -> dict[str, Any]:
    try:
        with open(path, 'r', encoding='utf-8') as fh:
            data = json.load(fh)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_session(user: dict[str, Any], path: str = ARCHIVO_USUARIO_SESION) -> str:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    payload = {
        'user_id': int((user or {}).get('id') or 0),
        'usuario': str((user or {}).get('usuario') or ''),
        'nombre': str((user or {}).get('nombre') or ''),
        'rol': str((user or {}).get('rol') or ''),
        'saved_at': _now_iso(),
    }
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2)
    return path


def resolve_current_user(payload: Any, session: dict[str, Any] | None = None) -> dict[str, Any]:
    data = ensure_users_payload(payload)
    session = dict(session or {})
    wanted_id = int(session.get('user_id') or 0)
    wanted_user = str(session.get('usuario') or '').strip().lower()
    for item in data.get('items') or []:
        if wanted_id and int(item.get('id') or 0) == wanted_id and bool(item.get('activo', True)):
            return copy.deepcopy(item)
        if wanted_user and str(item.get('usuario') or '').strip().lower() == wanted_user and bool(item.get('activo', True)):
            return copy.deepcopy(item)
    return default_current_user(data)
