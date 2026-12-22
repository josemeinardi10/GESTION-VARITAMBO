# -*- coding: utf-8 -*-
from __future__ import annotations

import copy
import json
import os
import zipfile
from datetime import datetime, timedelta
from typing import Any

import gv_core_config as cfg

CARPETA_REPORTES_SEGURIDAD = os.path.join(cfg.BASE_DIR, 'REPORTES', 'SEGURIDAD_OPERATIVA')

DEFAULT_POLICY = {
    'max_intentos_fallidos': 5,
    'minutos_bloqueo': 15,
    'minutos_inactividad': 0,
    'confirmar_operaciones_sensibles': True,
}


def _now() -> datetime:
    return datetime.now()


def _now_iso() -> str:
    return _now().strftime('%Y-%m-%d %H:%M:%S')


def _parse_dt(value: Any) -> datetime | None:
    text = str(value or '').strip()
    if not text:
        return None
    for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%dT%H:%M:%S', '%d/%m/%Y %H:%M:%S', '%Y-%m-%d', '%d/%m/%Y'):
        try:
            return datetime.strptime(text, fmt)
        except Exception:
            pass
    try:
        return datetime.fromisoformat(text)
    except Exception:
        return None


def _blank_payload() -> dict[str, Any]:
    return {
        '_meta': {'version': 1, 'updated_at': _now_iso()},
        'policy': copy.deepcopy(DEFAULT_POLICY),
        'users': {},
    }


def ensure_security_payload(payload: Any) -> dict[str, Any]:
    data = copy.deepcopy(payload) if isinstance(payload, dict) else _blank_payload()
    meta = data.setdefault('_meta', {})
    if not isinstance(meta, dict):
        meta = {}
        data['_meta'] = meta
    meta['version'] = int(meta.get('version') or 1)
    meta['updated_at'] = str(meta.get('updated_at') or _now_iso())

    policy = data.get('policy')
    if not isinstance(policy, dict):
        policy = {}
    clean_policy = copy.deepcopy(DEFAULT_POLICY)
    clean_policy['max_intentos_fallidos'] = max(1, int(policy.get('max_intentos_fallidos') or DEFAULT_POLICY['max_intentos_fallidos']))
    clean_policy['minutos_bloqueo'] = max(1, int(policy.get('minutos_bloqueo') or DEFAULT_POLICY['minutos_bloqueo']))
    clean_policy['minutos_inactividad'] = max(0, int(policy.get('minutos_inactividad') or DEFAULT_POLICY['minutos_inactividad']))
    clean_policy['confirmar_operaciones_sensibles'] = bool(policy.get('confirmar_operaciones_sensibles', DEFAULT_POLICY['confirmar_operaciones_sensibles']))
    data['policy'] = clean_policy

    users = data.get('users')
    if not isinstance(users, dict):
        users = {}
    clean_users: dict[str, dict[str, Any]] = {}
    for key, raw in users.items():
        usuario = str(key or '').strip().lower()
        if not usuario:
            continue
        item = raw if isinstance(raw, dict) else {}
        failed = max(0, int(item.get('failed_attempts') or 0))
        clean_users[usuario] = {
            'failed_attempts': failed,
            'last_failed_at': str(item.get('last_failed_at') or '').strip(),
            'locked_until': str(item.get('locked_until') or '').strip(),
            'last_success_at': str(item.get('last_success_at') or '').strip(),
            'last_sensitive_ok': str(item.get('last_sensitive_ok') or '').strip(),
            'last_sensitive_fail': str(item.get('last_sensitive_fail') or '').strip(),
        }
    data['users'] = clean_users
    return data


def get_policy(payload: Any) -> dict[str, Any]:
    return copy.deepcopy(ensure_security_payload(payload).get('policy') or DEFAULT_POLICY)


def set_policy(payload: Any, **kwargs) -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_security_payload(payload)
    policy = dict(data.get('policy') or {})
    for key in DEFAULT_POLICY:
        if key in kwargs and kwargs[key] is not None:
            policy[key] = kwargs[key]
    data['policy'] = ensure_security_payload({'_meta': data.get('_meta', {}), 'policy': policy, 'users': data.get('users', {})}).get('policy')
    data['_meta']['updated_at'] = _now_iso()
    return data, copy.deepcopy(data['policy'])


def _user_state(data: dict[str, Any], usuario: str) -> dict[str, Any]:
    key = str(usuario or '').strip().lower()
    if not key:
        return {'failed_attempts': 0, 'last_failed_at': '', 'locked_until': '', 'last_success_at': '', 'last_sensitive_ok': '', 'last_sensitive_fail': ''}
    users = data.setdefault('users', {})
    item = users.get(key)
    if not isinstance(item, dict):
        item = {'failed_attempts': 0, 'last_failed_at': '', 'locked_until': '', 'last_success_at': '', 'last_sensitive_ok': '', 'last_sensitive_fail': ''}
        users[key] = item
    return item


def is_user_locked(payload: Any, usuario: str) -> tuple[bool, dict[str, Any]]:
    data = ensure_security_payload(payload)
    state = copy.deepcopy(_user_state(data, usuario))
    lock_dt = _parse_dt(state.get('locked_until'))
    if lock_dt and lock_dt > _now():
        return True, state
    if lock_dt and lock_dt <= _now() and state.get('failed_attempts'):
        data, state = clear_user_failures(data, usuario)
        return False, state
    return False, state


def register_auth_failure(payload: Any, usuario: str, *, kind: str = 'auth') -> tuple[dict[str, Any], dict[str, Any], int]:
    data = ensure_security_payload(payload)
    policy = data.get('policy') or DEFAULT_POLICY
    state = _user_state(data, usuario)
    state['failed_attempts'] = max(0, int(state.get('failed_attempts') or 0)) + 1
    state['last_failed_at'] = _now_iso()
    max_intentos = max(1, int(policy.get('max_intentos_fallidos') or DEFAULT_POLICY['max_intentos_fallidos']))
    remaining = max(0, max_intentos - int(state['failed_attempts']))
    if int(state['failed_attempts']) >= max_intentos:
        mins = max(1, int(policy.get('minutos_bloqueo') or DEFAULT_POLICY['minutos_bloqueo']))
        state['locked_until'] = (_now() + timedelta(minutes=mins)).strftime('%Y-%m-%d %H:%M:%S')
    if str(kind or '').strip().lower() == 'sensitive':
        state['last_sensitive_fail'] = state['last_failed_at']
    data['_meta']['updated_at'] = _now_iso()
    return ensure_security_payload(data), copy.deepcopy(state), remaining


def clear_user_failures(payload: Any, usuario: str, *, kind: str = 'auth') -> tuple[dict[str, Any], dict[str, Any]]:
    data = ensure_security_payload(payload)
    state = _user_state(data, usuario)
    state['failed_attempts'] = 0
    state['locked_until'] = ''
    if str(kind or '').strip().lower() == 'sensitive':
        state['last_sensitive_ok'] = _now_iso()
    else:
        state['last_success_at'] = _now_iso()
    data['_meta']['updated_at'] = _now_iso()
    return ensure_security_payload(data), copy.deepcopy(state)


def clear_all_lockouts(payload: Any) -> tuple[dict[str, Any], int]:
    data = ensure_security_payload(payload)
    count = 0
    for state in (data.get('users') or {}).values():
        if not isinstance(state, dict):
            continue
        if int(state.get('failed_attempts') or 0) or str(state.get('locked_until') or '').strip():
            count += 1
        state['failed_attempts'] = 0
        state['locked_until'] = ''
    data['_meta']['updated_at'] = _now_iso()
    return ensure_security_payload(data), count


def describe_lock(state: dict[str, Any] | None) -> str:
    state = dict(state or {})
    until = str(state.get('locked_until') or '').strip()
    if until:
        return f'Usuario bloqueado hasta: {until}'
    fails = int(state.get('failed_attempts') or 0)
    if fails:
        return f'Intentos fallidos acumulados: {fails}'
    return 'Sin bloqueo.'


def build_status_snapshot(payload: Any, users_payload: Any = None, current_user: dict[str, Any] | None = None) -> dict[str, Any]:
    data = ensure_security_payload(payload)
    users_payload = users_payload if isinstance(users_payload, dict) else {'items': []}
    rows: list[dict[str, Any]] = []
    activos = 0
    bloqueados = 0
    for user in (users_payload.get('items') or []):
        if not isinstance(user, dict):
            continue
        usuario = str(user.get('usuario') or '').strip()
        if not usuario:
            continue
        state = copy.deepcopy(_user_state(data, usuario))
        locked, state_now = is_user_locked(data, usuario)
        if locked:
            bloqueados += 1
            state = state_now
        if bool(user.get('activo', True)):
            activos += 1
        rows.append({
            'usuario': usuario,
            'nombre': str(user.get('nombre') or '').strip(),
            'rol': str(user.get('rol') or '').strip(),
            'activo': bool(user.get('activo', True)),
            'failed_attempts': int(state.get('failed_attempts') or 0),
            'locked_until': str(state.get('locked_until') or '').strip(),
            'last_failed_at': str(state.get('last_failed_at') or '').strip(),
            'last_success_at': str(state.get('last_success_at') or '').strip(),
            'last_sensitive_ok': str(state.get('last_sensitive_ok') or '').strip(),
        })
    rows.sort(key=lambda it: (not bool(it.get('locked_until')), str(it.get('usuario') or '').lower()))
    return {
        'generated_at': _now_iso(),
        'policy': copy.deepcopy(data.get('policy') or DEFAULT_POLICY),
        'current_user': copy.deepcopy(current_user or {}),
        'summary': {
            'usuarios_total': len(rows),
            'usuarios_activos': activos,
            'usuarios_bloqueados': bloqueados,
        },
        'rows': rows,
    }


def exportar_reporte_seguridad(payload: Any, users_payload: Any = None, current_user: dict[str, Any] | None = None, *, output_dir: str | None = None) -> dict[str, Any]:
    snapshot = build_status_snapshot(payload, users_payload=users_payload, current_user=current_user)
    out_dir = output_dir or CARPETA_REPORTES_SEGURIDAD
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base = os.path.join(out_dir, f'SEGURIDAD_OPERATIVA_{stamp}')
    json_path = base + '.json'
    txt_path = base + '.txt'
    zip_path = base + '.zip'
    with open(json_path, 'w', encoding='utf-8') as fh:
        json.dump(snapshot, fh, ensure_ascii=False, indent=2)
    pol = snapshot.get('policy') or {}
    lines = [
        'SEGURIDAD OPERATIVA',
        f"Generado: {snapshot.get('generated_at', '')}",
        '',
        'POLÍTICA',
        f"- Máx. intentos fallidos: {pol.get('max_intentos_fallidos', 0)}",
        f"- Minutos de bloqueo: {pol.get('minutos_bloqueo', 0)}",
        f"- Minutos de inactividad: {pol.get('minutos_inactividad', 0)}",
        f"- Confirmar operaciones sensibles: {'Sí' if pol.get('confirmar_operaciones_sensibles') else 'No'}",
        '',
        'RESUMEN',
        f"- Usuarios totales: {snapshot.get('summary', {}).get('usuarios_total', 0)}",
        f"- Usuarios activos: {snapshot.get('summary', {}).get('usuarios_activos', 0)}",
        f"- Usuarios bloqueados: {snapshot.get('summary', {}).get('usuarios_bloqueados', 0)}",
        '',
        'DETALLE POR USUARIO',
    ]
    for row in snapshot.get('rows') or []:
        lines.append(
            f"- {row.get('usuario', '')} | Rol={row.get('rol', '') or '-'} | Activo={'Sí' if row.get('activo') else 'No'} | "
            f"Intentos={row.get('failed_attempts', 0)} | Bloqueado hasta={row.get('locked_until', '') or '-'} | "
            f"Último fallo={row.get('last_failed_at', '') or '-'} | Último acceso ok={row.get('last_success_at', '') or '-'}"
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
